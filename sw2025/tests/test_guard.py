"""Unit tests of sw_guard (read-only mode, deny paths). No SolidWorks."""
import glob
import importlib.util
import os
import sys
import tempfile
import types
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import sw_guard  # noqa: E402
import swmcp_core as core  # noqa: E402


class Env:
    def __init__(self, **kv):
        self.kv = kv

    def __enter__(self):
        self.old = {k: os.environ.get(k) for k in self.kv}
        os.environ.update(self.kv)

    def __exit__(self, *a):
        for k, v in self.old.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v


def fake_module():
    m = types.ModuleType("fake")

    class IModelDoc2:
        def __init__(self, path):
            self.path, self.saved = path, 0

        def GetPathName(self):
            return self.path

        def Save3(self, a, b, c):
            self.saved += 1
            return True, 0, 0

    class IModelDocExtension:
        def SaveAs3(self, path, *a):
            return True, 0, 0

        def SavePackAndGo(self, PackAndGo):
            return "packed"

        def SaveAndFreeze(self, FreezeOption):
            return "frozen"

        def PrintOut2(self, PageArray, Copies, Collate, Printer, PrintFileName):
            return "printed"

        def PublishTo3DPDF(self, MBDPdfData):
            return "published"

    class ISldWorks:
        def CopyDocument(self, SourceDoc, DestDoc, FromChildren, ToChildren, Option):
            return 0

    def save_bmp(self, FileNameIn, WidthIn, HeightIn):
        return True
    IModelDoc2.SaveBMP = save_bmp
    m.IModelDoc2, m.IModelDocExtension, m.ISldWorks = IModelDoc2, IModelDocExtension, ISldWorks
    return m


class Guard(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.m = fake_module()
        sw_guard.install(self.m)

    def tearDown(self):
        sw_guard.uninstall(self.m)
        self.tmp.cleanup()

    def test_default_mode_allows_saves(self):
        d = self.m.IModelDoc2(os.path.join(self.tmp.name, "a.SLDPRT"))
        self.assertEqual(d.Save3(1, 0, 0), (True, 0, 0))
        self.assertEqual(d.saved, 1)

    def test_readonly_refuses_save_and_export(self):
        with Env(SWMCP_READONLY="1"):
            d = self.m.IModelDoc2(os.path.join(self.tmp.name, "a.SLDPRT"))
            with self.assertRaises(sw_guard.ReadOnlyError):
                d.Save3(1, 0, 0)
            self.assertEqual(d.saved, 0)
            with self.assertRaises(sw_guard.ReadOnlyError):
                self.m.IModelDocExtension().SaveAs3(os.path.join(self.tmp.name, "a.step"), 0, 0)
            with self.assertRaises(sw_guard.ReadOnlyError):
                sw_guard.refuse_if_readonly("set_dim")
            self.assertTrue(sw_guard.status()["readonly"])

    def test_deny_paths_in_normal_mode(self):
        cloud = os.path.join(self.tmp.name, "Cloud")
        with Env(SWMCP_DENY_PATHS=cloud):
            d = self.m.IModelDoc2(os.path.join(cloud, "sub", "a.SLDPRT"))
            with self.assertRaises(sw_guard.DeniedPathError):
                d.Save3(1, 0, 0)
            ok = self.m.IModelDoc2(os.path.join(self.tmp.name, "scratch", "a.SLDPRT"))
            self.assertEqual(ok.Save3(1, 0, 0)[0], True)
            self.assertFalse(sw_guard.denied(cloud + "x"))  # a sibling folder is not inside
            op = sw_guard.guarded_open()
            with self.assertRaises(sw_guard.DeniedPathError):
                op(os.path.join(cloud, "out.txt"), "w")
            p = os.path.join(self.tmp.name, "fine.txt")
            with op(p, "w") as fh:
                fh.write("x")
            with op(p) as fh:  # reading is always allowed
                self.assertEqual(fh.read(), "x")

    def test_deny_paths_by_name_in_arrays_and_objects(self):
        cloud = os.path.join(self.tmp.name, "Cloud")
        bad, ok = os.path.join(cloud, "a.SLDPRT"), os.path.join(self.tmp.name, "a.SLDPRT")
        ext, app, d = self.m.IModelDocExtension(), self.m.ISldWorks(), self.m.IModelDoc2(ok)

        def pack(folder, *names):
            return types.SimpleNamespace(GetSaveToName=lambda: folder, GetDocumentSaveToNames=lambda: (True, names, ()))
        calls = {"keyword": lambda p: ext.SaveAs3(path=p), "array": lambda p: app.CopyDocument(ok, ok, (ok,), (ok, p), 0),
                 "array by name": lambda p: app.CopyDocument(ok, ok, FromChildren=(ok,), ToChildren=[p], Option=0),
                 "pack folder": lambda p: ext.SavePackAndGo(pack(os.path.dirname(p))),
                 "pack file": lambda p: ext.SavePackAndGo(pack(self.tmp.name, ok, p)),
                 "print to file": lambda p: ext.PrintOut2((1,), 1, False, "PDF", p),
                 "data object": lambda p: ext.PublishTo3DPDF(types.SimpleNamespace(FilePath=p)),
                 "picture": lambda p: d.SaveBMP(p, 10, 10)}
        with Env(SWMCP_DENY_PATHS=cloud):
            for name, call in calls.items():
                with self.subTest(name):
                    call(ok)
                    with self.assertRaises(sw_guard.DeniedPathError):
                        call(bad)

    def test_the_document_of_an_extension_counts(self):
        ext = self.m.IModelDocExtension()
        ext.Document = self.m.IModelDoc2(os.path.join(self.tmp.name, "Cloud", "a.SLDPRT"))
        with Env(SWMCP_DENY_PATHS=os.path.join(self.tmp.name, "Cloud")):
            with self.assertRaises(sw_guard.DeniedPathError):
                ext.SaveAndFreeze(0)

    def test_readonly_still_takes_pictures_and_prints_on_paper(self):
        with Env(SWMCP_READONLY="1"):
            self.assertTrue(self.m.IModelDoc2("C:\\a.SLDPRT").SaveBMP("C:\\t\\a.bmp", 10, 10))
            self.assertEqual(self.m.IModelDocExtension().PrintOut2((1,), 1, False, "Laser", ""), "printed")
            with self.assertRaises(sw_guard.ReadOnlyError):
                self.m.IModelDocExtension().PrintOut2((1,), 1, False, "PDF", "C:\\t\\a.pdf")
            with self.assertRaises(sw_guard.ReadOnlyError):
                self.m.IModelDocExtension().SavePackAndGo(object())

    def test_readonly_open_refuses_cad_write(self):
        with Env(SWMCP_READONLY="1"):
            with self.assertRaises(sw_guard.ReadOnlyError):
                sw_guard.guarded_open()(os.path.join(self.tmp.name, "x.SLDPRT"), "wb")

    def test_readonly_allows_a_helpers_own_scratch_copy_only(self):
        copy, other = os.path.join(self.tmp.name, "patch_a.SLDPRT"), os.path.join(self.tmp.name, "b.SLDPRT")
        ext = self.m.IModelDocExtension()
        with Env(SWMCP_READONLY="1"):
            sw_guard.allow_scratch(copy)
            self.addCleanup(sw_guard.end_scratch, copy)
            self.assertEqual(ext.SaveAs3(copy, 0, 3), (True, 0, 0))
            sw_guard.refuse_if_readonly("set_dim", self.m.IModelDoc2(copy))
            for f in (lambda: ext.SaveAs3(other, 0, 3), lambda: sw_guard.refuse_if_readonly("set_dim"),
                      lambda: sw_guard.refuse_if_readonly("set_dim", self.m.IModelDoc2(other))):
                with self.assertRaises(sw_guard.ReadOnlyError):
                    f()
            sw_guard.end_scratch(copy)
            with self.assertRaises(sw_guard.ReadOnlyError):
                ext.SaveAs3(copy, 0, 3)
        with Env(SWMCP_DENY_PATHS=self.tmp.name):
            with self.assertRaises(sw_guard.DeniedPathError):
                sw_guard.allow_scratch(copy)

    def test_errors_are_classified(self):
        e = core.classify("ReadOnlyError", "save_verified refused: this SolidWorks server is read-only "
                          "(SWMCP_READONLY). ...", "", "")
        self.assertEqual(e["kind"], "read_only_server")
        e = core.classify("DeniedPathError", "export_step to X refused: the folder is in SWMCP_DENY_PATHS.", "", "")
        self.assertEqual(e["kind"], "denied_path")


def _real_genpy():
    base = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Temp", "gen_py")
    hits = glob.glob(os.path.join(base, "*", "83A33D31-27C5-11CE-BFD4-00400513BB57x0x*.py"))
    return sorted(hits)[-1] if hits else None


@unittest.skipUnless(_real_genpy(), "generated SolidWorks wrappers not on this machine")
class AgainstTypeLibrary(unittest.TestCase):
    def test_main_writers_are_patched(self):
        try:
            import win32com  # noqa: F401
        except ImportError:
            self.skipTest("pywin32 not installed")
        spec = importlib.util.spec_from_file_location("swgen_guard_test", _real_genpy())
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)
        done = set(sw_guard.install(m))
        try:
            for must in [("IModelDoc2", "Save3"), ("IModelDoc2", "SaveAs3"), ("IModelDocExtension", "SaveAs3"),
                         ("IModelDocExtension", "SaveAs"), ("ISldWorks", "CopyDocument")]:
                self.assertIn(must, done)
            if "x0x35x" in _real_genpy():                   # every name in the table is one of the 2027 library
                self.assertEqual(set(sw_guard.API_WRITES) - done, set())
                for (cname, member), hows in sw_guard.API_WRITES.items():
                    n = len(sw_guard._params(sw_guard._installed[(id(m), cname, member)]))
                    for i in [int(h.split("arg")[1]) for h in hows.split(",") if "arg" in h]:
                        self.assertLess(i, n, member)
        finally:
            sw_guard.uninstall(m)


if __name__ == "__main__":
    unittest.main()
