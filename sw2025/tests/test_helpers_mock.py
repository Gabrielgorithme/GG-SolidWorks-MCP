"""Toolbox helpers (cad_tools.py) with COM mocked: lookups, restore guarantees, math,
dialog filtering, write guard. Needs pywin32 (imported by cad_tools); no SolidWorks."""
import math
import os
import sys
import tempfile
import types
import unittest
from unittest import mock

from win32com.client import VARIANT

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    import cad_tools as ct  # noqa: E402
    HAVE = True
except ImportError:
    HAVE = False


class Comp:
    def __init__(self, name, box=(0, 0, 0, 1, 1, 1), supp=2, children=()):
        self.Name2, self.box, self.supp, self.children = name, box, supp, children
        self.selected = False
        self.t = [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0]

    def GetBox(self, a, b):
        return self.box

    def GetSuppression2(self):
        return self.supp

    def GetChildren(self):
        return self.children

    def Select4(self, append, data, popup):
        self.selected = True
        return True


class Doc:
    def __init__(self):
        self.cleared = 0
        self.dist = {}
        self.dirty = False

    def GetSaveFlag(self):
        return self.dirty

    def GetTitle(self):
        return "Asm"

    def ClearSelection2(self, all_):
        self.cleared += 1

    def GetType(self):
        return 2

    def EditRebuild3(self):
        return True

    def ClosestDistance(self, a, b):
        return (self.dist.get((a.Name2, b.Name2), 0.005), (0.0, 0.0, 0.0), (0.005, 0.0, 0.0))


class Mgr:
    def __init__(self, fail=False, doc=None):
        self.done = False
        self.fail = fail
        self.doc = doc

    def GetInterferences(self):
        if self.fail:
            raise RuntimeError("COM boom")
        it = types.SimpleNamespace(Components=(Comp("A-1"), Comp("B-1")), Volume=2e-9)
        return (it,)

    def Done(self):
        self.done = True
        if self.doc is not None:
            self.doc.dirty = True  # what SolidWorks 2025 does after GetInterferences


def make_H(comps, doc, mgr=None):
    H = types.ModuleType("sw_helpers")
    H.cast = lambda o, n: o
    H.C = types.SimpleNamespace(swSolidBody=0, swAllBodies=-1)
    H.components = lambda asm=None, top_only=False: list(comps)
    asm = types.SimpleNamespace(InterferenceDetectionManager=mgr)
    H._asm = lambda a=None: (asm, doc)
    H._doc = lambda d=None: doc
    H.whats_wrong = lambda d=None: []
    H.features = lambda d=None, sub=False: []
    H.enum_name = lambda e, v: v
    H.swApp = types.SimpleNamespace(GetUserPreferenceToggle=lambda k: True,
                                    SetUserPreferenceToggle=lambda k, v: None)
    H.C.swShowErrorsEveryRebuild, H.C.swInputDimValOnCreate = 77, 10
    return H


@unittest.skipUnless(HAVE, "pywin32 not installed")
class Helpers(unittest.TestCase):
    def setUp(self):
        self.old = sys.modules.get("sw_helpers")
        self.comps = [Comp("Tensioner-1"), Comp("A. Slider-1/FrontLock-1"), Comp("A. Slider-1/FrontLock-2"),
                      Comp("A. Arm-1/PlateArm-1", box=(5, 5, 5, 6, 6, 6)), Comp("Cam-1")]
        self.doc = Doc()
        self.mgr = Mgr()
        sys.modules["sw_helpers"] = make_H(self.comps, self.doc, self.mgr)
        self.saved = {n: getattr(ct, n) for n in ("_log", "_transform", "_set_transform")}
        ct._log = lambda *a, **k: None  # no log file from tests

    def tearDown(self):
        for n, v in self.saved.items():
            setattr(ct, n, v)
        if self.old is None:
            sys.modules.pop("sw_helpers", None)
        else:
            sys.modules["sw_helpers"] = self.old

    def test_comp_matching(self):
        self.assertEqual(ct.comp("Tensioner-1").Name2, "Tensioner-1")
        self.assertEqual(ct.comp("tensioner-1").Name2, "Tensioner-1")
        self.assertEqual(ct.comp("PlateArm-1").Name2, "A. Arm-1/PlateArm-1")
        self.assertEqual(ct.comp("Cam").Name2, "Cam-1")  # unique instance
        self.assertEqual(ct.comp(None, "A. Slider-1/FrontLock-2").Name2, "A. Slider-1/FrontLock-2")
        with self.assertRaises(LookupError) as cm:
            ct.comp("FrontLock")
        self.assertIn("ambiguous", str(cm.exception))
        with self.assertRaises(LookupError) as cm:
            ct.comp("Tensionr-1")
        self.assertIn("Tensioner-1", str(cm.exception))

    def test_comp_asks_solidworks_first_where_it_can(self):
        H, asked = sys.modules["sw_helpers"], []
        asm = types.SimpleNamespace(answer=None)

        def by_name(name, top_only):
            asked.append((name, top_only))
            return asm.answer
        asm.GetComponentByName2 = by_name
        H._asm = lambda a=None: (asm, self.doc)
        asm.answer, listed = Comp("A. Slider-1/FrontLock-2"), H.components
        H.components = lambda *a, **k: self.fail("the whole list was read")
        self.assertIs(ct.comp("A. Slider-1/FrontLock-2"), asm.answer)
        self.assertEqual(asked, [("A. Slider-1/FrontLock-2", False)])
        H.components = listed
        self.assertEqual(ct.comp("PlateArm-1").Name2, "A. Arm-1/PlateArm-1")     # it answered with another one
        asm.answer = None
        self.assertEqual(ct.comp("Cam-1").Name2, "Cam-1")

    def older(self, tmp, refs=(("Pin.SLDPRT", "C:\\lib"), ("Clip^Asm", "")), saves=True, major=35):
        """The mock document as C:\\j\\Asm.SLDASM whose advanced save really writes the files. -> the options object."""
        H, disk = sys.modules["sw_helpers"], {}
        H.swApp.RevisionNumber = lambda: f"{major}.1.0"
        H.swApp.VersionHistory = lambda p: disk.get(p)
        ct.sw_version.bind(H.swApp, H.cast)
        self.addCleanup(ct.sw_version.bind, None, None)

        class Adv:
            ids, names, dirs, suffix, SaveAsPreviousVersion = [0, 1, 2], ["Asm.SLDASM", *(r[0] for r in refs)], ["C:\\j", *(r[1] for r in refs)], "", 0

            def SetPrefixSuffixToAll(self, _pre, suf):
                self.names = [self.names[0], *(suf.join(os.path.splitext(n)) for n in self.names[1:])]

            def GetItemsNameAndPath(self):
                return tuple(self.ids), tuple(self.names), tuple(self.dirs)

            def ModifyItemsNameAndPath(self, *arrays):
                if not all(isinstance(a, VARIANT) for a in arrays):
                    return 1                                   # what SolidWorks answers to plain lists
                _ids, names, dirs = (a.value for a in arrays)
                assert None not in names                       # it would arrive as the text "None"
                self.new = [(n, d) for n, d in zip(names, dirs)]
                return 0
        adv = Adv()

        def save(path, version, options, export, a, e, w):
            if not saves:
                return False, 1, 0
            for n, d in a.new:
                if n:
                    p = os.path.join(d, n)
                    with open(p, "w"):
                        pass
                    disk[p] = ("17000[1]", f"{a.SaveAsPreviousVersion}[1]")
            return True, 0, 0
        self.doc.GetPathName = lambda: "C:\\j\\Asm.SLDASM"
        self.doc.Extension = types.SimpleNamespace(
            GetAdvancedSaveAsOptions=lambda o: adv, SaveAs3=save)
        H.swApp.GetDocumentDependencies2 = lambda *a: [s for n, f in refs if f for s in (n.split(".")[0], os.path.join(f, n))]
        # the folders come back as a placeholder, not as a path
        adv.dirs = ["<Internal to the assembly>"] * 3
        return adv

    def test_save_as_older_writes_new_files_only(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = os.path.realpath(tmp)
            adv, out = self.older(tmp), os.path.join(tmp, "Asm_old.SLDASM")
            r = ct.save_as_older(self.doc, out)
            self.assertEqual((r["ok"], r["saved_version"], adv.SaveAsPreviousVersion, adv.SaveAllAsCopy), (True, 2025, 18000, True))
            self.assertEqual(r["references"], [{"from": "C:\\lib\\Pin.SLDPRT", "to": os.path.join(tmp, "Pin_2025.SLDPRT"), "written": True}])
            self.assertEqual(len(adv.new), 2)                  # the part inside the assembly file is not named
            os.remove(out)                                     # the part of the first copy is still there
            adv = self.older(tmp)
            with self.assertRaisesRegex(FileExistsError, "Pin_2025"):
                ct.save_as_older(self.doc, out)
            self.assertFalse(hasattr(adv, "new"))

    def test_save_as_older_finds_the_document_itself_in_the_list(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp = os.path.realpath(tmp)
            adv, out = self.older(tmp, refs=(("Clip.SLDPRT", "C:\\lib"),)), os.path.join(tmp, "Asm_old.SLDASM")
            adv.ids, adv.names, adv.dirs = [0, 1], ["Asm.SLDPRT", "Asm.SLDASM"], ["C:\\j"] * 2       # a part of the same name first
            adv.SetPrefixSuffixToAll = lambda _p, suf: setattr(adv, "names", [suf.join(os.path.splitext(n)) for n in adv.names])
            r = ct.save_as_older(self.doc, out)
            self.assertEqual([(x["from"], os.path.basename(x["to"])) for x in r["references"]], [("C:\\j\\Asm.SLDPRT", "Asm_2025.SLDPRT")])
            self.assertEqual([n for n, _d in adv.new], ["Asm_2025.SLDPRT", "Asm_old.SLDASM"])
        for names in (["Asm"], ["Other.SLDASM"], ["Asm.SLDASM", "Asm.SLDASM"]):
            with tempfile.TemporaryDirectory() as tmp:
                adv = self.older(tmp, refs=())
                adv.ids, adv.names, adv.dirs = list(range(len(names))), names, ["C:\\j"] * len(names)
                adv.SetPrefixSuffixToAll = lambda _p, _s: None
                out = os.path.join(tmp, "x.SLDASM")
                if names == ["Asm"]:                       # a list without extensions
                    self.assertTrue(ct.save_as_older(self.doc, out)["ok"])
                    continue
                with self.assertRaisesRegex(RuntimeError, "nothing was written"):
                    ct.save_as_older(self.doc, out)
                self.assertEqual(os.listdir(tmp), [])

    def test_save_as_older_refuses_and_reports(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.older(tmp, refs=(("Pin.SLDPRT", "C:\\a"), ("Pin.SLDPRT", "C:\\b")))
            with self.assertRaisesRegex(ValueError, "same file"):
                ct.save_as_older(self.doc, os.path.join(tmp, "x.SLDASM"))
            for path, version in (("x.SLDPRT", 2025), ("x.SLDASM", 2027)):
                with self.assertRaises(ValueError):
                    ct.save_as_older(self.doc, os.path.join(tmp, path), version)
            self.older(tmp, saves=False)
            self.assertFalse(ct.save_as_older(self.doc, os.path.join(tmp, "x.SLDASM"))["ok"])

    def test_check_older_version(self):
        H, asked = sys.modules["sw_helpers"], []
        item = types.SimpleNamespace(Message="new kind of fillet", Action="remove it", IncompatibleObject=types.SimpleNamespace(Name="Fillet3"))

        def check(*a):
            asked.append(a[:2])
            return 1, (item,), None
        self.doc.Extension = types.SimpleNamespace(CheckVersionCompatibility=check)
        H.swApp.RevisionNumber = lambda: "35.0.0"
        r = ct.check_older_version(self.doc)
        self.assertEqual((r["ok"], r["incompatibilities"][0]["object"], r["warnings"]), (False, "Fillet3", []))
        ct.check_older_version(self.doc, 2026)
        self.assertEqual(asked, [(2, 2), (1, 2)])                  # releases back, never a dialog
        with self.assertRaises(ValueError):
            ct.check_older_version(self.doc, 2024)
        self.doc.Extension = types.SimpleNamespace()               # 2025
        with self.assertRaisesRegex(RuntimeError, "2026 SP3"):
            ct.check_older_version(self.doc, 2024)

    def test_edit_of_a_frozen_model(self):
        vals = self.dimension()
        self.doc.Extension = types.SimpleNamespace(IsFrozen=lambda: True)
        with self.assertRaisesRegex(RuntimeError, "frozen"):
            ct.set_dim(None, "D1@S", value_mm=30)
        self.assertEqual(vals["Short"], 0.010)

    def test_comps_pattern(self):
        self.assertEqual(len(ct.comps(None, r"frontlock")), 2)

    def test_comps_takes_the_name_alone_and_globs(self):
        self.assertEqual(len(ct.comps("frontlock")), 2)
        self.assertEqual(len(ct.comps("*")), len(self.comps))
        self.assertEqual(len(ct.comps("*rontlock*")), 2)
        self.assertEqual(len(ct.comps(pattern="Tensioner")), 1)
        self.assertEqual(ct.comps("nothing like it"), [])

    def test_interference_done_and_cleared_even_on_error(self):
        r = ct.interference(None, "Tensioner-1", ["Cam-1"])
        self.assertEqual(r["hits"], [{"a": "A-1", "b": "B-1", "volume_mm3": 2.0}])
        self.assertTrue(self.mgr.done)
        self.assertFalse(r["marked_dirty"])
        bad = Mgr(fail=True)
        sys.modules["sw_helpers"] = make_H(self.comps, self.doc, bad)
        n = self.doc.cleared
        with self.assertRaises(RuntimeError):
            ct.interference(None, "Tensioner-1", ["Cam-1"])
        self.assertTrue(bad.done)
        self.assertEqual(self.doc.cleared, n + 2)

    def test_interference_reports_dirty_flag(self):
        mgr = Mgr(doc=self.doc)
        sys.modules["sw_helpers"] = make_H(self.comps, self.doc, mgr)
        printed = []
        ct.print = printed.append
        try:
            r = ct.interference(None, "Tensioner-1", ["Cam-1"])
        finally:
            del ct.print
        self.assertTrue(r["marked_dirty"])
        self.assertIn("marked Asm as modified", printed[0])
        r = ct.interference(None, "Tensioner-1", ["Cam-1"])  # already dirty: not this call's doing
        self.assertFalse(r["marked_dirty"])

    def test_interference_neighbours_by_box(self):
        r = ct.interference(None, "Tensioner-1", None)
        self.assertNotIn("A. Arm-1/PlateArm-1", r["checked"])  # far away box
        self.assertIn("Cam-1", r["checked"])

    def test_clearance(self):
        self.doc.dist[("Tensioner-1", "Cam-1")] = 0.0021
        r = ct.clearance(None, "Tensioner-1", "Cam-1")
        self.assertEqual(r["distance_mm"], 2.1)
        self.assertFalse(r["interferes"])
        rows = ct.clearances(None, "Tensioner-1", ["Cam-1", "PlateArm-1"])
        self.assertEqual(rows[0]["b"], "Cam-1")

    def test_rotate_about_quarter_turn(self):
        t0 = [1, 0, 0, 0, 1, 0, 0, 0, 1, 0.01, 0, 0, 1, 0, 0, 0]
        t = ct.rotate_about(t0, (0, 0, 0), (0, 0, 1), math.radians(90))
        # row-vector convention: the point (0.01, 0, 0) of the component goes to (0, 0.01, 0)
        x = [sum(p * t[3 * i + j] for i, p in enumerate((0, 0, 0))) + t[9 + j] for j in range(3)]
        self.assertAlmostEqual(x[0], 0.0, places=12)
        self.assertAlmostEqual(x[1], 0.01, places=12)
        R = [t[0:3], t[3:6], t[6:9]]
        xr = [sum((1, 0, 0)[i] * R[i][j] for i in range(3)) for j in range(3)]
        self.assertAlmostEqual(xr[1], 1.0, places=12)  # x axis maps to y

    def test_sweep_restores_after_an_error(self):
        c = self.comps[0]
        ct._transform = lambda comp: list(comp.t)

        def set_t(comp, data):
            comp.t = list(data)
        ct._set_transform = set_t
        calls = []

        def boom():
            calls.append(1)
            if len(calls) == 2:
                raise RuntimeError("measure failed")
            return 1.0
        with self.assertRaises(RuntimeError):
            ct.sweep(None, ("translate", "Tensioner-1", (1, 0, 0)), [1, 2, 3], [boom])
        self.assertEqual(c.t[9], 0)  # put back

    def dimension(self, refuse=(), bad_above=None, owner="Asm.Assembly"):
        """The mock document with one length, D1@S, that has its own value in each of two configurations (m)."""
        vals = {"Short": 0.010, "Long": 0.020}

        class Dim:
            FullName, DrivenState, ReadOnly = "D1@S@" + owner, 0, False

            def GetType(self):
                return 0

            @property
            def SystemValue(self):
                return vals["Short"]

            def GetSystemValue3(self, which, names):
                return (vals.get(names.value[0]),) if which == 3 and isinstance(names, VARIANT) else None

            def SetSystemValue3(self, v, which, names):
                if which in refuse:
                    return 3
                for c in {1: ["Short"], 2: list(vals), 3: getattr(names, "value", None)}[which]:
                    vals[c] = v
                return 0
        self.doc.Parameter, self.doc.GetPathName = lambda n: Dim(), lambda: "C:\\j\\Asm.SLDASM"
        sys.modules["sw_helpers"].docs = lambda: [self.doc]
        self.doc.GetConfigurationNames = lambda: tuple(vals)
        if bad_above is not None:
            sys.modules["sw_helpers"].whats_wrong = lambda d=None: (
                [{"fonction": "Fillet1", "code": 1}] if max(vals.values()) > bad_above else [])
        return vals

    def test_set_dim_puts_back_each_configurations_own_value(self):
        vals = self.dimension(bad_above=0.025)
        with self.assertRaisesRegex(RuntimeError, "Fillet1"):
            ct.set_dim(None, "D1@S", value_mm=30, all_configs=True)
        self.assertEqual(vals, {"Short": 0.010, "Long": 0.020})
        ct.set_dim(None, "D1@S", value_mm=15, all_configs=True)
        self.assertEqual(vals, {"Short": 0.015, "Long": 0.015})

    def test_set_dim_of_a_component_uses_the_parts_configurations(self):
        vals = self.dimension(bad_above=0.025, owner="Arm.Part")
        self.doc.GetConfigurationNames = lambda: ("Assembled",)
        with self.assertRaisesRegex(RuntimeError, "Arm.Part, which is not among"):
            ct.set_dim(None, "D1@S@Arm-1", value_mm=15, all_configs=True)
        self.assertEqual(vals, {"Short": 0.010, "Long": 0.020})
        part, asm = (types.SimpleNamespace(GetPathName=lambda p=p: p, GetType=lambda k=k: k, GetConfigurationNames=lambda c=c: c)
                     for p, k, c in (("C:\\j\\Arm.SLDPRT", 1, tuple(vals)), ("C:\\j\\Arm.SLDASM", 2, ("Other",))))
        sys.modules["sw_helpers"].docs = lambda: [self.doc, asm, part]
        with self.assertRaisesRegex(RuntimeError, "Fillet1"):
            ct.set_dim(None, "D1@S@Arm-1", value_mm=30, all_configs=True)
        self.assertEqual(vals, {"Short": 0.010, "Long": 0.020})
        ct.set_dim(None, "D1@S@Arm-1", value_mm=15, all_configs=True)
        self.assertEqual(vals, {"Short": 0.015, "Long": 0.015})

    def test_set_dim_raises_when_solidworks_refuses(self):
        vals = self.dimension(refuse=(1, 2))
        for all_configs in (False, True):
            with self.assertRaisesRegex(RuntimeError, "refused the value for D1@S"):
                ct.set_dim(None, "D1@S", value_mm=30, all_configs=all_configs)
        with self.assertRaisesRegex(RuntimeError, "refused the value"):
            ct.sweep(driver=("dim", "D1@S"), values=[30], restore=False)
        self.assertEqual(vals, {"Short": 0.010, "Long": 0.020})

    def test_set_dim_changes_nothing_when_a_configuration_cannot_be_read(self):
        vals = self.dimension()
        self.doc.GetConfigurationNames = lambda: ("Short", "Other")
        with self.assertRaisesRegex(RuntimeError, "Other could not be read"):
            ct.set_dim(None, "D1@S", value_mm=30, all_configs=True)
        self.assertEqual(vals, {"Short": 0.010, "Long": 0.020})

    def test_sweep_rows_and_min(self):
        c = self.comps[0]
        ct._transform = lambda comp: list(comp.t)
        ct._set_transform = lambda comp, data: setattr(comp, "t", list(data))

        def gap():
            return round(5 - c.t[9] * 1e3, 6)
        r = ct.sweep(None, ("translate", "Tensioner-1", (1, 0, 0)), [0, 1, 2], [gap])
        self.assertTrue(r["restored"])
        self.assertEqual(r["min"]["gap"], [2, 3.0])
        self.assertEqual(c.t[9], 0)

    def test_dialog_tuple_compat(self):
        d = ct.Dialog(5, "#32770", "Modify", True)
        h, k, t = d
        self.assertEqual((h, k, t, d.modal), (5, "#32770", "Modify", True))
        self.assertEqual(list(d), [5, "#32770", "Modify"])

    def test_readonly_refuses_model_writers(self):
        os.environ["SWMCP_READONLY"] = "1"
        try:
            with self.assertRaises(PermissionError):
                ct.set_dim(None, "D1@Sketch1", value_mm=3)
            with self.assertRaises(PermissionError):
                ct.export_step(object(), "x.step")
        finally:
            del os.environ["SWMCP_READONLY"]

    def test_curve_names_are_those_of_the_type_library(self):
        self.assertEqual((ct._CURV[3008], ct._CURV[3009], ct._CURV.get(3007)), ("constparam", "trimmed", None))

    def titles(self, *docs):
        """Open documents (title, path); ActivateDoc3 finds a title only when it is given exactly."""
        docs = [types.SimpleNamespace(GetTitle=lambda t=t: t, GetPathName=lambda p=p: p) for t, p in docs]
        H = sys.modules["sw_helpers"]
        H.docs, H.C.swDontRebuildActiveDoc = lambda: docs, 1
        H.swApp.ActivateDoc3 = lambda n, *_a: (next((d for d in docs if d.GetTitle() == n), None), 0)

    def test_activate_takes_no_other_document_with_the_same_beginning(self):
        self.titles(("Arm cover.SLDPRT", "C:\\j\\Arm cover.SLDPRT"), ("Arm.SLDPRT", "C:\\j\\Arm.SLDPRT"),
                    ("Frame - Sheet1", "C:\\j\\Frame.SLDDRW"))
        self.assertEqual(ct.activate("arm").GetTitle(), "Arm.SLDPRT")
        self.assertEqual(ct.activate("Frame.SLDDRW").GetTitle(), "Frame - Sheet1")
        self.assertEqual(ct.activate("Frame").GetTitle(), "Frame - Sheet1")
        with self.assertRaises(RuntimeError):
            ct.activate("Arm cov")
        self.titles(("Arm.SLDPRT", "C:\\j\\Arm.SLDPRT"), ("Arm - Sheet1", "C:\\j\\Arm.SLDDRW"))
        with self.assertRaisesRegex(LookupError, "ambiguous"):
            ct.activate("Arm")

    def test_open_doc_says_when_it_is_open_in_another_configuration(self):
        d = types.SimpleNamespace(GetTitle=lambda: "a", GetActiveConfiguration=lambda: types.SimpleNamespace(Name="Short"))
        sys.modules["sw_helpers"].swApp.GetOpenDocumentByName = lambda p: d
        self.assertIs(ct.open_doc("C:\\j\\a.sldprt"), d)
        self.assertIs(ct.open_doc("C:\\j\\a.sldprt", config="Short"), d)
        with self.assertRaisesRegex(RuntimeError, "'Short', not 'Long'"):
            ct.open_doc("C:\\j\\a.sldprt", config="Long")

    def test_backup_that_fails_leaves_no_zip(self):
        with tempfile.TemporaryDirectory() as tmp:
            src, z = os.path.join(tmp, "src"), os.path.join(tmp, "b.zip")
            os.mkdir(src)
            with open(os.path.join(src, "a.sldprt"), "w") as fh:
                fh.write("x")
            with mock.patch.object(ct.zipfile.ZipFile, "write", side_effect=PermissionError("locked")):
                with self.assertRaises(PermissionError):
                    ct.backup_zip(src, z)
            self.assertEqual(os.listdir(tmp), ["src"])
            self.assertEqual(ct.backup_zip(src, z)["files"], 1)

    def test_save_that_wrote_nothing_is_not_ok(self):
        self.doc.GetPathName, self.doc.Save3 = lambda: "", lambda *a: (True, 0, 0)
        sys.modules["sw_helpers"].C.swSaveAsOptions_Silent = 1
        self.assertTrue(ct.save_verified(self.doc)["ok"])
        self.doc.dirty = True
        self.assertFalse(ct.save_verified(self.doc)["ok"])

    def test_neighbours_of_a_component_without_box(self):
        with self.assertRaisesRegex(RuntimeError, "resolve it first"):
            ct._neighbours(Comp("X-1", box=None))

    def test_export_step_gives_the_preference_back(self):
        H, prefs = sys.modules["sw_helpers"], {5: 203}
        H.C.swStepAP, H.C.swSaveAsCurrentVersion, H.C.swSaveAsOptions_Silent, H.C.swSaveAsOptions_Copy = 5, 0, 1, 2
        H.swApp.GetUserPreferenceIntegerValue, H.swApp.SetUserPreferenceIntegerValue = prefs.get, prefs.__setitem__
        seen = []
        self.doc.Extension = types.SimpleNamespace(SaveAs3=lambda *a: seen.append(prefs[5]) or (False, 1, 0))
        ct.export_step(self.doc, "C:\\nowhere\\x.step")
        self.assertEqual((seen, prefs), ([214], {5: 203}))

    def test_report_is_compact_json(self):
        printed = []
        ct.print = printed.append
        try:
            s = ct.report({"gap_mm": 1.23456789, "ok": True})
        finally:
            del ct.print
        self.assertEqual(s, '{"gap_mm":1.234568,"ok":true}')
        self.assertEqual(printed, [s])


if __name__ == "__main__":
    unittest.main()
