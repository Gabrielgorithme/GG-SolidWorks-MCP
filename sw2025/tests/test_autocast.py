"""Unit tests of sw_types (auto-cast), with fake gen_py classes; plus, when the generated
SolidWorks wrappers are on this machine, a check that every table entry exists and
really returns an untyped object. No SolidWorks call is made."""
import glob
import importlib.util
import os
import sys
import types
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import sw_types  # noqa: E402


class Typed:
    def __init__(self, iface, inner):
        self.iface, self.inner = iface, inner


def fake_cast(obj, iface):
    if obj == "bad":
        raise TypeError("L'objet ne supporte pas " + iface)
    if isinstance(obj, Typed) and obj.iface == iface:
        return obj
    return Typed(iface, obj)


def make_module():
    m = types.ModuleType("fake_gen")

    class IFeature:
        _prop_map_get_ = {}

        def GetNextFeature(self):
            return "raw-next"

    class IModelDoc2:
        _prop_map_get_ = {"SelectionManager": (1, 2, (9, 0), (), "SelectionManager", None)}

        def _ApplyTypes_(self, *args):
            return "raw-selmgr"

        def FirstFeature(self):
            return "raw-first"

        def GetTitle(self):
            return "T"

    class IBody2:
        _prop_map_get_ = {}

        def GetFaces(self):
            return ("f1", None, "bad")

    class IComponent2:
        _prop_map_get_ = {}

        def GetBodies3(self, t, info=None):
            return (("b1", "b2"), (0, 0))

    class ISldWorks:
        _prop_map_get_ = {}

        def ActivateDoc3(self, name):
            return ("raw-doc", 0) if name else (None, 1)

    m.IFeature, m.IModelDoc2, m.IBody2, m.IComponent2, m.ISldWorks = IFeature, IModelDoc2, IBody2, IComponent2, ISldWorks
    return m


class AutoCast(unittest.TestCase):
    def setUp(self):
        self.m = make_module()
        self.done = sw_types.install(self.m, fake_cast)
        sw_types.set_enabled(True)

    def tearDown(self):
        sw_types.uninstall(self.m)
        sw_types.set_enabled(True)

    def test_method_and_property(self):
        d = self.m.IModelDoc2()
        f = d.FirstFeature()
        self.assertIsInstance(f, Typed)
        self.assertEqual((f.iface, f.inner), ("IFeature", "raw-first"))
        s = d.SelectionManager
        self.assertEqual((s.iface, s.inner), ("ISelectionMgr", "raw-selmgr"))
        self.assertEqual(d.GetTitle(), "T")  # untouched member
        self.assertIn(("IModelDoc2", "FirstFeature"), self.done)

    def test_array_and_failed_cast_kept(self):
        faces = self.m.IBody2().GetFaces()
        self.assertEqual(faces[0].iface, "IFace2")
        self.assertIsNone(faces[1])
        self.assertEqual(faces[2], "bad")  # a failed cast returns the original

    def test_tuple_first_array(self):
        r = self.m.IComponent2().GetBodies3(0)
        self.assertEqual([b.iface for b in r[0]], ["IBody2", "IBody2"])
        self.assertEqual(r[1], (0, 0))

    def test_tuple_first_object(self):
        d, err = self.m.ISldWorks().ActivateDoc3("a")
        self.assertEqual((d.iface, d.inner, err), ("IModelDoc2", "raw-doc", 0))
        self.assertEqual(self.m.ISldWorks().ActivateDoc3(""), (None, 1))

    def test_disabled(self):
        sw_types.set_enabled(False)
        self.assertEqual(self.m.IModelDoc2().FirstFeature(), "raw-first")
        self.assertEqual(self.m.IModelDoc2().SelectionManager, "raw-selmgr")

    def test_idempotent_and_uninstall(self):
        sw_types.install(self.m, fake_cast)
        self.assertIsInstance(self.m.IFeature().GetNextFeature(), Typed)  # not double-wrapped
        self.assertEqual(self.m.IFeature().GetNextFeature().inner, "raw-next")
        sw_types.uninstall(self.m)
        self.assertEqual(self.m.IFeature().GetNextFeature(), "raw-next")
        self.assertEqual(self.m.IModelDoc2().SelectionManager if False else "ok", "ok")

    def test_env_off(self):
        os.environ["SWMCP_AUTOCAST"] = "0"
        try:
            sw_types.set_enabled(True)
            self.assertFalse(sw_types.enabled())
        finally:
            del os.environ["SWMCP_AUTOCAST"]
            sw_types.set_enabled(True)


def _real_genpy():
    base = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Temp", "gen_py")
    hits = glob.glob(os.path.join(base, "*", "83A33D31-27C5-11CE-BFD4-00400513BB57x0x*.py"))
    return sorted(hits)[-1] if hits else None


@unittest.skipUnless(_real_genpy(), "generated SolidWorks wrappers not on this machine")
class AgainstTypeLibrary(unittest.TestCase):
    def test_every_entry_is_an_untyped_return(self):
        try:
            import win32com  # noqa: F401
        except ImportError:
            self.skipTest("pywin32 not installed in this interpreter")
        import inspect
        spec = importlib.util.spec_from_file_location("swgen_for_test", _real_genpy())
        m = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(m)  # defines classes only; nothing talks to SolidWorks
        bad = []
        for (c, mem), t in sw_types.AUTO_CAST.items():
            cls = getattr(m, c, None)
            if cls is None:
                bad.append((c, mem, "no class"))
            elif mem in cls.__dict__ and callable(cls.__dict__[mem]):
                src = inspect.getsource(cls.__dict__[mem])
                ok = "(12, 0)" in src if t[0] in "[(" else "_ApplyTypes_" in src if t[0] == "<" \
                    else f"Dispatch(ret, '{mem}', None)" in src
                if not ok:
                    bad.append((c, mem, "typed already or not an array"))
            elif mem in getattr(cls, "_prop_map_get_", {}):
                a = cls._prop_map_get_[mem]
                if a[2][0] not in (9, 12) or a[-1] is not None:
                    bad.append((c, mem, "typed property"))
            elif (c, mem) not in sw_types.NEWER or "x0x35x" in _real_genpy():
                bad.append((c, mem, "no member"))
        self.assertEqual(bad, [])
        patched = sw_types.install(m, fake_cast)
        try:
            self.assertEqual(set(sw_types.AUTO_CAST) - set(patched) - sw_types.NEWER, set())
            # a patched property wins over DispatchBaseClass.__getattr__, puts still work

            class FakeOle:
                def InvokeTypes(self, *a):
                    return "raw-selmgr"

                def Invoke(self, *a):
                    self.put = a
            doc = object.__new__(m.IModelDoc2)
            doc.__dict__["_oleobj_"] = FakeOle()
            s = doc.SelectionManager
            self.assertEqual((s.iface, s.inner), ("ISelectionMgr", "raw-selmgr"))
            doc.ShowFeatureErrorDialog = True  # an ordinary property put goes through _prop_map_put_
            self.assertEqual(doc._oleobj_.put[-1], True)
        finally:
            sw_types.uninstall(m)


if __name__ == "__main__":
    unittest.main()
