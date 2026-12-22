"""sw_nodraw: no redraw during a script, for every document it opens, activates or closes, and
everything back at the end. COM mocked: no SolidWorks is contacted."""
import os
import sys
import types
import unittest
from contextlib import contextmanager
from unittest import mock

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
import sw_nodraw as nd  # noqa: E402
try:
    import cad_tools as ct  # noqa: E402
    import server  # noqa: E402
    HAVE = True
except Exception:  # noqa: BLE001 - pywin32 / mcp missing
    HAVE = False


def cast(o, _name):
    return o


class View:
    def __init__(self):
        self.EnableGraphicsUpdate = True


class FM:
    def __init__(self):
        self.EnableFeatureTree = self.EnableFeatureTreeWindow = True


def make_mod():
    """A small SolidWorks: windows in front-to-back order; a closed document that `refs` names
    stays loaded without a window, and using a pointer to an unloaded one is an error."""
    class IModelDocExtension:
        def __init__(self, doc):
            self.doc = doc

        def GetModelViews(self):
            return tuple(self.doc.views)

        def ReloadOrReplace(self, *a):
            self.doc.views, self.doc.fm = [View()], FM()
            return 0

    class IModelDoc2:
        def __init__(self, sw, path):
            self.sw, self.path, self.views, self.fm = sw, path, [View()], FM()
            self.alive, self.bmp, self.redraws = True, None, 0

        def _check(self):
            if not self.alive:
                raise AssertionError(f"stale pointer used: {self.path}")

        @property
        def Extension(self):
            self._check()
            return IModelDocExtension(self)

        @property
        def FeatureManager(self):
            self._check()
            return self.fm

        @property
        def ActiveView(self):
            return self.views[0] if self.views else None

        @property
        def Visible(self):
            self._check()
            return self in self.sw.windows

        def GetTitle(self):
            return self.path

        def GetPathName(self):
            return self.path

        def GetSaveFlag(self):
            return False

        def GraphicsRedraw2(self):
            self._check()
            self.redraws += 1

        def SaveBMP(self, *_a):
            self.bmp = self.views[0].EnableGraphicsUpdate
            return True

        def drawing(self):
            return ([v.EnableGraphicsUpdate for v in self.views], self.fm.EnableFeatureTree,
                    self.fm.EnableFeatureTreeWindow)

    class ISldWorks:
        def __init__(self, *paths, refs=()):
            self.CommandInProgress = False
            self.refs, self.loaded, self.windows = set(refs), [], []
            for p in paths:
                self._show(p)

        def _show(self, path):
            d = self.GetOpenDocumentByName(path)
            if d is None:
                d = IModelDoc2(self, path)
                self.loaded.append(d)
            if d in self.windows:
                self.windows.remove(d)
            self.windows.insert(0, d)
            return d

        @property
        def ActiveDoc(self):
            return self.windows[0] if self.windows else None

        def GetDocuments(self):
            return tuple(self.loaded)

        def GetOpenDocumentByName(self, path):
            return next((d for d in self.loaded if d.path == path), None)

        def OpenDoc6(self, path, *_a):
            if path == "missing.sldprt":
                return None, 2, 0
            return self._show(path), 0, 0

        def ActivateDoc3(self, path, *_a):
            return self._show(path), 0

        def CloseDoc(self, path):
            d = self.GetOpenDocumentByName(path)
            self.windows.remove(d)
            if path not in self.refs:
                self.loaded.remove(d)
                d.alive = False

        def GetUserPreferenceToggle(self, _k):
            return True

        def SetUserPreferenceToggle(self, _k, _v):
            pass

    return types.SimpleNamespace(ISldWorks=ISldWorks, IModelDoc2=IModelDoc2,
                                 IModelDocExtension=IModelDocExtension)


ON, OFF = ([True], True, True), ([False], False, False)


class Base(unittest.TestCase):
    def setUp(self):
        self.mod = make_mod()
        nd.install(self.mod)
        self.addCleanup(nd.uninstall, self.mod)
        self.addCleanup(setattr, nd, "_cur", None)

    def sw(self, *paths, **k):
        return self.mod.ISldWorks(*paths, **k)


class NoDraw(Base):
    def test_every_window_frozen_then_back(self):
        sw = self.sw("a.sldprt", "b.sldprt")
        sw.loaded[0].views.append(View())  # split viewport
        restore = nd.begin(sw, cast)
        self.assertEqual([d.drawing() for d in sw.loaded], [([False, False], False, False), OFF])
        self.assertEqual(restore(), [])
        self.assertEqual([d.drawing() for d in sw.loaded], [([True, True], True, True), ON])

    def test_opened_activated_reloaded_mid_script(self):
        sw = self.sw("a.sldprt")
        restore = nd.begin(sw, cast)
        b = sw.OpenDoc6("b.sldprt", 1, 1, "", 0, 0)[0]
        self.assertEqual(b.drawing(), OFF)
        b.Extension.ReloadOrReplace(False, None, True, True)  # new view and feature manager
        self.assertEqual(b.drawing(), OFF)
        c = sw._show("c.sldprt")  # opened behind our back, then activated through the API
        sw.ActivateDoc3("c.sldprt", False, 0, 0)
        self.assertEqual(c.drawing(), OFF)
        self.assertEqual(restore(), [])
        self.assertEqual([d.drawing() for d in sw.loaded], [ON] * 3)

    def test_failed_open_keeps_its_result(self):
        sw = self.sw("a.sldprt")
        restore = nd.begin(sw, cast)
        self.assertEqual(sw.OpenDoc6("missing.sldprt", 1, 1, "", 0, 0), (None, 2, 0))
        restore()
        self.assertEqual(sw.ActiveDoc.drawing(), ON)

    def test_close_freezes_the_next_window_and_never_uses_the_closed_document(self):
        sw = self.sw("a.sldprt", "b.sldprt")
        restore = nd.begin(sw, cast)
        a, b = sw.loaded
        nd._cur.thaw(a)  # as if a had been missed
        sw.CloseDoc("b.sldprt")
        self.assertFalse(b.alive)
        self.assertEqual(a.drawing(), OFF)
        self.assertEqual(restore(), [])  # a stale pointer would raise in the fake
        self.assertEqual(a.drawing(), ON)

    def test_closed_window_of_a_loaded_part_gets_its_tree_back(self):
        sw = self.sw("part.sldprt", "top.sldasm", refs=["part.sldprt"])
        restore = nd.begin(sw, cast)
        part = sw.loaded[0]
        sw.CloseDoc("part.sldprt")
        self.assertFalse(part.fm.EnableFeatureTree)
        restore()
        self.assertTrue(part.fm.EnableFeatureTree and part.fm.EnableFeatureTreeWindow)

    def test_last_window_closed(self):
        sw = self.sw("a.sldprt")
        restore = nd.begin(sw, cast)
        sw.CloseDoc("a.sldprt")
        self.assertEqual(restore(), [])

    def test_nested_begin_leaves_it_to_the_outer_one(self):
        sw = self.sw("a.sldprt")
        outer = nd.begin(sw, cast)
        self.assertEqual(nd.begin(sw, cast)(), [])
        self.assertEqual(sw.ActiveDoc.drawing(), OFF)
        outer()
        self.assertEqual(sw.ActiveDoc.drawing(), ON)

    def test_one_failure_does_not_stop_the_rest(self):
        sw = self.sw("a.sldprt", "b.sldprt")
        restore = nd.begin(sw, cast)

        class Bad:
            @property
            def EnableGraphicsUpdate(self):
                raise RuntimeError("COM boom")
        a, b = sw.loaded
        a.views[0] = Bad()
        errs = restore()
        self.assertEqual(len(errs), 1)
        self.assertIn("COM boom", errs[0])
        self.assertTrue(a.fm.EnableFeatureTree)
        self.assertEqual(b.drawing(), ON)
        self.assertIsNone(nd._cur)

    def test_solidworks_gone(self):
        sw = self.sw("a.sldprt")
        restore = nd.begin(sw, cast)
        gone = mock.PropertyMock(side_effect=RuntimeError("RPC server unavailable"))
        with mock.patch.object(type(sw), "ActiveDoc", gone), mock.patch.object(type(sw), "GetDocuments", gone):
            self.assertIn("RPC", restore()[0])
        self.assertIsNone(nd._cur)

    def test_left_frozen_by_a_killed_server(self):
        sw = self.sw("a.sldprt")
        nd.begin(sw, cast)
        nd._cur = None  # the server died: no restore; a new one runs a script
        nd.begin(sw, cast)()
        self.assertEqual(sw.ActiveDoc.drawing(), ON)

    def test_save_bmp_inside_a_script_is_drawn(self):
        sw = self.sw("a.sldprt")
        restore = nd.begin(sw, cast)
        d = sw.ActiveDoc
        d.SaveBMP("x.bmp", 10, 10)
        self.assertTrue(d.bmp)
        self.assertEqual((d.redraws, d.drawing()), (1, OFF))
        restore()

    def test_nothing_changes_outside_a_script(self):
        sw = self.sw("a.sldprt")
        self.assertEqual(sw.OpenDoc6("b.sldprt", 1, 1, "", 0, 0)[0].drawing(), ON)

    def test_tree_switch(self):
        sw = self.sw("a.sldprt")
        with mock.patch.dict(os.environ, SWMCP_FREEZE_TREE="0"):
            restore = nd.begin(sw, cast)
            self.assertEqual(sw.ActiveDoc.drawing(), ([False], True, True))
            restore()


@unittest.skipUnless(HAVE, "server dependencies (mcp, pywin32) not installed")
class Server(Base):
    """The real _run_script and the real helpers on top of the fake."""
    def setUp(self):
        super().setUp()
        self.fake = self.sw("a.sldprt")
        H = types.ModuleType("sw_helpers")
        H.swApp, H.cast = self.fake, cast
        H.C = types.SimpleNamespace(swOpenDocOptions_Silent=1, swOpenDocOptions_ReadOnly=2, swDontRebuildActiveDoc=1,
                                    swShowErrorsEveryRebuild=77, swInputDimValOnCreate=10)
        H.docs = lambda: list(self.fake.GetDocuments())
        H.enum_name = lambda e, v: v
        H.dialogs = lambda: []
        H.opened, H.open_doc, H.close_doc, H.activate = ct.opened, ct.open_doc, ct.close_doc, ct.activate
        H.__all__ = ["opened", "open_doc", "close_doc", "activate"]
        for p in (mock.patch.dict(sys.modules, sw_helpers=H), mock.patch.object(ct, "_log", lambda *a, **k: None),
                  mock.patch.object(server, "_get_sw", lambda: self.fake), mock.patch.object(server, "_cast", cast),
                  mock.patch.object(server, "_helpers", lambda sw: H)):
            p.start()
            self.addCleanup(p.stop)

    def run_script(self, code, fast=True):
        import io
        return server._run_script(code, fast, False, "<sw_script>", io.StringIO())

    def test_restored_after_an_exception(self):
        r = self.run_script("d = open_doc('b.sldprt')\nstate['seen'] = (d.drawing(), swApp.CommandInProgress)\n1/0")
        self.assertEqual(r["error"]["type"], "ZeroDivisionError")
        self.assertEqual(server._state["vars"].pop("seen"), (OFF, True))
        self.assertEqual([d.drawing() for d in self.fake.loaded], [ON, ON])
        self.assertFalse(self.fake.CommandInProgress)
        self.assertEqual(self.fake.ActiveDoc.redraws, 1)
        self.assertIsNone(r["notes"])

    def test_nested_opened(self):
        r = self.run_script(
            "seen = []\n"
            "with opened('b.sldprt') as b:\n"
            "    with opened('c.sldprt') as c:\n"
            "        seen.append(c.drawing())\n"
            "    seen += [b.drawing(), swApp.ActiveDoc.path]\n"
            "seen += [swApp.ActiveDoc.drawing(), swApp.ActiveDoc.path]\n"
            "state['seen'] = seen\n")
        self.assertIsNone(r["error"])
        self.assertEqual(server._state["vars"].pop("seen"), [OFF, OFF, "b.sldprt", OFF, "a.sldprt"])
        self.assertEqual([(d.path, d.drawing()) for d in self.fake.loaded], [("a.sldprt", ON)])

    def test_document_active_at_the_start_closed_by_the_script(self):
        r = self.run_script("open_doc('b.sldprt')\nclose_doc(swApp.GetOpenDocumentByName('a.sldprt'))")
        self.assertIsNone(r["error"])
        self.assertEqual([(d.path, d.drawing()) for d in self.fake.loaded], [("b.sldprt", ON)])

    def test_failed_restore_is_reported(self):
        with mock.patch.object(server.sw_nodraw, "begin", lambda sw, c: lambda: ["EnableFeatureTree: boom"]):
            r = self.run_script("x = 1")
        self.assertIn("boom", r["notes"][0])

    def test_fast_false_draws(self):
        self.run_script("state['seen'] = open_doc('b.sldprt').drawing()", fast=False)
        self.assertEqual(server._state["vars"].pop("seen"), ON)

    def test_members_exist_in_the_installed_type_library(self):
        try:
            mod = server._load_typelibs()
        except Exception as e:  # noqa: BLE001
            self.skipTest(f"SolidWorks type library not available: {e}")
        self.addCleanup(server._state.__setitem__, "mod", None)
        want = [(c, m) for c, ms in nd.SWITCHES.items() for m in ms] + [("IModelDoc2", "SaveBMP")]
        self.assertEqual(sorted(nd.install(mod)), sorted(want))
        for cls, names in (("IFeatureManager", ("EnableFeatureTree", "EnableFeatureTreeWindow")),
                           ("IModelView", ("EnableGraphicsUpdate",)), ("ISldWorks", ("CommandInProgress",))):
            for n in names:
                self.assertIn(n, getattr(mod, cls)._prop_map_put_, f"{cls}.{n} is not writable")
        self.assertTrue(hasattr(mod.IModelDocExtension, "GetModelViews"))


if __name__ == "__main__":
    unittest.main()
