"""sw_hidden (files opened without a window) and sw_fault (stop after an internal fault). COM mocked: no SolidWorks."""
import io
import json
import os
import sys
import tempfile
import types
import unittest
from unittest import mock

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
import sw_fault  # noqa: E402
import sw_guard  # noqa: E402
import sw_hidden as hid  # noqa: E402
try:
    import pythoncom  # noqa: E402
    import cad_tools as ct  # noqa: E402
    import server  # noqa: E402
    HAVE = True
except Exception:  # noqa: BLE001 - pywin32 / mcp missing
    HAVE = False

A, B, TOP, MASTER = "C:\\j\\a.sldprt", "C:\\j\\b.sldprt", "C:\\j\\top.sldasm", "C:\\j\\master.sldprt"
HIS = "C:\\his\\own.sldprt"


def cast(o, _name):
    return o


class com_error(Exception):
    """Same shape as pythoncom.com_error."""


FAULT = com_error(-2147417851, "The server threw an exception.", None, None)


def make_mod():
    """A small SolidWorks: hidden and visible documents, an assembly that also opens its master part."""
    class IModelDoc2:
        def __init__(self, sw, path, visible):
            self.sw, self.path, self._visible, self.dirty, self.shots, self.saved = sw, path, visible, False, [], 0

        @property
        def Visible(self):
            return self._visible

        @Visible.setter
        def Visible(self, on):
            self._visible = on
            if not on and self.sw.next_up in self.sw.all:           # SolidWorks brings another window forward
                d, self.sw.next_up = self.sw.next_up, None
                d.Visible = True
            if self in self.sw.order:
                self.sw.order.remove(self)
            if on:
                self.sw.order.insert(0, self)

        def GetPathName(self):
            return self.path

        def GetTitle(self):
            return self.path.split("\\")[-1]

        def GetSaveFlag(self):
            return self.dirty

        def GraphicsRedraw2(self):
            assert self._visible

        def GetType(self):
            return 2 if self.path.lower().endswith("asm") else 1

        def SaveBMP(self, *_a):
            self.shots.append(self._visible)
            return self._visible

        def SaveAs3(self, path, *_a):
            self.path = path
            return 0

        def Save3(self, *_a):
            self.saved += 1
            return True, 0, 0

        def ClosestDistance(self, _a, _b):
            self.had_window = getattr(self, "had_window", False) or self._visible
            self.asked = getattr(self, "asked", 0) + 1
            return (0.002, (0, 0, 0), (0, 0, 0)) if self.had_window else (-1.0, None, None)

        def EditSketch(self):
            self.shots.append(self._visible)

        def Boom(self):
            raise FAULT

    class IAssemblyDoc(IModelDoc2):
        selected, keeps_selection = 0, True

        @property
        def SelectionManager(self):
            return self

        def GetSelectedObjectCount2(self, _mark):
            return self.selected if self.keeps_selection or not self._visible else 0

        def ReplaceComponents2(self, path, *_a):
            self.sw._add(path, False)
            self.shots.append((self._visible, self.sw.order[:1] == [self]))
            if path == HIS:
                raise FAULT
            return True

    class IComponent2:
        def __init__(self, asm, empty=False):
            self.asm, self.empty, self.asked = asm, empty, 0

        def GetBox(self, *_a):
            self.asked += 1
            self.asm.had_window = getattr(self.asm, "had_window", False) or self.asm._visible
            return (0, 0, 0, 1, 1, 1) if self.asm.had_window and not self.empty else None

    class ISketchManager:
        def __init__(self, doc):
            self.doc, self.ActiveSketch = doc, None

        def InsertSketch(self, _rebuild):
            self.ActiveSketch = "sketch" if self.doc._visible and self.ActiveSketch is None else None

    class ISldWorks:
        def __init__(self, *visible):
            self.all, self.order, self.vis, self.pid, self.CommandInProgress = [], [], {1: True, 2: True, 3: True}, 42, False
            self.next_up = None
            for p in visible:
                self._add(p, True)

        def _add(self, path, visible):
            d = (IAssemblyDoc if path == TOP else IModelDoc2)(self, path, visible)
            self.all.append(d)
            if visible:
                self.order.insert(0, d)
            return d

        @property
        def ActiveDoc(self):
            return self.order[0] if self.order else None

        def GetProcessID(self):
            return self.pid

        def GetDocuments(self):
            return tuple(self.all)

        def GetOpenDocumentByName(self, name):
            return next((d for d in self.all if d.path.lower() == name.lower() or d.GetTitle() == name), None)

        def DocumentVisible(self, on, kind):
            self.vis[kind] = on

        def OpenDoc6(self, path, kind, *_a):
            d = self.GetOpenDocumentByName(path)
            if d is None:
                if path == TOP and self.GetOpenDocumentByName(MASTER) is None:
                    self._add(MASTER, self.vis[1])
                d = self._add(path, self.vis[kind])
            return d, 0, 0

        def NewDocument(self, *_a):
            return self._add("Part1", True)

        def ActivateDoc3(self, name, *_a):
            d = self.GetOpenDocumentByName(name)
            d.Visible = True
            return d, 0

        def CloseDoc(self, name):
            d = self.GetOpenDocumentByName(name)
            self.all.remove(d)
            if d in self.order:
                self.order.remove(d)

    return types.SimpleNamespace(ISldWorks=ISldWorks, IModelDoc2=IModelDoc2, IAssemblyDoc=IAssemblyDoc, ISketchManager=ISketchManager,
                                 IComponent2=IComponent2)


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        p = mock.patch.dict(os.environ, SWMCP_DATA_DIR=self.tmp.name)
        p.start()
        self.addCleanup(p.stop)
        hid.uninstall()
        self.addCleanup(hid.uninstall)
        self.mod = make_mod()
        hid.install(self.mod, cast)

    def sw(self, *paths):
        return self.mod.ISldWorks(*paths)

    def path(self, sw):
        return sw.ActiveDoc and sw.ActiveDoc.path


class Hidden(Base):
    def test_open_has_no_window_and_is_the_active_document(self):
        sw = self.sw(HIS)
        end = hid.begin(sw, cast)
        d = sw.OpenDoc6(A, 1, 1, "", 0, 0)[0]
        self.assertFalse(d.Visible)
        self.assertEqual(self.path(sw), A)
        self.assertEqual(sw.vis, {1: True, 2: True, 3: True})      # new windows are normal again for the user
        self.assertEqual(end(), {"left_open": ["a.sldprt"], "errors": []})
        self.assertEqual(self.path(sw), A)                          # still, in the next script
        hid.begin(sw, cast)
        sw.CloseDoc("a.sldprt")
        self.assertEqual(self.path(sw), HIS)

    def test_a_window_the_user_brings_forward_wins(self):
        sw = self.sw(HIS, B)
        end = hid.begin(sw, cast)
        sw.OpenDoc6(A, 1, 1, "", 0, 0)
        end()
        sw.GetOpenDocumentByName(HIS).Visible = True                # a click on another window
        self.assertEqual(self.path(sw), HIS)

    def test_the_last_one_opened_then_the_one_before(self):
        sw = self.sw()
        hid.begin(sw, cast)
        sw.OpenDoc6(A, 1, 1, "", 0, 0)
        sw.OpenDoc6(B, 1, 1, "", 0, 0)
        self.assertEqual(self.path(sw), B)
        sw.CloseDoc("b.sldprt")
        self.assertEqual(self.path(sw), A)
        sw.CloseDoc("a.sldprt")
        self.assertIsNone(sw.ActiveDoc)

    def test_a_part_the_assembly_opens_by_itself_is_hidden_and_closed_with_it(self):
        sw = self.sw()
        hid.begin(sw, cast)
        sw.OpenDoc6(TOP, 2, 1, "", 0, 0)
        self.assertEqual([d.Visible for d in sw.all], [False, False])
        sw.CloseDoc("top.sldasm")
        self.assertEqual(sw.all, [])

    def test_that_part_stays_when_changed_or_opened_by_the_script_or_there_before(self):
        for case in ("dirty", "opened", "before"):
            sw = self.sw(*([MASTER] if case == "before" else []))
            end = hid.begin(sw, cast)
            sw.OpenDoc6(TOP, 2, 1, "", 0, 0)
            if case == "dirty":
                sw.GetOpenDocumentByName(MASTER).dirty = True
            if case == "opened":
                sw.CloseDoc("master.sldprt")
                sw.OpenDoc6(MASTER, 1, 1, "", 0, 0)
            sw.CloseDoc("top.sldasm")
            self.assertEqual([d.path for d in sw.all], [MASTER], case)
            end()
            hid._with.clear()

    def test_activated_gets_a_window_until_the_script_ends(self):
        sw = self.sw(HIS)
        end = hid.begin(sw, cast)
        d = sw.OpenDoc6(A, 1, 1, "", 0, 0)[0]
        sw.ActivateDoc3("a.sldprt", False, 1, 0)
        self.assertTrue(d.Visible)
        sw.ActivateDoc3("own.sldprt", False, 1, 0)                  # the user's document keeps its window
        sw.ActivateDoc3("a.sldprt", False, 1, 0)
        end()
        self.assertEqual((d.Visible, sw.GetOpenDocumentByName(HIS).Visible, self.path(sw)), (False, True, A))

    def test_a_window_solidworks_brings_forward_at_the_end_is_hidden_unless_it_was_there_before(self):
        for before in (False, True):
            sw = self.sw(HIS)
            end = hid.begin(sw, cast)
            b = sw.OpenDoc6(B, 1, 1, "", 0, 0)[0]
            end()
            b.Visible = before                                      # True: the user put it in a window
            end = hid.begin(sw, cast)
            sw.OpenDoc6(A, 1, 1, "", 0, 0)
            sw.ActivateDoc3("a.sldprt", False, 1, 0)
            sw.next_up = b
            self.assertEqual(end()["errors"], [])
            self.assertEqual((b.Visible, sw.GetOpenDocumentByName(HIS).Visible), (before, True))
            if not before:
                self.assertEqual(self.path(sw), A)

    def test_picture_gets_a_window_for_the_call(self):
        sw = self.sw(HIS)
        hid.begin(sw, cast)
        d = sw.OpenDoc6(A, 1, 1, "", 0, 0)[0]
        self.assertTrue(d.SaveBMP("x", 1, 1))
        self.assertEqual((d.Visible, self.path(sw)), (False, A))

    def test_a_distance_that_needs_a_window_gets_one_for_the_call(self):
        sw = self.sw(HIS)
        end = hid.begin(sw, cast)
        d = sw.OpenDoc6(TOP, 2, 1, "", 0, 0)[0]
        self.assertEqual(d.ClosestDistance(1, 2)[0], 0.002)
        self.assertEqual((d.Visible, self.path(sw)), (False, TOP))
        sw.CloseDoc("top.sldasm")
        d = sw.OpenDoc6(TOP, 2, 1, "", 0, 0)[0]                      # opened again: no window yet
        sw.OpenDoc6(A, 1, 1, "", 0, 0)                               # and it is not the last one opened
        c, empty = self.mod.IComponent2(d), self.mod.IComponent2(d, empty=True)
        self.assertEqual((c.GetBox(False, False), c.asked, d.Visible, self.path(sw)), ((0, 0, 0, 1, 1, 1), 2, False, A))
        self.assertEqual((empty.GetBox(False, False), empty.asked), (None, 1))      # one window is enough: not one per part
        end()
        sw2 = self.sw()
        hid.uninstall()
        hid.install(self.mod, cast)
        self.assertEqual(sw2._add(TOP, False).ClosestDistance(1, 2)[0], -1.0)      # outside a script: SolidWorks' own answer

    def test_an_assembly_is_changed_in_a_window_and_what_it_loads_is_ours(self):
        sw = self.sw()
        end = hid.begin(sw, cast)
        d = sw.OpenDoc6(TOP, 2, 1, "", 0, 0)[0]
        d.selected = 1
        self.assertTrue(d.ReplaceComponents2(B, "", False, 0, True))
        self.assertEqual(d.shots, [(True, True)])
        with self.assertRaises(com_error):                          # loaded by a call that failed: still ours
            d.ReplaceComponents2(HIS, "", False, 0, True)
        end()
        self.assertEqual((d.Visible, self.path(sw)), (False, TOP))
        self.assertEqual(hid.close_own(sw, cast)["not_ours"], [])

    def test_an_assembly_that_loses_its_selection_with_the_window_is_not_changed(self):
        sw = self.sw()
        hid.begin(sw, cast)
        d = sw.OpenDoc6(TOP, 2, 1, "", 0, 0)[0]
        d.selected, d.keeps_selection = 1, False
        with self.assertRaisesRegex(RuntimeError, "activate"):
            d.ReplaceComponents2(B, "", False, 0, True)
        self.assertEqual(d.shots, [])

    def test_a_sketch_is_opened_in_a_window_until_the_script_ends(self):
        sw = self.sw(HIS)
        for how in ("manager", "document", "helper"):
            end = hid.begin(sw, cast)
            d = sw.OpenDoc6(A, 1, 1, "", 0, 0)[0]
            sm = self.mod.ISketchManager(d)
            if how == "manager":
                sm.InsertSketch(True)
                self.assertEqual(sm.ActiveSketch, "sketch")
            elif how == "document":
                d.EditSketch()
                self.assertEqual(d.shots, [True])
            else:
                self.assertEqual((hid.need_window(d), hid.need_window(d)), (True, False))
            self.assertTrue(d.Visible, how)
            end()
            self.assertEqual((d.Visible, self.path(sw)), (False, A), how)
        self.assertFalse(hid.need_window(d))                        # outside a script: nothing changes
        self.assertFalse(d.Visible)

    def test_a_new_document_is_followed_when_it_gets_its_name(self):
        sw = self.sw()
        end = hid.begin(sw, cast)
        d = sw.NewDocument("t", 0, 0, 0)
        d.SaveAs3(A, 0, 0)
        self.assertEqual(self.path(sw), A)
        self.assertEqual(end(), {"left_open": ["a.sldprt"], "errors": []})
        self.assertFalse(d.Visible)
        self.assertEqual(self.path(sw), A)
        self.assertEqual(hid.close_own(sw, cast)["closed"], ["a.sldprt"])

    def test_show_stays(self):
        sw = self.sw()
        end = hid.begin(sw, cast)
        d = sw.OpenDoc6(A, 1, 1, "", 0, 0)[0]
        sw.ActivateDoc3("a.sldprt", False, 1, 0)
        hid.show(sw, cast, d)
        end()
        self.assertTrue(d.Visible)
        self.assertTrue(hid.describe_docs(sw, cast)[0]["ours"])

    def test_a_helper_that_hides_its_own_open_does_not_change_the_active_document(self):
        sw = self.sw(HIS)
        hid.begin(sw, cast)
        sw.DocumentVisible(False, 1)
        sw.OpenDoc6(A, 1, 1, "", 0, 0)
        sw.DocumentVisible(True, 1)
        self.assertEqual(self.path(sw), HIS)
        sw.OpenDoc6(B, 1, 1, "", 0, 0)
        self.assertEqual(self.path(sw), B)

    def test_switches(self):
        sw = self.sw()
        self.assertTrue(sw.OpenDoc6(A, 1, 1, "", 0, 0)[0].Visible)  # outside a script (or fast=False)
        with mock.patch.dict(os.environ, SWMCP_HIDDEN_OPEN="0"):
            hid.begin(sw, cast)
            self.assertTrue(sw.OpenDoc6(B, 1, 1, "", 0, 0)[0].Visible)
            self.assertEqual(self.path(sw), B)

    def test_close_own_never_touches_another_document(self):
        sw = self.sw(HIS)
        end = hid.begin(sw, cast)
        sw.OpenDoc6(TOP, 2, 1, "", 0, 0)
        sw.OpenDoc6(A, 1, 1, "", 0, 0)[0].dirty = True
        end()
        self.assertEqual(hid.close_own(sw, cast), {"closed": ["top.sldasm", "master.sldprt"], "left_unsaved": ["a.sldprt"],
                                                   "not_ours": ["own.sldprt"]})
        self.assertEqual(hid.close_own(sw, cast, discard=True)["closed"], ["a.sldprt"])
        self.assertEqual([d.path for d in sw.all], [HIS])

    def test_one_the_user_took_over_is_not_ours_any_more(self):
        sw = self.sw()
        end = hid.begin(sw, cast)
        d = sw.OpenDoc6(A, 1, 1, "", 0, 0)[0]
        end()
        self.assertTrue(hid.describe_docs(sw, cast)[0]["ours"])
        d.Visible = True                                            # opened by hand from the File menu
        self.assertFalse(hid.describe_docs(sw, cast)[0]["ours"])

    def test_ledger_of_another_solidworks_does_not_count(self):
        sw = self.sw()
        hid.begin(sw, cast)()
        hid.begin(sw, cast)
        sw.OpenDoc6(A, 1, 1, "", 0, 0)
        self.assertIn(hid._norm(A), hid.read_ledger(42))
        self.assertEqual(hid.read_ledger(43), {})


@unittest.skipUnless(HAVE, "server dependencies (mcp, pywin32) not installed")
class Server(Base):
    """The real _run_script on the fake SolidWorks."""
    def setUp(self):
        super().setUp()
        sw_guard.install(self.mod)
        self.addCleanup(sw_guard.uninstall, self.mod)
        self.fake = self.sw()
        H = types.ModuleType("sw_helpers")
        H.swApp, H.cast = self.fake, cast
        H.C = types.SimpleNamespace(swOpenDocOptions_Silent=1, swOpenDocOptions_ReadOnly=2, swDontRebuildActiveDoc=1,
                                    swShowErrorsEveryRebuild=77, swInputDimValOnCreate=10)
        H.enum_name, H.dialogs = lambda e, v: v, lambda: []
        self.fake.GetUserPreferenceToggle, self.fake.SetUserPreferenceToggle = lambda k: True, lambda k, v: None
        H.docs = lambda: list(self.fake.GetDocuments())
        H.__all__ = ["opened", "open_doc", "close_doc", "activate", "close_own"]
        for n in H.__all__:
            setattr(H, n, getattr(ct, n))
        for p in (mock.patch.dict(sys.modules, sw_helpers=H), mock.patch.object(ct, "_log", lambda *a, **k: None),
                  mock.patch.object(server, "_get_sw", lambda: self.fake), mock.patch.object(server, "_cast", cast),
                  mock.patch.object(server, "_helpers", lambda sw: H)):
            p.start()
            self.addCleanup(p.stop)

    def run_script(self, code):
        return server._run_script(f"A, B, HIS = {A!r}, {B!r}, {HIS!r}\n" + code if not code.startswith("close_own") else code,
                                  True, False, "<sw_script>", io.StringIO())

    def test_note_when_a_document_is_left_open(self):
        r = self.run_script("open_doc(A)")
        self.assertIn("a.sldprt", r["notes"][0])
        self.assertIsNone(self.run_script("with opened(B) as d: pass")["notes"])

    def test_caught_fault_stops_saves_nothing_and_blocks_the_next_script(self):
        for swallowed in ("try:\n    d.Boom()\nexcept Exception:\n    pass\nd.Save3(1, 0, 0)", "d.Boom()"):
            self.fake.pid += 1
            self.fake.all.clear()
            r = self.run_script("d = open_doc(A)\nstate['d'] = d\n" + swallowed)
            self.assertFalse(r["ok"])
            self.assertEqual(r["error"]["kind"], "restart_needed")
            self.assertIn("d.Boom()", r["error"]["code"])
            self.assertEqual(server._state["vars"].pop("d").saved, 0)
            self.assertEqual(self.fake.all, [])                     # opened by the script, unchanged: closed
            with open(os.path.join(self.tmp.name, "restart_needed.json"), encoding="utf-8") as fh:
                rec = json.load(fh)
            self.assertEqual((rec["sw_pid"], rec["docs"]), (self.fake.pid, []))
            r2 = self.run_script("x = 1")
            self.assertEqual((r2["ok"], r2["error"]["kind"]), (False, "restart_needed"))
        self.assertIsNone(sw_fault._state["pid"])

    def test_after_a_fault_only_own_documents_can_be_closed(self):
        self.fake._add(HIS, True)
        r = self.run_script("d = open_doc(A)\nd.dirty = True\nd.Boom()")
        self.assertEqual(r["error"]["after_fault"]["closed"]["left_unsaved"], ["a.sldprt"])
        self.assertEqual({d["path"]: d["ours"] for d in sw_fault.read()["docs"]}, {A: True, HIS: False})
        self.assertEqual(self.run_script("close_own(); x = 1")["error"]["kind"], "restart_needed")
        self.assertTrue(self.run_script("close_own(discard=True)")["ok"])
        self.assertEqual([d.path for d in self.fake.all], [HIS])
        self.assertEqual([d["path"] for d in sw_fault.read()["docs"]], [HIS])

    def test_a_new_solidworks_is_free_again(self):
        self.run_script("open_doc(A).Boom()")
        self.fake.pid += 1
        self.assertTrue(self.run_script("x = 1")["ok"])

    def test_switch_off(self):
        with mock.patch.dict(os.environ, SWMCP_FAULT_STOP="0"):
            r = self.run_script("open_doc(A).Boom()")
            self.assertEqual(r["error"]["kind"], "com_exception")
            self.assertTrue(self.run_script("x = 1")["ok"])

    def test_other_com_errors_do_not_stop(self):
        r = self.run_script("import pythoncom\ntry:\n    raise pythoncom.com_error(-2147352567, 'Exception occurred.', (0, None, None, None, 0, -2147467259), None)\n"
                            "except pythoncom.com_error:\n    result = 'went on'")
        self.assertEqual((r["ok"], r["data"]), (True, "went on"))

    def test_real_com_error_is_recognised(self):
        self.assertTrue(sw_fault.is_fault(pythoncom.com_error(-2147417851, "The server threw an exception.", None, None)))
        self.assertTrue(sw_fault.is_fault(pythoncom.com_error(-2147352567, "x", (0, None, None, None, 0, -2147417851), None)))
        self.assertFalse(sw_fault.is_fault(ValueError(-2147417851)))

    def test_members_exist_in_the_installed_type_library(self):
        hid.uninstall()
        try:
            mod = server._load_typelibs()
        except Exception as e:  # noqa: BLE001
            self.skipTest(f"SolidWorks type library not available: {e}")
        self.addCleanup(server._state.__setitem__, "mod", None)
        want = [(c, m) for c, ms in hid.RENAMERS.items() for m in ms] + [("IAssemblyDoc", "InterferenceDetectionManager")]
        want += [("IAssemblyDoc", m) for m in hid.ASM_EDIT]
        want += [(c, m) for c, ms in hid.SKETCH_EDIT.items() for m in ms]
        want += [("ISldWorks", m) for ms in (hid.OPENERS, hid.CREATORS, hid.ACTIVATORS, hid.CLOSERS, ("DocumentVisible", "ActiveDoc"))
                for m in ms] + [("IModelDoc2", "SaveBMP"), ("IModelDoc2", "ClosestDistance"), ("IComponent2", "GetBox")]
        self.assertEqual(sorted(hid.install(mod, cast)), sorted(want))
        self.assertIn("Visible", mod.IModelDoc2._prop_map_put_)


if __name__ == "__main__":
    unittest.main()
