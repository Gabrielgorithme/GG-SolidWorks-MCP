"""sw_version: documents made in an older SolidWorks. COM mocked: no SolidWorks."""
import os
import sys
import tempfile
import types
import unittest
from unittest import mock

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "tests"))
import sw_guard  # noqa: E402
import sw_hidden as hid  # noqa: E402
import sw_version as ver  # noqa: E402
import swmcp_core as core  # noqa: E402
import test_hidden as th  # noqa: E402
from test_hidden import A, B, HIS, MASTER, TOP, cast  # noqa: E402
try:
    import cad_tools as ct  # noqa: E402
    import sw_helpers as H  # noqa: E402
    HAVE = True
except Exception:  # noqa: BLE001 - pywin32 missing
    HAVE = False

OLD, NOW = ("17000[2024/100]", "18000[2025/60]"), ("18000[2025/60]", "20000[2027/10]")


class Ext:
    NeedsRebuild2 = 0

    def __init__(self, doc):
        self.Document = doc
        self.says, self.used, self.props = True, (), {"PartNo": "12"}

    def IsConverted(self):
        return self.says and self.Document.old

    def GetDependencies(self, *_a):
        raise AssertionError("faults in SolidWorks 2027")

    def CustomPropertyManager(self, _config):
        return types.SimpleNamespace(GetNames=lambda: tuple(self.props), Get4=lambda n, _c: (True, self.props[n], ""))

    def SaveAs3(self, path, version, Options, data=None):
        self.Document.written.append(path)
        return True, 0, 0


def make_mod():
    """The small SolidWorks of test_hidden, with files that an older version made (sw.old)."""
    m = th.make_mod()

    def init(self, sw, path, visible, _base=m.IModelDoc2.__init__):
        _base(self, sw, path, visible)
        self.old = path in getattr(sw, "old", ())
        self.dirty, self.stamp, self.names, self.written = self.old, 5, ["Sketch1", "Boss1"], []
        self.Extension, self.MaterialPropertyValues = Ext(self), (1, 1, 1)
        self.FeatureManager = types.SimpleNamespace(
            GetFeatures=lambda _top: tuple(types.SimpleNamespace(Name=n) for n in self.names))

    def save3(self, *_a):
        self.saved += 1
        self.dirty = self.old = False
        self.sw.old = set(getattr(self.sw, "old", ())) - {self.path}
        return True, 0, 0
    D = m.IModelDoc2
    D.__init__, D.Save3 = init, save3
    D.GetUpdateStamp = lambda self: self.stamp
    D.GetConfigurationNames = lambda self: ("Default",)
    D.GetEquationMgr = lambda self: None
    D.GetMaterialPropertyName2 = lambda self, _c, _d: ("Steel", "db")
    D.VersionHistory = lambda self: OLD + NOW if self.old else NOW
    D.SaveAs3 = lambda self, path, Version, Options: self.written.append(path) or 0
    m.IAssemblyDoc.GetComponents = lambda self, _top: tuple(
        types.SimpleNamespace(GetPathName=lambda p=p: p) for p in self.Extension.used)
    m.ISldWorks.VersionHistory = lambda self, path: OLD if path in getattr(self, "old", ()) else NOW
    m.IModelDocExtension = Ext
    return m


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
        sw_guard.install(self.mod)
        self.addCleanup(sw_guard.uninstall, self.mod)
        hid.install(self.mod, cast)
        self.sw = self.mod.ISldWorks()
        self.sw.old = {A, MASTER}
        ver.bind(self.sw, cast)
        self.addCleanup(ver.bind, None, None)
        self.end = hid.begin(self.sw, cast)

    def open(self, path):
        return self.sw.OpenDoc6(path, 2 if path == TOP else 1, 1, "", 0, 0)[0]


class Detect(Base):
    def test_converted_by_the_opening(self):
        self.assertTrue(ver.converted(self.open(A)))
        self.assertFalse(ver.converted(self.open(B)))

    def test_a_document_without_a_window_the_api_says_no_to(self):
        d = self.open(A)
        d.Extension.says = False
        self.assertTrue(ver.converted(d))                   # the file's own history is older

    def test_new_document_and_document_without_extension(self):
        d = self.open(A)
        d.path = ""
        self.assertFalse(ver.converted(d))
        self.assertFalse(ver.converted(types.SimpleNamespace(GetPathName=lambda: B)))


class Saves(Base):
    def test_a_direct_save_is_refused_until_allowed(self):
        d = self.open(A)
        with self.assertRaises(ver.UpgradeRefused) as cm:
            d.Save3(1, 0, 0)
        self.assertIn(A, str(cm.exception))
        self.assertIn("no longer open", str(cm.exception))
        self.assertEqual(d.saved, 0)
        with ver.allow_upgrade():
            d.Save3(1, 0, 0)
        self.assertEqual(d.saved, 1)
        d.Save3(1, 0, 0)                                    # now in the new format: an ordinary document
        self.assertEqual(self.open(B).Save3(1, 0, 0), (True, 0, 0))

    def test_an_override_left_open_ends_with_the_next_script(self):
        ver.allow_upgrade().__enter__()
        ver.bind(self.sw, cast)
        with self.assertRaises(ver.UpgradeRefused):
            self.open(A).Save3(1, 0, 0)

    def test_save_as_onto_itself_refused_copies_and_exports_allowed(self):
        d = self.open(A)
        with self.assertRaises(ver.UpgradeRefused):
            d.Extension.SaveAs3(A.upper(), 0, 1)
        with self.assertRaises(ver.UpgradeRefused):
            d.SaveAs3(A, 0, Options=1)
        d.Extension.SaveAs3("C:\\j\\copy.sldprt", 0, 1)
        d.Extension.SaveAs3("C:\\j\\a.step", 0, 1)
        self.assertEqual(d.written, ["C:\\j\\copy.sldprt", "C:\\j\\a.step"])

    def test_an_assembly_that_would_take_an_old_part_with_it(self):
        d = self.open(TOP)
        d.Extension.used = (MASTER,)
        with self.assertRaises(ver.UpgradeRefused) as cm:
            d.Save3(1, 0, 0)
        self.assertIn(MASTER, str(cm.exception))
        d.Extension.used = (B,)                         # the old part belongs to something else
        d.Save3(1, 0, 0)
        self.assertEqual(d.saved, 1)

    def test_an_old_part_opened_read_only_does_not_block_the_assembly(self):
        d = self.open(TOP)
        d.Extension.used = (MASTER,)
        self.sw.GetOpenDocumentByName(MASTER).IsOpenedReadOnly = lambda: True
        d.Save3(1, 0, 0)
        self.assertEqual(d.saved, 1)

    def test_a_document_that_does_not_answer_hides_no_other(self):
        d = self.open(TOP)
        d.Extension.used = (MASTER,)
        master, real = self.sw.GetOpenDocumentByName(MASTER), self.sw.GetDocuments
        dead = types.SimpleNamespace(GetPathName=mock.Mock(side_effect=RuntimeError("closing")))
        for silent in ((), ("GetSaveFlag", "IsOpenedReadOnly")):
            for name in silent:
                setattr(master, name, mock.Mock(side_effect=RuntimeError("busy")))
            with mock.patch.object(self.sw, "GetDocuments", lambda: (dead, *real()), create=True), \
                    self.assertRaises(ver.UpgradeRefused) as cm:
                d.Save3(1, 0, 0)
            self.assertIn(MASTER, str(cm.exception))

    def test_what_is_used_is_not_known(self):
        d = self.open(TOP)
        for used in ((), ("",)):                            # nothing, or components without a path
            d.Extension.used = used
            with self.assertRaises(ver.UpgradeRefused):
                d.Save3(1, 0, 0)
        self.sw.CloseDoc("top.sldasm")
        d.Save3(1, 0, 0)                                    # no old document open: nothing to doubt

    def test_a_drawing_counts_the_views_of_every_sheet(self):
        self.open(A)
        view = lambda p: types.SimpleNamespace(GetReferencedModelName=lambda: p)  # noqa: E731
        sheets, uses = [[view(""), view(B)], [view(""), view(TOP)]], {TOP: ("a", A)}
        draw = types.SimpleNamespace(GetPathName=lambda: "C:\\j\\d.slddrw", GetType=lambda: 3, GetViews=lambda: sheets,
                                     GetFirstView=lambda: types.SimpleNamespace(GetReferencedModelName=lambda: B,
                                                                                GetNextView=lambda: None))
        self.sw.GetDocumentDependencies2 = lambda p, *_a: uses.get(p)
        self.assertEqual(ver.would_upgrade(draw), [A])
        uses[TOP] = None                                    # an assembly that says nothing of its parts: a doubt
        self.assertEqual(ver.would_upgrade(draw), [A])
        uses[TOP] = ("b", B)
        self.assertEqual(ver.would_upgrade(draw), [])

    def test_form_tool(self):
        p = "C:\\j\\louver.sldftp"
        self.sw.old.add(p)
        with self.assertRaises(ver.UpgradeRefused):
            self.open(p).Save3(1, 0, 0)

    def test_menu_commands_that_save(self):
        ran = []
        for c in (self.mod.ISldWorks, self.mod.IModelDocExtension):
            c.RunCommand = lambda self, CommandID, NewTitle: ran.append(CommandID) or True
        self.mod.ISldWorks.RunBatchSaveProcess = lambda self: ran.append("batch") or True
        sw_guard.uninstall(self.mod)
        sw_guard.install(self.mod)
        self.addCleanup(lambda: [delattr(c, "RunCommand") for c in (Ext,)])
        b = self.open(B)
        b.dirty = True
        run = lambda n: self.sw.RunCommand(n, "")  # noqa: E731
        everything = (lambda: run(2), lambda: run(620), lambda: run(19), lambda: self.sw.RunCommand(CommandID=19, NewTitle=""),
                      lambda: b.Extension.RunCommand(2, ""), lambda: self.sw.RunBatchSaveProcess())
        for f in everything:                                # a current document: nothing to refuse
            f()
        self.assertEqual(len(ran), 6)
        for env in ({"SWMCP_READONLY": "1"}, {"SWMCP_DENY_PATHS": os.path.dirname(B)}):
            with mock.patch.dict(os.environ, env):
                for f in everything:
                    with self.assertRaises(PermissionError):
                        f()
                run(589)                                    # another command than a save
        a = self.open(A)                                    # without a window: in front for the scripts, not for SolidWorks
        for f in (*everything[:4], lambda: a.Extension.RunCommand(2, ""), everything[5]):
            with self.assertRaises(ver.UpgradeRefused):
                f()
        with ver.allow_upgrade():
            run(2)
        self.assertEqual(len(ran), 6 + 2 + 1)
        a.IsOpenedReadOnly = lambda: True
        run(19)

    def test_the_member_that_writes_the_converted_file(self):
        self.mod.ISldWorks.CheckpointConvertedDocument = lambda self, DocName: "written"
        sw_guard.uninstall(self.mod)
        sw_guard.install(self.mod)
        self.open(A), self.open(B)
        with self.assertRaises(ver.UpgradeRefused):
            self.sw.CheckpointConvertedDocument(A)
        with ver.allow_upgrade():
            self.assertEqual(self.sw.CheckpointConvertedDocument(DocName=A), "written")
        self.assertEqual(self.sw.CheckpointConvertedDocument(B), "written")

    def test_error_kind(self):
        e = core.classify("UpgradeRefused", "Save3 refused", "", "")
        self.assertEqual(e["kind"], "old_format")


class Closes(Base):
    def test_only_converted_is_closed_and_said(self):
        self.open(A)
        self.end()
        r = hid.close_own(self.sw, cast)
        self.assertEqual((r["closed"], r["left_unsaved"], r["converted"]), (["a.sldprt"], [], ["a.sldprt"]))

    def test_an_edit_or_a_doubt_keeps_it_open(self):
        def prop(d):
            d.Extension.props["PartNo"] = "13"

        def unreadable(d):
            d.FeatureManager = None
        for change, word in ((lambda d: d.names.append("Cut1"), "features"), (prop, "custom properties"),
                             (lambda d: setattr(d, "stamp", 6), "rebuilt or edited"), (unreadable, "could not be read"),
                             (lambda d: ver.forget(hid.key(d)), "no reading")):
            d = self.open(A)
            change(d)
            r = hid.close_own(self.sw, cast)
            self.assertEqual((r["closed"], r["left_unsaved"]), ([], ["a.sldprt"]), word)
            self.assertIn(word, r["why_left"]["a.sldprt"])
            self.assertEqual(hid.close_own(self.sw, cast, discard=True)["closed"], ["a.sldprt"])

    def test_nothing_is_read_after_a_fault(self):
        self.open(A)
        self.assertEqual(hid.close_own(self.sw, cast, look=False)["left_unsaved"], ["a.sldprt"])

    def test_shown_to_the_user_can_have_been_edited_by_him(self):
        d = self.open(A)
        hid.show(self.sw, cast, d)
        self.addCleanup(hid._shown.clear)
        self.assertEqual(hid.unsaved(d)[0], ver.UNKNOWN)

    def test_a_part_that_came_with_the_assembly(self):
        self.open(TOP)
        self.sw.CloseDoc("top.sldasm")
        self.assertEqual(self.sw.all, [])
        self.open(TOP)
        self.sw.GetOpenDocumentByName(MASTER).names.append("Cut1")
        self.sw.CloseDoc("top.sldasm")
        self.assertEqual([d.path for d in self.sw.all], [MASTER])
        self.assertIn("features", self.end()["left_open"][0])

    def test_closed_with_the_assembly_is_said(self):
        self.open(TOP)
        self.sw.CloseDoc("top.sldasm")
        self.assertEqual(self.end()["converted"], ["master.sldprt"])

    def test_close_own_says_what_it_did_not_check(self):
        self.open(B)
        self.assertNotIn("not_checked", hid.close_own(self.sw, cast))
        self.open(A)
        said = hid.close_own(self.sw, cast)["not_checked"]
        for word in ("names of dimensions", "colours", "summary information", "cut-list", "configurations", "visibility"):
            self.assertIn(word, said)

    def test_what_a_helper_edited_is_kept(self):
        d = self.open(A)
        ver.note_edited(d, "dim_rename")
        r = hid.close_own(self.sw, cast)
        self.assertEqual((r["closed"], r["why_left"]), ([], {"a.sldprt": "edited by dim_rename since it was opened"}))
        hid.close_own(self.sw, cast, discard=True)
        self.open(A)                                        # opened again: a new start
        self.assertEqual(hid.close_own(self.sw, cast)["closed"], ["a.sldprt"])
        self.open(TOP)
        ver.note_edited(self.sw.GetOpenDocumentByName(MASTER), "set_dim")
        self.sw.CloseDoc("top.sldasm")
        self.assertIn("edited by set_dim", self.end()["left_open"][0])

    def test_the_documents_left_are_listed_once(self):
        paths = [f"C:\\j\\p{i}.sldprt" for i in range(60)]
        self.sw.old |= set(paths)
        for p in paths:
            self.sw._add(p, False)
        self.open(B)
        hid._ledger_update(self.sw, cast, [hid._norm(p) for p in paths])
        asked, real = [], self.sw.GetDocuments
        with mock.patch.object(self.sw, "GetDocuments", lambda: asked.append(1) or real(), create=True):
            r = hid.close_own(self.sw, cast)
        self.assertEqual((len(r["left_unsaved"]), r["closed"]), (60, ["b.sldprt"]))
        self.assertLess(len(asked), 12)

    def test_more_parts_than_are_read_stay_open_with_the_reason(self):
        paths, add = [f"C:\\j\\p{i}.sldprt" for i in range(5)], self.sw._add
        self.sw.old |= set(paths)
        self.sw._add = lambda p, v: [add(x, False) for x in [p, *(paths if p == TOP else ())]][0]
        with mock.patch.object(ver, "MAX_NOTED", 3):
            self.open(TOP)
            self.sw.CloseDoc("top.sldasm")
        self.assertEqual(len(self.sw.all), 4)               # master.sldprt and one more were read and closed
        self.assertIn("no reading", hid.close_own(self.sw, cast)["why_left"]["p4.sldprt"])

    def test_marked_in_the_list(self):
        self.open(A), self.open(B)
        self.assertEqual([r.get("converted") for r in hid.describe_docs(self.sw, cast)], [True, None])


@unittest.skipUnless(HAVE, "pywin32 not installed")
class Helpers(Base):
    def setUp(self):
        super().setUp()
        C = types.SimpleNamespace(swSaveAsOptions_Silent=1, swOpenDocOptions_Silent=1, swOpenDocOptions_ReadOnly=2,
                                  swDocPART=1, swDocASSEMBLY=2, swDocDRAWING=3,
                                  swShowErrorsEveryRebuild=77, swInputDimValOnCreate=10)
        self.sw.GetUserPreferenceToggle, self.sw.SetUserPreferenceToggle = lambda k: True, lambda k, v: None
        for p in (mock.patch.multiple(H, swApp=self.sw, cast=cast, C=C, enum_name=lambda e, v: v),
                  mock.patch.dict(sys.modules, sw_helpers=H), mock.patch.object(ct, "_log", lambda *a, **k: None)):
            p.start()
            self.addCleanup(p.stop)

    def test_saving_helpers_refuse_and_upgrade_goes_ahead(self):
        d = self.open(A)
        for f in (ct.save_verified, lambda x: ct.save_watched(x, ["P-1"], {})):
            with self.assertRaises(ver.UpgradeRefused):
                f(d)
        self.assertEqual(d.saved, 0)
        ct.save_verified(d, upgrade=True)
        self.assertEqual(d.saved, 1)

    def test_save_dirty_saves_the_others(self):
        a, b = self.open(A), self.open(B)
        b.dirty = True
        for d in (a, b):
            d.IsOpenedReadOnly = lambda: False
        with mock.patch.object(H, "docs", lambda: [a, b]):
            r = {x["document"]: x for x in H.save_dirty()}
            self.assertEqual((a.saved, b.saved, r[A]["ok"], r[B]["ok"]), (0, 1, False, True))
            self.assertIn("older SolidWorks", r[A]["refus"])
            H.save_dirty(upgrade=True)
        self.assertEqual(a.saved, 1)

    def test_save_dirty_reads_the_open_documents_once(self):
        tops, asked, real = [self.mod.IAssemblyDoc(self.sw, f"C:\\j\\s{i}.sldasm", False) for i in range(20)], [], self.sw.GetDocuments
        for d in tops:
            d.dirty = True
        with mock.patch.object(H, "docs", lambda: tops), \
                mock.patch.object(self.sw, "GetDocuments", lambda: asked.append(1) or real(), create=True):
            H.save_dirty(dry_run=True)
            n = len(asked)
            H.save_dirty()
        self.assertLessEqual(n, 1)
        self.assertEqual([d.saved for d in tops], [1] * 20)
        self.open(TOP).Extension.used = (MASTER,)           # read again afterwards
        with self.assertRaises(ver.UpgradeRefused):
            self.sw.GetOpenDocumentByName(TOP).Save3(1, 0, 0)

    def test_close_doc(self):
        self.assertTrue(ct.close_doc(self.open(A)))
        d = self.open(A)
        d.stamp = 9
        self.assertFalse(ct.close_doc(d))
        self.assertTrue(ct.close_doc(d, only_if_clean=False))

    def test_the_editing_helpers_mark_what_they_edit(self):
        import sketch_intent as si
        d, dim = self.open(A), types.SimpleNamespace(FullName="D1@S@a.Part", SystemValue=0.01, GetType=lambda: 0,
                                                     SetSystemValue3=lambda *a: 0)
        self.mod.IModelDoc2.Parameter = lambda _d, n: None if n.startswith("New") else dim
        stop = mock.Mock(side_effect=ArithmeticError)       # the edit itself is not what is tested
        with mock.patch.multiple(H, features=lambda *a, **k: [], feature=lambda *a: types.SimpleNamespace(
                Name="F", GetChildren=lambda: (), Select2=stop), whats_wrong=lambda *a: [], _sk_activate=stop), \
                mock.patch.multiple(si, _eq=stop, _own_names=lambda f: set(), _pick_sketch=stop, _nearest_edge=stop), \
                mock.patch.multiple(ct, feature=lambda _d, n: None if n == "G" else types.SimpleNamespace(Name=n)), \
                mock.patch.object(H, "sketch_usage", lambda *a: [{"esquisse": "S", "sans_usage": True}]), \
                mock.patch.object(self.mod.IModelDoc2, "ForceRebuild3", stop, create=True), \
                mock.patch.object(self.mod.IModelDoc2, "ClearSelection2", stop, create=True):
            for name, f in {"dim_rename": lambda: si.dim_rename(d, "D1@S", "New"),
                            "set_dim": lambda: ct.set_dim(d, "D1@S", value_mm=3, rebuild=False),
                            "rename": lambda: ct.rename(d, "F", "G"),
                            "fillet_reapply": lambda: ct.fillet_reapply(d, []),
                            "globals_set": lambda: si.globals_set(d, {"W": 1}),
                            "sketch_edit": lambda: si.sketch_edit(d, "F"),
                            "fold_delete": lambda: si.fold_delete(d, "F"),
                            "extrude_named": lambda: si.extrude_named(d, "S", "E", 5),
                            "revolve_named": lambda: si.revolve_named(d, "S", "E"),
                            "sweep_named": lambda: si.sweep_named(d, "S", (0, 0, 0), "E"),
                            "fillet_named": lambda: si.fillet_named(d, "E", 1, [(0, 0, 0)]),
                            "plane_named": lambda: si.plane_named(d, "P", "F", 5),
                            "sketch_define": lambda: H.sketch_define(d),
                            "sketch_spline_redraw": lambda: H.sketch_spline_redraw(d, "F"),
                            "sketch_delete_unused": lambda: H.sketch_delete_unused(d, ["S"], dry_run=False)}.items():
                ver._edited.clear()
                try:
                    f()
                except (ArithmeticError, AttributeError, TypeError):
                    pass
                self.assertEqual(list(ver._edited.values()), [name])
                self.assertEqual(hid.unsaved(d)[0], ver.EDITED)

    def test_the_script_notes_name_the_closed_parts(self):
        import io
        import server
        self.end()
        with mock.patch.multiple(server, _get_sw=lambda: self.sw, _sw_state=lambda *a: {}, _helpers=lambda _s: H, _cast=cast,
                                 _active_doc=lambda: None):
            r = server._run_script(f"swApp.OpenDoc6({TOP!r}, 2, 1, '', 0, 0)\nswApp.CloseDoc('top.sldasm')", True, False,
                                   "<sw_script>", io.StringIO())
        self.assertTrue(r["ok"], r["error"])
        said = " ".join(r["notes"] or ())
        self.assertIn("master.sldprt", said)
        self.assertIn("names of dimensions", said)

    def test_a_dimension_of_a_component_marks_its_part(self):
        top = self.open(TOP)
        dim = types.SimpleNamespace(FullName="D1@S@master.Part", SystemValue=0.01, GetType=lambda: 0, SetSystemValue3=lambda *a: 0)
        self.mod.IModelDoc2.Parameter = lambda _d, n: dim
        with mock.patch.object(H, "whats_wrong", lambda *a: []):
            ct.set_dim(top, "D1@S@master-1", value_mm=3, rebuild=False)
        self.sw.CloseDoc("top.sldasm")
        self.assertEqual([d.path for d in self.sw.all], [MASTER])

    def test_reload(self):
        d = ct.reload(self.open(A))
        d.names.append("Cut1")
        with self.assertRaises(RuntimeError):
            ct.reload(d)

    def test_sketch_of_an_unsaved_document_is_activated_beside_another_unsaved_one(self):
        d, other = (types.SimpleNamespace(GetPathName=lambda: "", GetTitle=lambda t=t: t) for t in ("Part2", "Part1"))
        calls = []
        app = types.SimpleNamespace(ActiveDoc=other, ActivateDoc3=lambda *a: calls.append(a))
        with mock.patch.multiple(H, swApp=app, C=types.SimpleNamespace(swDontRebuildActiveDoc=1)):
            H._sk_activate(d)
            app.ActiveDoc = d
            H._sk_activate(d)
        self.assertEqual(calls, [("Part2", False, 1, 0)])

    def test_ping_and_state_mark_it(self):
        import server
        a, b = self.open(A), self.open(B)
        b.dirty = True
        self.sw.RevisionNumber = lambda: "35.0.0"
        with mock.patch.multiple(server, _get_sw=lambda: self.sw, _sw_state=lambda *a: {}):
            for doc, mark in ((a, True), (b, None)):
                with mock.patch.object(server, "_active_doc", lambda: doc):
                    r = server._ping()["data"]["active_doc"]
                    self.assertEqual((r["dirty"], r.get("converted")), (True, mark))

    def test_save_state(self):
        d = self.open(A)
        r = ct.save_state(d)
        self.assertEqual((r["dirty"], r["converted"], r["real_edit"], r["would_upgrade"]), (True, True, False, [A]))
        d.stamp = 9
        self.assertIsNone(ct.save_state(d)["real_edit"])


if __name__ == "__main__":
    unittest.main()
