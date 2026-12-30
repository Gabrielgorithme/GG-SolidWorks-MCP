"""Unit tests of swmcp_core (no SolidWorks, no pywin32). Run: python -m unittest discover -s tests
The error texts are real ones from the agent call log (paths shortened)."""
import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import swmcp_core as core  # noqa: E402


def tb(line, exc, extra_frame=None):
    frames = ['Traceback (most recent call last):',
              '  File "X:\\mcp\\sw2025\\server.py", line 381, in _run_script',
              '    exec(compile(code, "<sw_script>", "exec"), ns)',
              f'  File "<sw_script>", line {line}, in <module>']
    if extra_frame:
        frames += [f'  File "{extra_frame}", line 600, in __call__', '    self._oleobj_.Invoke(...)']
    return "\n".join(frames + [exc])


class Classify(unittest.TestCase):
    def test_feature_by_name_on_modeldoc(self):
        msg = ("'<win32com.gen_py.SldWorks 2025 Type Library.IModelDoc2 instance at 0x2350>' "
               "object has no attribute 'FeatureByName'")
        code = "d = active_doc()\nf = d.FeatureByName('Boss-Extrude1')\n"
        e = core.classify("AttributeError", msg, tb(2, "AttributeError: " + msg), code,
                          members=lambda i: ["FeatureByPositionReverse", "FirstFeature"])
        self.assertEqual(e["kind"], "wrong_api_name")
        self.assertEqual(e["line"], 2)
        self.assertIn("feature(doc, name)", e["hint"])
        self.assertIn("d.FeatureByName", e["code"])

    def test_unknown_name_gets_closest_and_signature(self):
        msg = ("'<win32com.gen_py.SldWorks 2025 Type Library.IMate2 instance at 0x1>' object has no "
               "attribute 'Aligment'")
        e = core.classify("AttributeError", msg, tb(1, "x"), "m.Aligment\n",
                          signatures=lambda n: None, members=lambda i: ["Alignment", "Flipped", "Type"])
        self.assertEqual(e["kind"], "wrong_api_name")
        self.assertIn("Alignment", e["hint"])

    def test_none_result(self):
        msg = "'NoneType' object has no attribute 'Transform2'"
        e = core.classify("AttributeError", msg, tb(3, "AttributeError: " + msg), "a\nb\nc.Transform2\n")
        self.assertEqual(e["kind"], "none_result")
        self.assertIn("comp()", e["hint"])

    def test_tuple_result(self):
        msg = "'tuple' object has no attribute 'QueryInterface'"
        e = core.classify("AttributeError", msg, tb(1, msg), "b=cast(c.GetBodies3(0),'IBody2')\n")
        self.assertEqual(e["kind"], "tuple_result")
        self.assertIn("bodies(comp)", e["hint"])

    def test_imate2_cast(self):
        msg = "L'objet ne supporte pas IMate2 (No such interface supported)"
        e = core.classify("TypeError", msg, tb(1, "TypeError: " + msg), "ms=mates(d)\n")
        self.assertEqual(e["kind"], "cast_failed")
        self.assertIn("inplace", e["hint"])

    def test_late_bound_str_not_callable(self):
        e = core.classify("TypeError", "'str' object is not callable", tb(4, "x"),
                          "1\n2\n3\nif f.GetTypeName2()=='MateGroup': pass\n")
        self.assertEqual(e["kind"], "late_bound")
        self.assertIn("cast", e["hint"])

    def test_member_not_found_dynamic(self):
        t = tb(5, "pywintypes.com_error: (-2147352573, 'Member not found.', None, None)",
               extra_frame="X:\\venv\\win32com\\client\\dynamic.py")
        e = core.classify("com_error", "(-2147352573, 'Member not found.', None, None)", t, "\n" * 4 + "f=f.GetNextFeature()\n")
        self.assertEqual(e["kind"], "late_bound")

    def test_type_mismatch_attaches_signature(self):
        sigs = {"ReloadOrReplace": "IModelDocExtension: int ReloadOrReplace(bool ReadOnly, string ReplaceFileName, bool DiscardChanges, bool ForceReload)"}
        code = "ext = d.Extension\nprint(ext.ReloadOrReplace(False, p, True))\n"
        e = core.classify("com_error", "(-2147352571, 'Type mismatch.', None, 4)",
                          tb(2, "pywintypes.com_error: (-2147352571, 'Type mismatch.', None, 4)"), code,
                          signatures=sigs.get)
        self.assertEqual(e["kind"], "type_mismatch")
        self.assertIn("ForceReload", e["signature"])
        self.assertIn("ReloadOrReplace", e["hint"])

    def test_rename_type_mismatch(self):
        code = "mf = cast(m,'IFeature'); mf.Name = 'Angle4'\n"
        t = tb(1, "pywintypes.com_error: (-2147352571, 'Type mismatch.', None, 1)",
               extra_frame="X:\\venv\\win32com\\client\\__init__.py\", line 600, in __setattr__\n  File \"y")
        t = t.replace("in __call__", "in __setattr__")
        e = core.classify("com_error", "(-2147352571, 'Type mismatch.', None, 1)", t, code)
        self.assertEqual(e["kind"], "type_mismatch")
        self.assertIn("rename(", e["hint"])

    def test_sw_gone_beats_everything(self):
        msg = "(-2147417848, 'The object invoked has disconnected from its clients.', None, None)"
        e = core.classify("com_error", msg, tb(1, msg), "x\n")
        self.assertEqual(e["kind"], "sw_gone")
        self.assertIn("Do not retry", e["hint"])

    def test_dialog_refusal(self):
        msg = "SolidWorks has an open dialog, refusing to continue: [(1, '#32770', \"What's Wrong\")]"
        self.assertEqual(core.classify("RuntimeError", msg, tb(1, msg), "x\n")["kind"], "dialog_open")

    def test_numpy_missing(self):
        e = core.classify("ModuleNotFoundError", "No module named 'numpy'", tb(1, "x"), "import numpy\n")
        self.assertEqual(e["kind"], "module_missing")
        self.assertIn("numpy", e["hint"])

    def test_name_error_mentions_state(self):
        e = core.classify("NameError", "name 'd' is not defined", tb(1, "x"), "print(d)\n")
        self.assertEqual(e["kind"], "name_error")
        self.assertIn("state['d']", e["hint"])

    def test_helper_lookup_error_is_not_found(self):
        e = core.classify("LookupError", "component 'Tensionr-1' not found; closest: Tensioner-1 (of 12)",
                          tb(1, "x"), "comp('Tensionr-1')\n")
        self.assertEqual(e["kind"], "not_found")
        self.assertIn("Tensioner-1", e["hint"])

    def test_server_threw(self):
        msg = "(-2147417851, 'The server threw an exception.', None, None)"
        e = core.classify("com_error", msg, tb(1, msg), "dd=d.AddDimension2(0.01, 0.02, 0)\n",
                          signatures=lambda n: "IModelDoc2: object AddDimension2(double X, double Y, double Z)")
        self.assertEqual(e["kind"], "com_exception")
        self.assertIn("AddDimension2", e["signature"])

    def test_plain_bug_suggests_helper(self):
        e = core.classify("IndexError", "list index out of range", tb(1, "x"),
                          "fl=[c for c in comps if c.Name2 == 'X-1'][0]\n")
        self.assertEqual(e["kind"], "script_error")
        self.assertIn("comp(asm, name)", e["hint"])

    def test_callbacks_that_raise_do_not_break(self):
        def boom(_):
            raise RuntimeError("no typelib")
        e = core.classify("com_error", "(-2147352571, 'Type mismatch.', None, 1)", tb(1, "x"),
                          "a.Foo(1)\n", signatures=boom, members=boom)
        self.assertEqual(e["kind"], "type_mismatch")
        self.assertIsNone(e["signature"])

    def test_script_file_name(self):
        t = 'Traceback (most recent call last):\n  File "C:\\s\\job.py", line 7, in <module>\nNameError: x'
        self.assertEqual(core.script_line(t, "C:\\s\\job.py"), 7)


class RunFromFile(unittest.TestCase):
    """A script that runs a file: the error is about the line in that file, not the exec() that ran it."""
    CODE = "exec(open(p).read())\n"

    def frames(self, name, text, *more):
        return "\n".join(["Traceback (most recent call last):", '  File "X:\\mcp\\sw2025\\server.py", line 546, in _run_script',
                          '    exec(compile(code, filename, "exec"), ns)', '  File "<sw_script>", line 1, in <module>',
                          f'  File "{name}", line 45, in <module>'] + ([f"    {text}"] if text else []) + list(more) + ["boom"])

    def test_named_file(self):
        t = self.frames("X:\\jobs\\part.py", "f = d.InsertThing(1, 2)", '  File "X:\\venv\\gen_py\\sw.py", line 9, in InsertThing',
                        "    return self._oleobj_.InvokeTypes(1)")
        e = core.classify("com_error", "(-2147352571, 'Type mismatch.', None, 1)", t, self.CODE,
                          signatures=lambda n: "InsertThing(a, b, c)" if n == "InsertThing" else None)
        self.assertEqual((e["line"], e["at"], e["code"]), (1, "part.py:45", "f = d.InsertThing(1, 2)"))
        self.assertEqual(e["signature"], "InsertThing(a, b, c)")
        s = core.short_traceback(t)
        self.assertIn("part.py:45", s)
        self.assertNotIn("sw.py", s)
        self.assertNotIn("server.py", s)

    def test_exec_of_text(self):
        t = self.frames("<string>", "")
        e = core.classify("IndexError", "list index out of range", t, self.CODE)
        self.assertEqual((e["at"], e["code"]), ("<string>:45", "exec(open(p).read())"))
        self.assertIn("line 45", e["hint"])
        self.assertIn("compile(", e["hint"])
        self.assertIn("<string>:45", core.short_traceback(t))

    def test_function_of_the_script_called_from_the_file(self):
        t = self.frames("X:\\jobs\\part.py", "go()", '  File "<sw_script>", line 2, in go')
        e = core.classify("IndexError", "list index out of range", t, "exec(x)\n  a[3]\n")
        self.assertEqual((e["line"], e["code"], e.get("at")), (2, "a[3]", None))

    def test_plain_script_has_no_inner_line(self):
        self.assertNotIn("at", core.classify("IndexError", "x", tb(1, "x"), "a[3]\n"))


class WrongObject(unittest.TestCase):
    def test_dim_result_is_a_dict(self):
        msg = "'dict' object has no attribute 'SystemValue'"
        e = core.classify("AttributeError", msg, tb(1, msg), "print(dim(d, 'A@B').SystemValue)\n")
        self.assertIn("value_mm", e["hint"])
        self.assertNotIn("sw_api_lookup", e["hint"])

    def test_feature_returns_none(self):
        msg = "'NoneType' object has no attribute 'Select2'"
        e = core.classify("AttributeError", msg, tb(1, msg), "feature(d, 'x').Select2(False, 0)\n")
        self.assertEqual(e["kind"], "none_result")
        self.assertIn("feature(d, name) returns None", e["hint"])

    def test_same_title(self):
        msg = "OpenDoc6 failed for A.SLDPRT: error 65536 (swFileWithSameTitleAlreadyOpen), warning 0"
        e = core.classify("RuntimeError", msg, tb(1, msg), "d = open_doc(p)\n")
        self.assertEqual(e["kind"], "same_title_open")
        self.assertIn("close_own()", e["hint"])


class Text(unittest.TestCase):
    def test_short_traceback_drops_server_frames(self):
        t = tb(2, "AttributeError: boom", extra_frame="X:\\venv\\win32com\\client\\dynamic.py")
        s = core.short_traceback(t)
        self.assertIn("<sw_script>:2", s)
        self.assertNotIn("server.py", s)
        self.assertNotIn("dynamic.py", s)
        self.assertIn("AttributeError: boom", s)

    def test_cap(self):
        txt = "A" * 3000 + "B" * 30000 + "END"
        out, cut = core.cap_text(txt, 10000)
        self.assertTrue(cut)
        self.assertLessEqual(len(out), 10100)
        self.assertTrue(out.startswith("AAA"))
        self.assertTrue(out.endswith("END"))
        self.assertEqual(core.cap_text("short", 100), ("short", False))

    def test_spill_and_data_dir(self):
        with tempfile.TemporaryDirectory() as d:
            os.environ["SWMCP_DATA_DIR"] = d
            try:
                p = core.spill("hello", "t")
                self.assertTrue(p.startswith(d))
                with open(p, encoding="utf-8") as fh:
                    self.assertEqual(fh.read(), "hello")
            finally:
                del os.environ["SWMCP_DATA_DIR"]

    def test_late_bound_style(self):
        self.assertTrue(core.late_bound_style('if f.GetTypeName2 == "MateGroup": pass'))
        self.assertTrue(core.late_bound_style("t = f.GetTypeName2\n"))
        self.assertFalse(core.late_bound_style('if f.GetTypeName2() == "MateGroup": pass'))
        self.assertFalse(core.late_bound_style("x = comp('A-1').Name2"))

    def test_read_script(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "s.py")
            with open(p, "w", encoding="utf-8") as fh:
                fh.write("print(1)\n")
            code, fn = core.read_script(p)
            self.assertEqual(code, "print(1)\n")
            self.assertEqual(fn, os.path.abspath(p))
            with self.assertRaises(FileNotFoundError):
                core.read_script(os.path.join(d, "none.py"))

    def test_jsonable(self):
        class Fake:
            def __repr__(self):
                return "<win32com.gen_py.SldWorks 2025 Type Library.IFeature instance at 0x1>"
        j = core.jsonable({"a": 1.123456789, "b": (1, 2), "f": Fake(), "n": float("nan")})
        self.assertEqual(j, {"a": 1.123457, "b": [1, 2], "f": "<IFeature>", "n": "nan"})

    def test_envelope_and_text(self):
        env = core.envelope(False, "out\n", {"type": "NameError", "message": "x", "line": 3, "hint": "h"},
                            job_id=4, elapsed_s=1.234)
        self.assertEqual(env["ok"], False)
        self.assertEqual(env["elapsed_s"], 1.2)
        t = core.render_text(env)
        self.assertIn("--- ERREUR ---", t)
        self.assertIn("hint: h", t)
        run = core.envelope(True, "", state="running", job_id=9, elapsed_s=50)
        self.assertIn("sw_job_result(9)", core.render_text(run))

    def test_wait_default_env(self):
        os.environ["SWMCP_DEFAULT_WAIT_S"] = "290"
        try:
            self.assertEqual(core.default_wait_s(), 290.0)
        finally:
            del os.environ["SWMCP_DEFAULT_WAIT_S"]
        self.assertEqual(core.default_wait_s(), 50.0)


class Windows(unittest.TestCase):
    MAIN = 100

    def test_balloon_tip_is_not_a_dialog(self):
        w = [{"hwnd": 5, "cls": "swBalloonTip", "title": "", "owner": self.MAIN},
             {"hwnd": 6, "cls": "SysShadow", "title": "", "owner": 0},
             {"hwnd": 7, "cls": "swWelcomeScreen", "title": "Welcome", "owner": self.MAIN},
             {"hwnd": 8, "cls": "Afx:400000:8", "title": "", "owner": 0}]  # unowned tool window
        self.assertEqual(core.classify_windows(w, self.MAIN, True), [])

    def test_modal_dialog(self):
        w = [{"hwnd": 9, "cls": "#32770", "title": "Modify", "owner": self.MAIN}]
        d = core.classify_windows(w, self.MAIN, False)
        self.assertEqual(d, [{"hwnd": 9, "class": "#32770", "title": "Modify", "modal": True}])
        self.assertFalse(core.classify_windows(w, self.MAIN, True)[0]["modal"])

    def test_owned_window_counts(self):
        w = [{"hwnd": 10, "cls": "Afx:custom", "title": "What's Wrong", "owner": self.MAIN}]
        self.assertEqual(len(core.classify_windows(w, self.MAIN, True)), 1)


class TreeAndPing(unittest.TestCase):
    def test_tree_summary(self):
        t = {"document": {"titre": "A"}, "erreurs": [],
             "references_externes": [{"statut": 0, "modele": "x"}, {"statut": 3}],
             "nb_composants": 3,
             "composants": [{"nom": "a-1", "etat": "résolu", "contrainte": "totalement contraint", "fixe": False},
                            {"nom": "b-1", "etat": "résolu", "contrainte": "sous-contraint", "fixe": False},
                            {"nom": "c-1", "etat": "supprimé", "contrainte": "inconnu", "fixe": True}],
             "contraintes": [{"nom": "Coincident1", "erreur": None, "supprimee": False},
                             {"nom": "Concentric2", "erreur": {"code": 47}, "supprimee": True}]}
        s = core.tree_summary(t)
        self.assertEqual(s["nb_composants"], 3)
        self.assertEqual([c["nom"] for c in s["a_voir"]], ["b-1"])
        self.assertEqual(s["contraintes_en_erreur"][0]["nom"], "Concentric2")
        self.assertEqual(s["contraintes_supprimees"], 1)
        self.assertEqual(s["references_externes"], 2)
        self.assertEqual(len(s["references_cassees"]), 1)

    def test_ping_next(self):
        self.assertEqual(core.ping_next(True)[0], "ok")
        self.assertEqual(core.ping_next(True, busy={"job_id": 3, "label": "script", "age_s": 9})[0], "busy_wait")
        self.assertEqual(core.ping_next(False, error_kind="sw_gone")[0], "sw_not_running")
        self.assertEqual(core.ping_next(True, dialogs=[{"modal": True}])[0], "dialog_open")
        self.assertEqual(core.ping_next(True, dialogs=[{"modal": False}])[0], "ok")



class WrongArguments(unittest.TestCase):
    def test_arg_count_gets_signature(self):
        # seen live on SolidWorks 2025 SP5 (stage 2)
        msg = "IModelDocExtension.GetWhatsWrongCount() takes 1 positional argument but 4 were given"
        e = core.classify("TypeError", msg, "", "e = x\nprint(e.GetWhatsWrongCount(1, 2, 3))",
                          signatures=lambda n: "int GetWhatsWrongCount()" if n == "GetWhatsWrongCount" else None)
        self.assertEqual(e["kind"], "wrong_arguments")
        self.assertEqual(e["signature"], "int GetWhatsWrongCount()")
        e = core.classify("TypeError", "IModelDoc2.Save3() missing 1 required positional argument: 'Warnings'", "", "")
        self.assertEqual(e["kind"], "wrong_arguments")
        self.assertIn("sw_api_lookup('IModelDoc2', 'Save3')", e["hint"])

    def test_plain_python_typeerror_untouched(self):
        e = core.classify("TypeError", "f() takes 1 positional argument but 2 were given", "", "")
        self.assertNotEqual(e["kind"], "wrong_arguments")

if __name__ == "__main__":
    unittest.main()
