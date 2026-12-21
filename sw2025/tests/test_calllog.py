"""Call log writer and fluency report, on synthetic data. No SolidWorks, no COM."""
import json
import os
import sys
import tempfile
import unittest
from unittest import mock

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "tools"))
import sw_calllog as cl  # noqa: E402
import fluency_report as fr  # noqa: E402


def fail_env(kind="wrong_api_name", hint="use feature(doc, name)", code="f = d.FeatureByName('Boss1')",
             message=r"cannot open C:\Users\someone\Projects\Widget.SLDPRT", doc=r"C:\Users\someone\Asm.SLDASM"):
    return {"ok": False, "stdout": "", "sw": {"active_doc": doc},
            "error": {"kind": kind, "type": "AttributeError", "code": code, "message": message, "hint": hint}}


class Writer(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.env = mock.patch.dict(os.environ, {"SWMCP_LOG_DIR": self.tmp.name, "SWMCP_SESSION_TAG": "task-7"})
        self.env.start()

    def tearDown(self):
        self.env.stop()
        self.tmp.cleanup()

    def read(self):
        rows = []
        for f in sorted(os.listdir(self.tmp.name)):
            with open(os.path.join(self.tmp.name, f), encoding="utf-8") as fh:
                rows += [json.loads(x) for x in fh]
        return rows

    def test_line_content_and_no_full_paths(self):
        code = "d = active_doc()\nm = mass(d)\nb = d.Extension.CreateMassProperty2()\nf = d.FeatureByName('Boss1')\n"
        p = cl.record("sw_run_script", fail_env(), 0.4321, code, cl.helpers_used(code, ["mass", "comp"]), 2, True)
        self.assertTrue(os.path.basename(p).startswith("calls_"))
        (r,) = self.read()
        self.assertEqual((r["tool"], r["ok"], r["kind"], r["hint"]), ("sw_run_script", False, "wrong_api_name", True))
        self.assertEqual(r["helpers"], ["mass"])
        self.assertIn("CreateMassProperty2", r["api"])
        self.assertEqual((r["lines"], r["waits"], r["readonly"], r["session"]), (4, 2, True, "task-7"))
        self.assertEqual(r["doc"], "Asm.SLDASM")
        self.assertEqual(len(r["hash"]), 12)
        text = json.dumps(r)
        self.assertNotIn("someone", text)
        self.assertNotIn("d = active_doc()", text)  # the script itself is not kept
        self.assertIn("Widget.SLDPRT", r["error"])

    def test_success_keeps_no_error_text(self):
        cl.record("sw_run_script", {"ok": True, "sw": {}}, 1.0, "print(1)")
        (r,) = self.read()
        self.assertTrue(r["ok"])
        self.assertNotIn("error", r)
        self.assertIsNone(r["kind"])

    def test_error_text_capped(self):
        cl.record("sw_run_script", fail_env(message="x" * 5000, code="y" * 900), 0, "y")
        (r,) = self.read()
        self.assertLessEqual(len(r["error"]), 320)
        self.assertLessEqual(len(r["line"]), 210)

    def test_off_switch(self):
        with mock.patch.dict(os.environ, {"SWMCP_CALL_LOG": "0"}):
            self.assertIsNone(cl.record("sw_ping", {"ok": True}, 0.1))
        self.assertEqual(os.listdir(self.tmp.name), [])

    def test_rotation(self):
        with mock.patch.dict(os.environ, {"SWMCP_LOG_MAX_MB": "0.002"}):  # about 2 KB
            for i in range(40):
                cl.record("sw_run_script", fail_env(), 0.1, f"print({i})")
        files = sorted(os.listdir(self.tmp.name))
        self.assertTrue(any(".1.jsonl" in f for f in files), files)
        self.assertLessEqual(len(files), cl.KEEP_ROTATED + 1)
        for f in files:
            self.assertLessEqual(os.path.getsize(os.path.join(self.tmp.name, f)), 2100)

    def test_never_raises(self):
        with mock.patch.object(cl, "entry", side_effect=RuntimeError("boom")):
            self.assertIsNone(cl.record("sw_ping", {"ok": True}, 0))
        with mock.patch.dict(os.environ, {"SWMCP_LOG_DIR": os.path.join(self.tmp.name, "f.txt", "sub")}):
            open(os.path.join(self.tmp.name, "f.txt"), "w").close()  # a file where the folder should be
            self.assertIsNone(cl.record("sw_ping", {"ok": True}, 0))
        self.assertIsNone(cl.record("sw_ping", object(), "not a number"))

    def test_default_dir_outside_repo(self):
        with mock.patch.dict(os.environ, {"SWMCP_LOG_DIR": "", "SWMCP_DATA_DIR": ""}):
            d = cl.log_dir()
        self.assertFalse(os.path.abspath(d).startswith(os.path.dirname(HERE)))
        self.assertTrue(d.endswith("logs"))


class Report(unittest.TestCase):
    def rows(self):
        def row(ok, kind=None, hint=None, helpers=(), lh=("a1", "b2", "c3"), session="s1", line=None, dur=1.0,
                api=("GetBodies2",), h="h1"):
            return {"t": "2026-12-22T10:00:00", "tool": "sw_run_script", "ok": ok, "kind": kind, "hint": hint,
                    "helpers": list(helpers), "lh": list(lh), "session": session, "line": line, "dur_s": dur,
                    "api": list(api), "hash": h, "waits": 0}
        return [
            row(False, "wrong_api_name", True, lh=("a1", "b2", "c3", "d4"), h="x1"),
            row(True, lh=("a1", "b2", "c3", "e5"), h="x2"),             # near-copy retry of the failure above
            row(False, "script_error", False, line="v = thing.Frob()", h="x3", lh=("q1",)),
            row(True, helpers=("mass",), lh=("z9",), h="x4", dur=10.0),  # not a retry
            row(False, "script_error", False, line="v = thing.Frob()", session="s2", h="x5"),
            {"t": "2026-12-22T10:01:00", "tool": "sw_ping", "ok": True, "dur_s": 0.1, "session": "s2"},
        ]

    def test_metrics(self):
        m = fr.analyse(self.rows())
        self.assertEqual(m["scripts"], 5)
        self.assertEqual(m["failure_rate_pct"], 60.0)
        self.assertEqual(m["failures_by_kind"], {"script_error": 2, "wrong_api_name": 1})
        self.assertEqual(m["near_copy_retry_pct"], 33.3)
        self.assertEqual(m["untyped_failures"], 2)
        self.assertEqual(m["untyped_top_lines"][0], ("v = thing.Frob()", 2))
        self.assertEqual(m["helper_share_pct"], 20.0)
        self.assertEqual(m["raw_api_top"][0], ("GetBodies2", 4))
        self.assertEqual((m["sessions"], m["calls_per_session_median"]), (2, 3.0))
        self.assertIn("near-copy retried 33.3 %", fr.render(m))

    def test_load_since_and_cli_json(self):
        with tempfile.TemporaryDirectory() as d:
            with open(os.path.join(d, "calls_20261222.jsonl"), "w", encoding="utf-8") as fh:
                for r in self.rows():
                    fh.write(json.dumps(r) + "\n")
                fh.write("not json\n")
            with open(os.path.join(d, "calls_20261201.jsonl"), "w", encoding="utf-8") as fh:
                fh.write(json.dumps({"t": "2026-12-01T00:00:00", "tool": "sw_ping", "ok": True}) + "\n")
            self.assertEqual(len(fr.load(d)), 7)
            with mock.patch("sys.stdout"):
                m = fr.main(["--dir", d, "--since", "2026-12-20", "--json"])
            self.assertEqual(m["calls"], 6)

    def test_legacy_replay(self):
        rec = {"file": "t1.jsonl", "tool": "sw_run_script", "t_use": "2026-12-03T10:00:00Z", "dur_s": "1.5",
               "code": json.dumps({"code": "d = active_doc()\nf = d.FeatureByName('Boss1')"}),
               "res": "--- ERREUR ---\\nTraceback (most recent call last):\\n  File \\\"<sw_script>\\\", line 2\\n"
                      "AttributeError: '<win32com.gen_py.SldWorks 2025 Type Library.IModelDoc2 instance at 0x1>' "
                      "object has no attribute 'FeatureByName'", "res_tail": "", "is_error": "False"}
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "legacy.jsonl")
            with open(p, "w", encoding="utf-8") as fh:
                fh.write(json.dumps(rec) + "\n")
            rows = fr.load_legacy(p)
        self.assertEqual(rows[0]["kind"], "wrong_api_name")
        self.assertFalse(rows[0]["ok"])


if __name__ == "__main__":
    unittest.main()
