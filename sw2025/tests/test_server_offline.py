"""The server's job flow and result envelope with COM mocked: no SolidWorks is contacted.
Needs the server's venv (mcp, pywin32); skipped elsewhere."""
import asyncio
import json
import os
import sys
import tempfile
import types
import unittest

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)
try:
    import server  # noqa: E402
    HAVE = True
except Exception:  # noqa: BLE001 - pywin32 / mcp missing
    HAVE = False


class FakeSW:
    def RevisionNumber(self):
        return "33.5.0"


def fake_helpers():
    h = types.ModuleType("fake_helpers")
    h.__all__ = ["comp"]

    def comp(name):
        raise LookupError(f"component '{name}' not found; closest: Tensioner-1 (of 3)")
    h.comp = comp
    h.dialogs = lambda: []
    return h


@unittest.skipUnless(HAVE, "server dependencies (mcp, pywin32) not installed")
class Offline(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        os.environ["SWMCP_DATA_DIR"] = self.tmp.name
        self.saved = (server._get_sw, server._helpers, server._active_doc, server._fast_on)
        server._get_sw = lambda: FakeSW()
        server._helpers = lambda sw: fake_helpers()
        server._active_doc = lambda: None
        server._fast_on = lambda sw: (lambda: None)
        server._state["mod"] = types.ModuleType("nomod")
        self.mcp = server._build_server()

    def tearDown(self):
        server._get_sw, server._helpers, server._active_doc, server._fast_on = self.saved
        server._state["mod"] = None
        os.environ.pop("SWMCP_DATA_DIR", None)
        self.tmp.cleanup()

    def call(self, name, **args):
        async def go():
            return await self.mcp.call_tool(name, args)
        r = asyncio.run(go())
        text = r.content[0].text
        return json.loads(text) if text.startswith("{") else text, r.is_error

    def test_ok_with_data(self):
        env, is_err = self.call("sw_run_script", code="print('hi')\nresult = {'gap_mm': 1.23456789}")
        self.assertFalse(is_err)
        self.assertTrue(env["ok"])
        self.assertEqual(env["stdout"], "hi\n")
        self.assertEqual(env["data"], {"gap_mm": 1.234568})
        self.assertEqual(env["state"], "done")

    def test_error_sets_is_error_and_hint(self):
        env, is_err = self.call("sw_run_script", code="x = 1\ncomp('Tensionr-1')\n")
        self.assertTrue(is_err)
        self.assertFalse(env["ok"])
        self.assertEqual(env["error"]["kind"], "not_found")
        self.assertEqual(env["error"]["line"], 2)
        self.assertIn("Tensioner-1", env["error"]["hint"])

    def test_call_log_line(self):
        self.call("sw_run_script", code="x = 1\ncomp('Tensionr-1')\n")
        self.call("sw_ping")
        logs = os.path.join(self.tmp.name, "logs")
        rows = []
        for f in os.listdir(logs):
            with open(os.path.join(logs, f), encoding="utf-8") as fh:
                rows += [json.loads(x) for x in fh]
        script = [r for r in rows if r["tool"] == "sw_run_script"][0]
        self.assertEqual((script["ok"], script["kind"], script["helpers"], script["lines"]),
                         (False, "not_found", ["comp"], 2))
        self.assertIn("sw_ping", [r["tool"] for r in rows])

    def test_raw_text(self):
        text, is_err = self.call("sw_run_script", code="print(1/0)", raw=True)
        self.assertTrue(is_err)
        self.assertIn("--- ERREUR ---", text)
        self.assertIn("ZeroDivisionError", text)

    def test_script_by_path(self):
        p = os.path.join(self.tmp.name, "job.py")
        with open(p, "w", encoding="utf-8") as fh:
            fh.write("a = 2\nraise ValueError('bad value')\n")
        env, is_err = self.call("sw_run_script", path=p)
        self.assertTrue(is_err)
        self.assertEqual(env["error"]["line"], 2)
        self.assertIn("job.py", env["error"]["traceback"])

    def test_output_cap_and_spill(self):
        os.environ["SWMCP_MAX_OUTPUT"] = "5000"
        try:
            env, _ = self.call("sw_run_script", code="print('x' * 20000)\nprint('END')")
        finally:
            del os.environ["SWMCP_MAX_OUTPUT"]
        self.assertTrue(env["truncated"])
        self.assertLess(len(env["stdout"]), 5200)
        self.assertTrue(env["stdout"].rstrip().endswith("END"))
        with open(env["output_file"], encoding="utf-8") as fh:
            self.assertEqual(len(fh.read()), 20005)

    def test_background_then_job_result(self):
        async def go():
            r1 = await self.mcp.call_tool("sw_run_script", {"code": "import time\ntime.sleep(1.0)\nprint('done')",
                                                            "wait_s": 0.2})
            e1 = json.loads(r1.content[0].text)
            r2 = await self.mcp.call_tool("sw_job_result", {"job_id": e1["job_id"], "wait_s": 5})
            e2 = json.loads(r2.content[0].text)
            r3 = await self.mcp.call_tool("sw_job_result", {"job_id": e1["job_id"], "wait_s": 1})
            return e1, e2, json.loads(r3.content[0].text)
        e1, e2, e3 = asyncio.run(go())
        self.assertEqual(e1["state"], "running")
        self.assertTrue(e1["ok"])
        self.assertEqual((e2["state"], e2["stdout"]), ("done", "done\n"))
        self.assertEqual(e3["state"], "unknown_job")
        with open(os.path.join(self.tmp.name, "jobs.json"), encoding="utf-8") as fh:
            self.assertEqual(json.load(fh)["jobs"], [])

    def test_bad_arguments(self):
        env, is_err = self.call("sw_run_script", code="", path="")
        self.assertTrue(is_err)
        self.assertEqual(env["error"]["kind"], "bad_arguments")

    def test_late_bound_script_turns_autocast_off(self):
        env, _ = self.call("sw_run_script", code="class F:\n    GetTypeName2 = 'x'\nf = F()\nprint(f.GetTypeName2 == 'x')")
        self.assertIn("auto-cast off", " ".join(env["notes"]))

    def test_ping(self):
        env, is_err = self.call("sw_ping")
        self.assertFalse(is_err)
        self.assertEqual(env["next"], "ok")
        self.assertEqual(env["revision"], "33.5.0")
        self.assertIn("readonly", env)

    def test_ping_sw_gone(self):
        def gone():
            raise RuntimeError("SolidWorks introuvable dans la table des objets COM actifs")
        server._get_sw = gone
        env, is_err = self.call("sw_ping")
        self.assertTrue(is_err)
        self.assertEqual(env["next"], "sw_not_running")


if __name__ == "__main__":
    unittest.main()
