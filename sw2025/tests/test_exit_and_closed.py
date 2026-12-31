"""A script that ends itself is answered; a closed document is not a crash; a crash still is. No SolidWorks is contacted."""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import test_server_offline as base  # noqa: E402

GONE = "raise RuntimeError(\"(-2147417848, 'The object invoked has disconnected from its clients.', None, None)\")"


class SW(base.FakeSW):
    """pids: what the process id reads at each question; None = no answer."""
    def __init__(self, *pids):
        self.pids = list(pids)

    def GetProcessID(self):
        p = self.pids.pop(0) if len(self.pids) > 1 else self.pids[0]
        if p is None:
            raise RuntimeError("(-2147023174, 'The RPC server is unavailable.', None, None)")
        return p


@unittest.skipUnless(base.HAVE, "server dependencies (mcp, pywin32) not installed")
class ExitAndClosed(base.Offline):
    def on(self, *pids):
        sw = SW(*pids)
        base.server._get_sw = lambda: sw

    def test_script_that_ends_itself(self):
        code = "print('before')\nresult = {'a': 1}\n%s\nprint('after')"
        for end in ("raise SystemExit", "import sys; sys.exit()", "import sys; sys.exit(0)"):
            with self.subTest(end):
                env, is_err = self.call("sw_run_script", code=code % end, wait_s=5)
                self.assertFalse(is_err)
                self.assertEqual((env["ok"], env["state"], env["stdout"], env["data"]), (True, "done", "before\n", {"a": 1}))
                self.assertIsNone(env.get("notes"))
        for end, said in (("raise SystemExit('part not found')", "part not found"), ("import sys; sys.exit(3)", "3")):
            with self.subTest(end):                         # like a program that ends with an error: never ok
                env, is_err = self.call("sw_run_script", code=code % end, wait_s=5)
                self.assertTrue(is_err)
                self.assertEqual((env["ok"], env["state"], env["stdout"], env["data"]), (False, "done", "before\n", {"a": 1}))
                e = env["error"]
                self.assertEqual((e["kind"], e["line"], e["message"]), ("script_exit", 3, "the script ended itself with: " + said))
        self.assertTrue(self.call("sw_run_script", code="print('next')", wait_s=5)[0]["ok"])

    def test_drawing_is_switched_back_on(self):
        done = []
        base.server._fast_on = lambda sw: (lambda: done.append(1))
        self.call("sw_run_script", code="raise SystemExit", wait_s=5)
        self.assertEqual(done, [1])

    def test_nothing_leaves_the_worker(self):
        for what in ("KeyboardInterrupt('x')", "GeneratorExit()"):
            env, is_err = self.call("sw_run_script", code="raise " + what, wait_s=5)
            self.assertTrue(is_err)
            self.assertEqual(env["error"]["type"], what.split("(")[0])

    def test_closed_document(self):
        self.on(41)
        env, is_err = self.call("sw_run_script", code="x = 1\n" + GONE, wait_s=5)
        self.assertTrue(is_err)
        self.assertEqual((env["error"]["kind"], env["error"]["line"]), ("object_closed", 2))
        self.assertIn("active_doc()", env["error"]["hint"])
        self.assertNotIn("crash", env["error"]["hint"])

    def test_real_crash_as_before(self):
        for pids in ((41, None), (41, 42), (None,)):        # no answer, another SolidWorks, never answered
            with self.subTest(pids):
                self.on(*pids)
                env, _ = self.call("sw_run_script", code=GONE, wait_s=5)
                self.assertEqual(env["error"]["kind"], "sw_gone")
                self.assertIn("Do not retry", env["error"]["hint"])

    def test_other_crash_words_are_never_a_closed_document(self):
        self.on(41)
        env, _ = self.call("sw_run_script", code="raise RuntimeError(\"(-2147023170, 'The remote procedure call failed.', None, None)\")", wait_s=5)
        self.assertEqual(env["error"]["kind"], "sw_gone")

    def test_bodies_are_not_combined_in_a_script(self):
        code = "print('never')\nfor b in ():\n    r = b.Copy().%s(15901, b, 0)"
        for name in ("Operations2", "Operations"):
            env, is_err = self.call("sw_run_script", code=code % name, wait_s=5)
            self.assertTrue(is_err)
            self.assertEqual((env["error"]["kind"], env["error"]["line"], env["stdout"]), ("crash_risk", 3, ""))
            self.assertIn("clearance(", env["error"]["hint"])
        env, _ = self.call("sw_run_script", code="def f(x):\n    return x.GetDependencies(True, True, True, True, True)", wait_s=5)
        self.assertEqual((env["error"]["kind"], env["error"]["line"]), ("crash_risk", 2))
        self.assertIn("GetDocumentDependencies2", env["error"]["hint"])
        env, is_err = self.call("sw_run_script", code="# never b.Operations2(..)\nprint('Operations2(')", wait_s=5)
        self.assertFalse(is_err)


del base.Offline                                            # its own tests run in its own file
if __name__ == "__main__":
    unittest.main()
