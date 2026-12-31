"""Which running SolidWorks the server connects to when 2025 and 2027 are on the same PC. No SolidWorks needed."""
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import server  # noqa: E402


class FakeApp:
    def __init__(self, rev, pid):
        self.rev, self.pid = rev, pid

    def RevisionNumber(self):
        return self.rev

    def GetProcessID(self):
        return self.pid


SW25, SW27 = FakeApp("33.5.0", 10), FakeApp("35.0.0", 20)


def pick(table, major=""):
    """table: ProgID -> running application; any other name raises, as Windows does."""
    def get(progid):
        if progid not in table:
            raise OSError("not running: " + progid)
        return table[progid]
    with mock.patch.object(server.win32com.client, "GetActiveObject", get), \
            mock.patch.dict(os.environ, {"SWMCP_SW_MAJOR": major}):
        return server._pick_running(server._running_sw())


class Connect(unittest.TestCase):
    def test_2025_open_while_the_plain_name_belongs_to_2027(self):
        self.assertEqual(pick({"SldWorks.Application.33": SW25}), (SW25, "33.5.0"))

    def test_only_the_plain_name(self):
        self.assertIs(pick({"SldWorks.Application": SW25})[0], SW25)

    def test_same_process_under_two_names_is_one(self):
        self.assertIs(pick({"SldWorks.Application.35": SW27, "SldWorks.Application": SW27})[0], SW27)

    def test_both_open_is_refused(self):
        with self.assertRaisesRegex(RuntimeError, "Two versions"):
            pick({"SldWorks.Application.33": SW25, "SldWorks.Application.35": SW27})

    def test_both_open_and_one_chosen(self):
        both = {"SldWorks.Application.33": SW25, "SldWorks.Application": SW27}
        self.assertIs(pick(both, "33")[0], SW25)
        self.assertIs(pick(both, "35")[0], SW27)
        self.assertIs(pick(both, "2025")[0], SW25)
        self.assertIs(pick(both, "2027")[0], SW27)

    def test_chosen_one_is_not_open(self):
        with self.assertRaisesRegex(RuntimeError, "SWMCP_SW_MAJOR=33"):
            pick({"SldWorks.Application.35": SW27}, "33")

    def test_bad_choice(self):
        with self.assertRaisesRegex(RuntimeError, "not a SolidWorks version"):
            pick({"SldWorks.Application.35": SW27}, "SW2027")

    def test_none_open(self):
        with self.assertRaisesRegex(RuntimeError, "introuvable"):
            pick({})


if __name__ == "__main__":
    unittest.main()
