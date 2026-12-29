"""save_watched (cad_tools.py) with COM mocked: a save stops when a watched component is, or ends
up, somewhere else in any configuration. Needs pywin32 (imported by cad_tools); no SolidWorks."""
import math
import os
import sys
import types
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    import cad_tools as ct  # noqa: E402
    HAVE = True
except ImportError:
    HAVE = False

LEFT, RIGHT = "Sub-1/Lever-1", "Sub-2/Lever-1"
NAMES = (LEFT, RIGHT)


def spot(deg=0.0, x=0.0):
    c, s = math.cos(math.radians(deg)), math.sin(math.radians(deg))
    return [c, s, 0, -s, c, 0, 0, 0, 1, x, 0, 0, 1, 0, 0, 0]


class Asm:
    """Two configurations, two watched levers and a part nobody watches."""

    def __init__(self):
        self.at = {c: {n: spot() for n in (*NAMES, "Base-1")} for c in ("Open", "Closed")}
        self.config, self.saves, self.on_save, self.save_error = "Open", 0, None, 0
        self.suppressed, self.stuck = set(), False

    def GetActiveConfiguration(self):
        return types.SimpleNamespace(Name=self.config)

    def GetConfigurationNames(self):
        return tuple(self.at)

    def ShowConfiguration2(self, c):
        if not self.stuck:
            self.config = c
        return not self.stuck

    def EditRebuild3(self):
        return True

    def GetPathName(self):
        return ""

    def GetSaveFlag(self):
        return False

    def Save3(self, options, errors, warnings):
        self.saves += 1
        if self.on_save:
            self.on_save()
        return not self.save_error, self.save_error, 0

    def components(self):
        return [types.SimpleNamespace(Name2=n, Transform2=types.SimpleNamespace(ArrayData=v),
                                      GetSuppression2=lambda n=n: 0 if (self.config, n) in self.suppressed else 2)
                for n, v in self.at[self.config].items()]


def make_H(asm):
    H = types.ModuleType("sw_helpers")
    H.cast = lambda o, n: o
    H.C = types.SimpleNamespace(swSaveAsOptions_Silent=1, swShowErrorsEveryRebuild=77, swInputDimValOnCreate=10)
    H.components = lambda a=None, top_only=False: asm.components()
    H._asm = lambda a=None: (asm, asm)
    H._doc = lambda d=None: asm
    H.swApp = types.SimpleNamespace(GetUserPreferenceToggle=lambda k: True,
                                    SetUserPreferenceToggle=lambda k, v: None)
    return H


@unittest.skipUnless(HAVE, "pywin32 not installed")
class SaveWatched(unittest.TestCase):
    def setUp(self):
        self.old = sys.modules.get("sw_helpers")
        self.new_asm()
        self.log, ct._log = ct._log, lambda *a, **k: None  # no log file from tests

    def tearDown(self):
        ct._log = self.log
        if self.old is None:
            sys.modules.pop("sw_helpers", None)
        else:
            sys.modules["sw_helpers"] = self.old

    def new_asm(self):
        self.d = Asm()
        sys.modules["sw_helpers"] = make_H(self.d)
        return self.d

    def test_saves_and_comes_back_to_the_same_configuration(self):
        d = self.d
        d.config = "Closed"
        r = ct.save_watched(d, NAMES, ct.watch_places(d, NAMES))
        self.assertTrue(r["ok"])
        self.assertEqual((d.saves, d.config), (1, "Closed"))
        self.assertEqual(r["watched"], {"components": list(NAMES), "configs": ["Closed", "Open"]})

    def test_moved_by_the_edit_is_not_saved(self):
        for where in ("Open", "Closed"):
            for new in (spot(85.5), spot(0.0, 2e-6), spot(0.002), spot(0.0, float("nan"))):
                with self.subTest(where=where, new=new):
                    d = self.new_asm()
                    ref = ct.watch_places(d, NAMES)
                    d.at[where][RIGHT] = new
                    with self.assertRaisesRegex(ct.PlaceMoved, "NOT SAVED.*" + where + ", " + RIGHT):
                        ct.save_watched(d, NAMES, ref)
                    self.assertEqual((d.saves, d.config), (0, "Open"))

    def test_moved_by_the_save_in_the_other_configuration(self):
        d = self.d
        d.on_save = lambda: d.at["Closed"].update({RIGHT: spot(-85.5)})
        with self.assertRaisesRegex(ct.PlaceMoved, "^SAVED, BUT.*Closed.*85.5"):
            ct.save_watched(d, NAMES)
        self.assertEqual((d.saves, d.config), (1, "Open"))

    def test_lost_during_the_save_still_says_saved(self):
        d = self.d
        d.on_save = lambda: d.suppressed.add(("Closed", RIGHT))
        with self.assertRaisesRegex(ct.PlaceMoved, "^SAVED, BUT.*missing or suppressed"):
            ct.save_watched(d, NAMES)

    def test_failed_save_raises(self):
        self.d.save_error = 1
        with self.assertRaisesRegex(RuntimeError, "save failed"):
            ct.save_watched(self.d, NAMES)

    def test_noise_and_unwatched_parts_pass(self):
        d = self.d
        ref = ct.watch_places(d, NAMES)
        d.at["Closed"][RIGHT] = spot(0.0005, 5e-7)
        d.at["Closed"]["Base-1"] = spot(30)
        self.assertTrue(ct.save_watched(d, NAMES, ref)["ok"])

    def test_missing_or_suppressed_is_an_error_and_restores(self):
        d = self.d
        d.suppressed.add(("Closed", RIGHT))
        with self.assertRaisesRegex(LookupError, "Closed.*missing or suppressed.*" + RIGHT):
            ct.save_watched(d, NAMES)
        self.assertEqual((d.saves, d.config), (0, "Open"))
        d.suppressed.clear()
        del d.at["Closed"][RIGHT]
        with self.assertRaisesRegex(LookupError, "missing or suppressed"):
            ct.watch_places(d, NAMES)
        with self.assertRaisesRegex(LookupError, "closest"):
            ct.watch_places(d, ["Levr-1"])

    def test_names_must_be_given_and_one_string_is_one_name(self):
        with self.assertRaises(ValueError):
            ct.save_watched(self.d, [])
        self.assertEqual(list(ct.watch_places(self.d, "Sub-2/Lever-1")["Open"]), [RIGHT])

    def test_a_configuration_that_does_not_activate_is_an_error(self):
        self.d.stuck = True
        with self.assertRaisesRegex(RuntimeError, "could not be activated"):
            ct.save_watched(self.d, NAMES)
        self.assertEqual(self.d.saves, 0)

    def test_places_moved(self):
        a = {"Open": {LEFT: spot()}}
        self.assertEqual(ct.places_moved(a, a), [])
        self.assertIn("180.0000 deg", ct.places_moved(a, {"Open": {LEFT: spot(180)}})[0])
        nan = spot()
        nan[0] = float("nan")
        self.assertTrue(ct.places_moved(a, {"Open": {LEFT: nan}}))
        self.assertTrue(ct.places_moved({"Open": {LEFT: nan}}, {"Open": {LEFT: nan}}))
        self.assertTrue(ct.places_moved(a, {"Open": {}}))
        self.assertEqual(len(ct.places_moved(a, {"Closed": {LEFT: spot()}})), 2)

    def test_readonly_server_refuses_before_touching_the_model(self):
        os.environ["SWMCP_READONLY"] = "1"
        try:
            with self.assertRaises(PermissionError):
                ct.save_watched(self.d, NAMES)
        finally:
            del os.environ["SWMCP_READONLY"]
        self.assertEqual(self.d.saves, 0)


if __name__ == "__main__":
    unittest.main()
