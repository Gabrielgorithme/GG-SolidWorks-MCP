"""sketch_intent.py, the decisions only (no SolidWorks): odd values, sketch verdict, patch verdict, layers. Needs pywin32."""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    import sketch_intent as si  # noqa: E402
    HAVE = True
except ImportError:
    HAVE = False

Z = (0.0, 0.0, 1.0)


def sk(**k):
    return {**{"status": 3, "segments": 8, "splines": 0, "dims": 6, "odd": [], "explained": [], "default_names": 0,
               "default_sketch_name": False, "bare_points": 0, "fixed": 0}, **k}


def feat(name, kind="boss", add=0.0, rem=0.0, axis=Z, span=(0, 4.2), outline=False, on=None, repeats=None, parents=(), type_="Extrusion", **k):
    return {"name": name, "kind": kind, "type": type_, "add": add, "rem": rem, "axis": axis, "span": span, "outline": outline,
            "on": on or {}, "repeats": repeats or {}, "parents": list(parents), **k}


@unittest.skipUnless(HAVE, "pywin32 missing")
class Quality(unittest.TestCase):
    def test_odd(self):
        for v in (3, 4.2, 12.55, 0.05, 33.0000001):
            self.assertFalse(si.is_odd(v), v)
        for v in (4.7439, 12.0886, 1.49, 0.58):
            self.assertTrue(si.is_odd(v), v)
        self.assertFalse(si.is_odd(38.5, True))
        self.assertTrue(si.is_odd(38.55, True))

    def test_defined_is_not_editable(self):
        ok, why, _a, _w = si.judge_sketch(sk(odd=["D7=4.7439"]))
        self.assertFalse(ok)
        self.assertIn("odd", why[0])
        self.assertFalse(si.judge_sketch(sk(bare_points=6))[0])
        self.assertFalse(si.judge_sketch(sk(status=2))[0])
        self.assertFalse(si.judge_sketch(sk(splines=1))[0])
        self.assertFalse(si.judge_sketch(sk(fixed=8))[0])

    def test_his_own_sketch_is_editable_but_not_agent_standard(self):
        ok, _why, agent, awhy = si.judge_sketch(sk(default_names=4, default_sketch_name=True))
        self.assertTrue(ok)
        self.assertFalse(agent)
        self.assertEqual(len(awhy), 2)

    def test_reasons_are_not_a_way_out(self):
        self.assertTrue(si.judge_sketch(sk(explained=["a"] * 6))[2])
        self.assertFalse(si.judge_sketch(sk(dims=16, explained=["a"] * 12))[2])


@unittest.skipUnless(HAVE, "pywin32 missing")
class Patches(unittest.TestCase):
    base = feat("Boss1", add=8000.0)

    def test_side_by_side_boss(self):
        r = si.judge_patch(feat("Wide", add=90, span=(0, 4.2)), [self.base], 7000)
        self.assertEqual((r["corrects"], r["sure"]), ("Boss1", "yes"))
        self.assertIsNone(si.judge_patch(feat("Post", add=90, span=(4.2, 8.4)), [self.base], 7000))

    def test_refill_and_trim(self):
        cut = feat("Groove", "cut", rem=300, type_="RevCut")
        self.assertEqual(si.judge_patch(feat("Rib", add=50, span=(1, 3), on={"Groove": 34}), [self.base, cut], 7000)["corrects"], "Groove")
        small = feat("Pad", add=70, span=(0, 0.6))
        self.assertEqual(si.judge_patch(feat("Trim", "cut", rem=5, on={"Pad": 5}), [self.base, small], 7000)["corrects"], "Pad")

    def test_real_operations_pass(self):
        self.assertIsNone(si.judge_patch(feat("Bore", "cut", rem=600, on={"Boss1": 600}), [self.base], 7000))
        layer = feat("Layer2", add=2700, span=(-4.2, 0), repeats={"Boss1": (2, 6)})
        self.assertIsNone(si.judge_patch(layer, [self.base], 9000))

    def test_fillet_follows_its_patch(self):
        patch = feat("Pad", add=70, patch=True, sure="look")
        f = feat("F1", "fillet", rem=1, parents=["Pad"])
        self.assertEqual(si.judge_patch(f, [self.base, patch], 7000)["sure"], "look")
        self.assertIsNone(si.judge_patch(feat("F2", "fillet", rem=1, parents=["Boss1"]), [self.base, patch], 7000))

    def test_layers(self):
        self.assertTrue(si._same_layer((0, 4.2), (-0.1, 4.2)))
        self.assertFalse(si._same_layer((0, 4.2), (0, 0.6)))
        self.assertFalse(si._same_layer((0, 4.2), None))


class Feat:
    def __init__(self, name, type_="Boss", subs=(), kids=()):
        self.Name, self.type, self.subs, self.kids = name, type_, list(subs), list(kids)
        for a, b in zip(self.subs, [*self.subs[1:], None]):
            a.next = b

    def GetTypeName2(self):
        return self.type

    def GetFirstSubFeature(self):
        return self.subs[0] if self.subs else None

    def GetNextSubFeature(self):
        return self.next

    def GetChildren(self):
        return tuple(self.kids)

    def Select2(self, _append, _mark):
        self.doc.selected = self
        return True


class Part:
    """Features that hang on each other; DeleteSelection2 as the API: 1 children too, 2 what it absorbed."""
    def __init__(self, *feats):
        self.feats, self.options = {f.Name: f for f in feats}, []
        for f in feats:
            f.doc = self
        self.Extension = self

    def DeleteSelection2(self, option):
        self.options.append(option)
        gone = [self.selected, *(self.selected.subs if option & 2 else ()), *(self.selected.kids if option & 1 else ())]
        for f in gone:
            self.feats.pop(f.Name, None)
        return True

    def ClearSelection2(self, _all):
        pass

    def ForceRebuild3(self, _top):
        return True


@unittest.skipUnless(HAVE, "pywin32 missing")
class FoldDelete(unittest.TestCase):
    def setUp(self):
        import contextlib
        import types
        from unittest import mock
        H = types.SimpleNamespace(_doc=lambda d: d, feature=lambda d, n: d.feats.get(n), whats_wrong=lambda d: [],
                                  quiet=lambda **k: contextlib.nullcontext())
        for p in (mock.patch.object(si, "_H", lambda: H), mock.patch.object(si, "_cast", lambda o, _n: o)):
            p.start()
            self.addCleanup(p.stop)

    def test_takes_its_sketch_and_nothing_else(self):
        s = Feat("Sketch2", "ProfileFeature")
        p = Part(Feat("Patch", subs=[s], kids=[s]), s, Feat("Boss1"))
        si.fold_delete(p, "Patch")
        self.assertEqual((list(p.feats), p.options), (["Boss1"], [2]))

    def test_a_sketch_drawn_on_it_stops_it(self):
        s = Feat("Sketch5", "ProfileFeature")
        cut = Feat("Cut2", subs=[s])
        p = Part(Feat("Patch", kids=[s]), s, cut)
        with self.assertRaisesRegex(RuntimeError, "Sketch5"):
            si.fold_delete(p, "Patch")
        self.assertEqual(p.options, [])
        si.fold_delete(p, "Patch", with_children=["Cut2"])          # its sketch goes with it
        self.assertEqual(p.feats, {})


@unittest.skipUnless(HAVE, "pywin32 missing")
class ScratchCopy(unittest.TestCase):
    def setUp(self):
        import tempfile
        import types
        from unittest import mock
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.addCleanup(si._left.clear)
        app = types.SimpleNamespace(CloseDoc=lambda t: None, DocumentVisible=lambda on, kind: None)
        H = types.SimpleNamespace(swApp=app, open_doc=lambda p: types.SimpleNamespace(GetPathName=lambda: p, GetTitle=lambda: "copy"))
        for p in (mock.patch.object(si, "_H", lambda: H), mock.patch.object(si, "_cast", lambda o, _n: o),
                  mock.patch.object(si.time, "sleep", lambda s: None), mock.patch.dict(os.environ, SWMCP_SCRATCH_DIR=self.tmp.name)):
            p.start()
            self.addCleanup(p.stop)
        self.mock = mock

    def test_a_locked_copy_does_not_hide_the_result(self):
        p, q = (os.path.join(self.tmp.name, n) for n in ("a.SLDPRT", "b.SLDPRT"))
        for x in (p, q):
            open(x, "w").close()
        c = self.mock.Mock()
        with self.mock.patch.object(si.os, "remove", side_effect=PermissionError("in use")):
            si._copy_close(c, p)
        self.assertTrue(os.path.exists(p))
        si._copy_close(c, q)                                       # the next one also takes the leftover
        self.assertEqual(os.listdir(self.tmp.name), [])

    def test_works_on_a_read_only_server(self):
        import sw_guard

        def save_as(path, *_a):
            sw_guard.check_model_write(path, "SaveAs3")
            open(path, "w").close()
            return True
        d = self.mock.Mock()
        d.GetTitle.return_value, d.Extension.SaveAs3 = "arm.SLDPRT", save_as
        with self.mock.patch.dict(os.environ, SWMCP_READONLY="1"):
            c, path = si._copy_open(d, "vol")
            sw_guard.refuse_if_readonly("set_dim", c)              # a dimension of the copy may be tried
            si._copy_close(c, path)
            with self.assertRaises(PermissionError):
                sw_guard.refuse_if_readonly("set_dim", c)


if __name__ == "__main__":
    unittest.main()
