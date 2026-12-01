import copy
import os
import sys
import unittest
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import acc_common as C  # noqa: E402

PRESETS = ("none", "subtle", "standard", "presenter")
TIMING_SLIDES = (1, 3, 5, 6, 8)
PUSH_SLIDES = (2, 4, 7)


def slides_of(tid, preset, extra=None):
    d = {"animation": preset}
    d.update(extra or {})
    return C.prs_of(C.gen(tid, design=d)).slides


class StructureTests(C.AccTestCase):
    def test_structure(self):
        for tid in C.theme_ids():
            for preset in PRESETS:
                with self.subTest(template=tid, preset=preset):
                    slides = slides_of(tid, preset)
                    for si, slide in enumerate(slides):
                        self.check_slide(si, slide, preset)

    def check_slide(self, si, slide, preset):
        tr = slide._element.find(C.pq("transition"))
        tm = slide._element.find(C.pq("timing"))
        if preset == "none":
            self.assertIsNone(tr, si)
            self.assertIsNone(tm, si)
            return
        self.assertIsNotNone(tr, si)
        self.assertEqual(tr.get("spd"), "med", si)
        kids = [C.lname(c) for c in tr]
        import animation
        self.assertEqual(animation.is_divider(slide), si in PUSH_SLIDES, si)
        if preset == "presenter" and animation.is_divider(slide):
            self.assertEqual(kids, ["push"], si)
            self.assertEqual(tr[0].get("dir"), "u", si)
        else:
            self.assertEqual(kids, ["fade"], si)
        if preset == "subtle" or si not in TIMING_SLIDES:
            self.assertIsNone(tm, si)
            return
        groups = C.expected_groups(si, slide)
        self.assertGreater(len(groups), 0)
        ctns = list(tm.iter(C.pq("cTn")))
        ids = [c.get("id") for c in ctns]
        self.assertEqual(len(ids), len(set(ids)), "cTn id 重複")
        for tn in tm.iter(C.pq("tn")):
            self.assertIn(tn.get("val"), ids)
        effs = [c for c in ctns if c.get("presetID") is not None]
        for e in effs:
            self.assertEqual(e.get("presetID"), "10")
            self.assertEqual(e.get("presetClass"), "entr")
            fx = [x for x in e.iter(C.pq("animEffect"))]
            self.assertEqual(len(fx), 1)
            self.assertEqual(fx[0].get("filter"), "fade")
            self.assertEqual(fx[0].find(C.pq("cBhvr")).find(C.pq("cTn")).get("dur"), "500")
        spids = [C.ctn_spid(e) for e in effs]
        flat = [s for g in groups for s in g]
        self.assertEqual(sorted(spids), sorted(flat))
        self.assertEqual(len(spids), len(set(spids)), "各図形 1 回")
        # bldP と 1 対 1
        bld = [(b.get("spid"), b.get("grpId")) for b in tm.iter(C.pq("bldP"))]
        self.assertEqual(sorted(bld), sorted((str(C.ctn_spid(e)), e.get("grpId")) for e in effs))
        # グループ順・先頭 nodeType・遅延
        first = "afterEffect" if preset == "standard" else "clickEffect"
        seq, cur = [], None
        for e in effs:
            nt = e.get("nodeType")
            if nt == first:
                cur = []
                seq.append(cur)
            else:
                self.assertEqual(nt, "withEffect")
                self.assertIsNotNone(cur, "先頭効果が %s でない" % first)
            cur.append((C.ctn_spid(e), e))
        self.assertEqual([sorted(s for s, _ in g) for g in seq], groups)
        if preset == "standard":
            main = [c for c in ctns if c.get("nodeType") == "mainSeq"]
            self.assertEqual(len(main), 1)
            ob = [c for c in tm.iter(C.pq("cond")) if c.get("evt") == "onBegin"
                  and c.find(C.pq("tn")) is not None and c.find(C.pq("tn")).get("val") == main[0].get("id")]
            self.assertTrue(ob, "mainSeq を指す onBegin が無い")
        # §9 C: 遅延は包み par(グループ k = 500×k / presenter は 0)。全効果の遅延は 0
        wraps = []
        for e in effs:
            w = C.wrapper_ctn(e)
            if not wraps or wraps[-1] is not w:
                wraps.append(w)
            self.assertEqual(C.cond_delay(e), "0")
        want = ["%d" % (500 * k) for k in range(len(groups))] if preset == "standard" else ["0"] * len(groups)
        self.assertEqual([C.cond_delay(w) for w in wraps], want, (si, preset))
        self.assertEqual(sum(1 for e in effs if e.get("nodeType") == "clickEffect"),
                         len(groups) if preset == "presenter" else 0)

    def test_groups_and_return_values(self):
        import animation
        for tid in C.theme_ids():
            for preset, want in (("none", 0), ("subtle", 0), ("standard", 34), ("presenter", 34)):
                with self.subTest(template=tid, preset=preset):
                    prs = C.prs_file(tid)
                    exp = [C.expected_groups(si, s) for si, s in enumerate(prs.slides)]
                    self.assertEqual([len(e) for i, e in enumerate(exp) if e], [3, 2, 4, 3, 3])
                    for si, s in enumerate(prs.slides):
                        self.assertEqual([sorted(g) for g in animation.animation_groups(s)], exp[si], si)
                    self.assertEqual(animation.apply_animation(prs, preset), want)
                    if want:
                        self.assertEqual(want, sum(len(g) for e in exp for g in e))
                    self.assertEqual([len(g) for g in exp[1]], [3, 3, 3])  # §9 D: 目次 3 グループ × 3 図形

    def test_xsd_order_idempotent(self):
        import animation
        cases = [(tid, p, {}) for tid in C.theme_ids() for p in PRESETS]
        cases += [(tid, "presenter", {"variant": "alt1", "density": "compact"}) for tid in C.theme_ids()]
        for tid, preset, extra in cases:
            with self.subTest(template=tid, preset=preset, extra=bool(extra)):
                for si, slide in enumerate(slides_of(tid, preset, extra)):
                    err = C.xsd_errors(slide)
                    self.assertIsNone(err, (si, err))
                    order = C.child_order(slide)
                    self.assertEqual(order, sorted(order, key=["cSld", "clrMapOvr", "transition", "timing", "extLst"].index), si)
        for tid in C.theme_ids():
            for preset in ("subtle", "standard", "presenter"):
                with self.subTest(idem=tid, preset=preset):
                    once, twice = C.prs_file(tid), C.prs_file(tid)
                    animation.apply_animation(once, preset)
                    animation.apply_animation(twice, preset)
                    animation.apply_animation(twice, preset)
                    for a, b in zip(once.slides, twice.slides):
                        self.assertEqual(etree.tostring(a._element), etree.tostring(b._element))
            with self.subTest(revert=tid):
                orig, prs = C.prs_file(tid), C.prs_file(tid)
                animation.apply_animation(prs, "presenter")
                animation.apply_animation(prs, "none")
                for a, b in zip(orig.slides, prs.slides):
                    self.assertEqual(etree.tostring(a._element), etree.tostring(b._element))
            with self.subTest(notes=tid):
                orig, prs = C.prs_file(tid), C.prs_file(tid)
                animation.apply_animation(prs, "presenter")
                for a, b in zip(orig.slides, prs.slides):
                    self.assertEqual(etree.tostring(a.notes_slide._element), etree.tostring(b.notes_slide._element))


class GroupedAndReplacementTests(C.AccTestCase):
    def test_grouped_animation(self):
        import tempfile
        from pptx import Presentation
        with tempfile.TemporaryDirectory() as td:
            prs = Presentation(C.tpath("02_corporate_navy"))
            slide = prs.slides[5]
            kids = [s for s in slide.shapes if s.name.startswith("sg:") and ".cards.0." in s.name]
            self.assertEqual(len(kids), 2)
            kid_ids = {k.shape_id for k in kids}
            grp = slide.shapes.add_group_shape(shapes=kids)
            path = os.path.join(td, "02_corporate_navy.pptx")
            prs.save(path)
            with self.assertRaises(ValueError):
                C.gen(path, design={"variant": "alt1"})
            content = C.sample()
            content["sections"][1]["slides"][0]["cards"][0] = ["グループ内", "差し込み確認"]
            for preset in ("standard", "presenter"):
                with self.subTest(preset=preset):
                    out = C.prs_of(C.gen(path, content, design={"animation": preset}))
                    s = out.slides[5]
                    texts = [x.text_frame.text for x in C.iter_shapes(s.shapes) if x.has_text_frame]
                    self.assertIn("グループ内", texts)
                    self.assertIn("差し込み確認", texts)
                    effs = C.effect_cTns(s)
                    spids = {C.ctn_spid(e) for e in effs}
                    self.assertFalse(spids & kid_ids)
                    self.assertNotIn(grp.shape_id, spids)
                    bld = {int(b.get("spid")) for b in s._element.iter(C.pq("bldP"))}
                    self.assertFalse(bld & (kid_ids | {grp.shape_id}))
                    self.assertEqual(len(effs), 6)
                    self.assertEqual(len(bld), 6)
                    self.assertIsNone(C.xsd_errors(s))

    def test_timing_replacement(self):
        import animation
        from pptx import Presentation
        from lxml import etree as ET
        prs = Presentation(C.tpath("02_corporate_navy"))
        for sl in prs.slides:
            el = sl._element
            for x in el.findall(C.pq("clrMapOvr")):
                el.remove(x)
            ext = ET.SubElement(el, C.pq("extLst"))
            e = ET.SubElement(ext, C.pq("ext"))
            e.set("uri", "{00000000-0000-0000-0000-000000000000}")
            ET.SubElement(e, "{urn:acceptance:test}marker")
        for idx in (0, 5):  # §9 B: 切替に mc:AlternateContent(p14)を置く
            el = prs.slides[idx]._element
            el.insert(list(el).index(el.find(C.pq("extLst"))), ET.fromstring(C.ALT_CONTENT_XML))
        slide = prs.slides[5]
        self.assertIsNone(slide._element.find(C.pq("clrMapOvr")))
        for preset in ("standard", "presenter", "subtle"):
            with self.subTest(preset=preset):
                animation.apply_animation(prs, preset)
                for idx in (0, 5):
                    s = prs.slides[idx]
                    order = C.child_order(s)
                    self.assertEqual(order.count("AlternateContent"), 0, idx)
                    self.assertEqual(order.count("transition"), 1, idx)
                    self.assertEqual(order[0], "cSld")
                    self.assertEqual(order[-1], "extLst")
                    self.assertLess(order.index("cSld"), order.index("transition"))
                    self.assertLess(order.index("transition"), order.index("extLst"))
                    self.assertFalse(C.has_p14(s._element), idx)
                    self.assertIsNone(C.xsd_errors(s), idx)
                order = C.child_order(slide)
                if preset == "subtle":
                    self.assertNotIn("timing", order)
                    self.assertEqual(sum(1 for _ in slide._element.iter(C.pq("cTn"))), 0)
                else:
                    self.assertLess(order.index("transition"), order.index("timing"))
                    self.assertLess(order.index("timing"), order.index("extLst"))
                    tm = slide._element.find(C.pq("timing"))
                    ids = [c.get("id") for c in tm.iter(C.pq("cTn"))]
                    self.assertEqual(len(ids), len(set(ids)))
                    for tn in tm.iter(C.pq("tn")):
                        self.assertIn(tn.get("val"), ids)
                    effs = C.effect_cTns(slide)
                    self.assertEqual(sorted((str(C.ctn_spid(e)), e.get("grpId")) for e in effs),
                                     sorted((b.get("spid"), b.get("grpId")) for b in tm.iter(C.pq("bldP"))))
        animation.apply_animation(prs, "none")
        for idx in (0, 5):
            order = C.child_order(prs.slides[idx])
            for name in ("AlternateContent", "transition", "timing"):
                self.assertEqual(order.count(name), 0, (idx, name))


class UnspecifiedAndEditedTests(C.AccTestCase):
    def _make_T(self, td):
        import animation
        from lxml import etree as ET
        prs = C.prs_file("02_corporate_navy")
        animation.apply_animation(prs, "presenter")
        el = prs.slides[0]._element
        el.replace(el.find(C.pq("transition")), ET.fromstring(C.ALT_CONTENT_XML))
        path = os.path.join(td, "t_preserve.pptx")
        prs.save(path)
        return path

    @staticmethod
    def _motion(prs):
        return [[C.c14n(e) for e in C.motion_elems(s)] for s in prs.slides]

    def test_unspecified_animation_preserved(self):
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            path = self._make_T(td)
            ref = self._motion(C.prs_file(path))
            self.assertTrue(any(ref[0]) and any(ref[1]))
            for label, kw in (("absent", {}), ("empty", {"design": {}}),
                              ("density", {"design": {"density": "compact"}})):
                with self.subTest(design=label):
                    self.assertEqual(self._motion(C.prs_of(C.gen(path, **kw))), ref)
            out = C.prs_of(C.gen(path, design={"animation": "none"}))
            self.assertEqual([len(m) for m in self._motion(out)], [0] * 10)
            out = C.prs_of(C.gen(path, design={"animation": "subtle"}))
            for si, s in enumerate(out.slides):
                m = C.motion_elems(s)
                self.assertEqual([C.lname(e) for e in m], ["transition"], si)
                self.assertEqual([C.lname(c) for c in m[0]], ["fade"], si)
            # CLI
            tdir = os.path.join(td, "tpl")
            os.makedirs(tdir)
            import shutil
            shutil.copy(path, os.path.join(tdir, "t_preserve.pptx"))
            inp, o1, o2 = (os.path.join(td, n) for n in ("in.json", "o1.pptx", "o2.pptx"))
            C.write_json(inp, C.sample())
            env = {"SLIDEGEN_TEMPLATES_DIR": tdir}
            p = C.run_cli("-i", inp, "-t", "t_preserve", "-o", o1, env=env)
            self.assertEqual(p.returncode, 0, p.stderr)
            self.assertEqual(self._motion(C.prs_file(o1)), ref)
            p = C.run_cli("-i", inp, "-t", "t_preserve", "--animation", "none", "-o", o2, env=env)
            self.assertEqual(p.returncode, 0, p.stderr)
            self.assertEqual([len(m) for m in self._motion(C.prs_file(o2))], [0] * 10)

    def test_agenda_sub_removed(self):
        import animation
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            prs = C.prs_file("02_corporate_navy")
            tgt = [s for s in prs.slides[1].shapes if s.name == "deco:agsub1"]
            self.assertEqual(len(tgt), 1)
            tgt[0]._element.getparent().remove(tgt[0]._element)
            path = os.path.join(td, "02_corporate_navy.pptx")
            prs.save(path)
            self.assertEqual(animation.apply_animation(C.prs_file(path), "standard"), 33)
            out = C.prs_of(C.gen(path, design={"animation": "standard"}))
            slide = out.slides[1]
            groups = C.expected_groups(1, slide)
            self.assertEqual([len(g) for g in groups], [3, 2, 3])
            effs = C.effect_cTns(slide)
            self.assertEqual(sorted(C.ctn_spid(e) for e in effs), sorted(x for g in groups for x in g))
            self.assertEqual(sum(len(C.effect_cTns(s)) for s in out.slides), 33)
            for si, s in enumerate(out.slides):
                self.assertIsNone(C.xsd_errors(s), si)

    def _unplaceable_fixture(self, path):
        import copy
        from lxml import etree as ET
        prs = C.prs_file("02_corporate_navy")
        el = prs.slides[1]._element
        cmo = el.find(C.pq("clrMapOvr"))
        self.assertIsNotNone(cmo)
        el.remove(cmo)
        ac = ET.fromstring('<mc:AlternateContent xmlns:mc="%s" xmlns:p14="%s"><mc:Choice Requires="p14"/>'
                           '<mc:Fallback/></mc:AlternateContent>' % (C.MC_NS, C.P14_NS))
        for branch in ac:
            branch.append(copy.deepcopy(cmo))
            branch.append(ET.fromstring('<p:transition xmlns:p="%s" spd="med"><p:fade/></p:transition>' % C.P_NS))
            ext = ET.SubElement(branch, C.pq("extLst"))
            e = ET.SubElement(ext, C.pq("ext"))
            e.set("uri", "{00000000-0000-0000-0000-000000000000}")
            ET.SubElement(e, "{urn:acceptance:test}marker")
        el.append(ac)
        prs.save(path)

    def test_unplaceable_slide_skipped(self):
        import animation
        import shutil
        import subprocess
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            path = os.path.join(td, "02_corporate_navy.pptx")
            self._unplaceable_fixture(path)
            base = C.prs_file(path)
            self.assertIsNone(C.xsd_errors_flat(base.slides[1]), "入力の Fallback 分岐が XSD 不適合")
            orig1 = C.c14n(base.slides[1]._element)
            want = {"subtle": 0, "standard": 34 - 9, "presenter": 34 - 9}
            for preset, ret in want.items():
                with self.subTest(preset=preset):
                    prs = C.prs_file(path)
                    self.assertEqual(animation.apply_animation(prs, preset), ret)
                    self.assertEqual(C.c14n(prs.slides[1]._element), orig1)  # 該当スライドは不変
                    for si, s in enumerate(prs.slides):
                        if si == 1:
                            continue
                        self.assertIsNotNone(s._element.find(C.pq("transition")), si)
                        self.assertIsNone(C.xsd_errors(s), si)
                        has_timing = s._element.find(C.pq("timing")) is not None
                        self.assertEqual(has_timing, preset != "subtle" and si in (3, 5, 6, 8), si)
                    out = C.prs_of(C.gen(path, design={"animation": preset}))
                    s1 = out.slides[1]._element
                    self.assertIsNone(s1.find(C.pq("transition")))
                    self.assertIsNone(s1.find(C.pq("timing")))
                    self.assertEqual(len(s1.findall("{%s}AlternateContent" % C.MC_NS)), 1)
                    for si, s in enumerate(out.slides):
                        self.assertIsNone(C.xsd_errors_flat(s), si)
            with self.subTest(preset="none"):
                prs = C.prs_file(path)
                self.assertEqual(animation.apply_animation(prs, "none"), 0)
                for si, s in enumerate(prs.slides):
                    for tag in ("transition", "timing"):
                        self.assertEqual(len(list(s._element.iter(C.pq(tag)))), 0, (si, tag))
                    self.assertIsNone(C.xsd_errors_flat(s), si)
            with self.subTest(cli=True):
                tdir = os.path.join(td, "tpl")
                os.makedirs(tdir)
                shutil.copy(path, os.path.join(tdir, "t_unplace.pptx"))
                inp, o = os.path.join(td, "in.json"), os.path.join(td, "o.pptx")
                C.write_json(inp, C.sample())
                p = C.run_cli("-i", inp, "-t", "t_unplace", "--animation", "subtle", "-o", o,
                              env={"SLIDEGEN_TEMPLATES_DIR": tdir})
                self.assertEqual(p.returncode, 0, p.stderr)
                warn = [l for l in p.stderr.splitlines() if l.startswith("警告: ")]
                self.assertTrue(warn, p.stderr)
                self.assertTrue(any(__import__("re").search(r"[12]", l) for l in warn), warn)
                self.assertNotIn("Traceback", p.stderr)

    def test_push_follows_slide_kind(self):
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            prs = C.prs_file("02_corporate_navy")
            lst = prs.slides._sldIdLst
            third = lst[2]
            lst.remove(third)
            lst.append(third)
            path = os.path.join(td, "02_corporate_navy.pptx")
            prs.save(path)
            out = C.prs_of(C.gen(path, design={"animation": "presenter"}))
            pushed = set()
            for si, s in enumerate(out.slides):
                kids = [C.lname(c) for c in s._element.find(C.pq("transition"))]
                if kids == ["push"]:
                    pushed.add(si)
                else:
                    self.assertEqual(kids, ["fade"], si)
            self.assertEqual(pushed, {3, 6, 9})


if __name__ == "__main__":
    unittest.main()
