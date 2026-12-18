"""Regression cases use only generated inputs and bundled configuration."""
import json
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

from lxml import etree
from PIL import Image
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

from build_from_spec import build_from_spec
from visual_audit import audit_package
from slide_design import REGIONS, compose, theme, contrast, morph_matches

CARD = dict(type="card", left=1, top=1, width=5, height=3, title="数据", bullets=["可读性"])


class DesignTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)

    def build(self, slides, **options):
        path = self.folder / "spec.json"
        path.write_text(json.dumps(dict(slides=slides, **options)), encoding="utf-8")
        with redirect_stdout(StringIO()):
            return build_from_spec(path, self.folder / "test.pptx")

    def xml(self, path, n=1):
        with zipfile.ZipFile(path) as z:
            return etree.fromstring(z.read(f"ppt/slides/slide{n}.xml"))

    def test_all_presets_default_card(self):
        styles = json.loads((ROOT / "references/style-presets.json").read_text(encoding="utf-8"))["styles"]
        self.assertEqual(len(styles), 12)
        for style in styles:
            with self.subTest(style=style["id"]):
                p = style["palette"]
                built = self.build([{"elements": [CARD]}], style=style["id"])
                s = self.xml(built).find(".//{*}sp")
                fill = s.find("./{*}spPr/{*}solidFill/{*}srgbClr").get("val")
                self.assertEqual(fill, p["surface"][1:])
                ink = s.findall(".//{*}rPr/{*}solidFill/{*}srgbClr")[-1].get("val")
                self.assertGreaterEqual(contrast(ink, fill), 4.5)
        page = self.xml(self.build([{"elements": [CARD]}], palette=styles[0]["palette"]))
        self.assertEqual(page.find(".//{*}spPr/{*}solidFill/{*}srgbClr").get("val"), "203747")

    def test_slots_are_real_and_unknowns_rejected(self):
        palette, _, _ = theme({})
        for key, slots in REGIONS.items():
            for name, coords in slots.items():
                s = compose(dict(layout=key, elements=[dict(slot=name)]), 13.333, 7.5, palette)
                result = s["elements"][0]
                for k, expected in zip(("left","top","width","height"), coords):
                    self.assertAlmostEqual(result[k], expected)
        deck = Presentation(self.build([dict(layout=x, headline="标题") for x in REGIONS]))
        self.assertNotEqual(deck.slides[0].shapes[0].left, deck.slides[7].shapes[0].left)
        self.assertEqual(deck.slides[4].shapes[0].text_frame._txBody.bodyPr.get("vert"), "eaVert")
        for bad in [dict(layout="L13"), dict(layout="L01", elements=[CARD]),
                    dict(layout="L08", headline="A", elements=[dict(type="textbox", slot="title")]),
                    dict(layout="L12", elements=[dict(type="chart", slot="missing")])]:
            with self.assertRaises(ValueError):
                self.build([bad])

    def test_image_fit(self):
        path = self.folder / "wide.png"
        Image.new("RGB", (1200, 450), "navy").save(path)
        pages = [dict(layout="L06", image=dict(path=str(path), fit=mode)) for mode in ("contain","cover")]
        deck = Presentation(self.build(pages))
        a, b = [p.shapes[0] for p in deck.slides]
        self.assertAlmostEqual(a.width/a.height, 1200/450, places=5)
        self.assertGreater(b.crop_left, 0)
        self.assertAlmostEqual(b.crop_left, b.crop_right)

    def test_process_order_and_click_contract(self):
        process = dict(type="process", slot="visual", tree={
            "label":"确认", "children":[{"label":"条件一", "children":["下一步"]},"条件二"]})
        file = self.build([dict(layout="L11", elements=[dict(process, reveal=m)])
                           for m in ("static","auto","click")])
        for n in (1,2,3):
            root = self.xml(file, n)
            levels = root.findall(".//{*}spTree/{*}grpSp")
            self.assertEqual(len(levels), 3)
            self.assertIsNone(levels[0].find(".//{*}cxnSp"))
            for level in levels[1:]:
                self.assertIsNotNone(level.find(".//{*}cxnSp"))
            ids = [g.find("./{*}nvGrpSpPr/{*}cNvPr").get("id") for g in levels]
            starts = root.findall(".//{*}cTn[@nodeType='mainSeq']/{*}childTnLst/{*}par/{*}cTn/{*}stCondLst/{*}cond")
            self.assertEqual([c.get("delay") for c in starts], [[],["0"],["indefinite"]*2][n-1])
            entrances = root.findall(".//{*}cTn[@presetClass='entr']")
            self.assertEqual([e.find(".//{*}spTgt").get("spid") for e in entrances], ids[1:] if n>1 else [])
            if n==2:
                times = [int(e.find("./{*}stCondLst/{*}cond").get("delay")) for e in entrances]
                self.assertGreaterEqual(times[1]-times[0], 320)
        with self.assertRaises(ValueError):
            self.build([dict(layout="L11", elements=[dict(process, tree={"label":"A","children":["a"]*14})])])

    def test_visual_defects_and_controls(self):
        bad = dict(CARD, fill="#FFFFFF", left=11)
        issues = audit_package(self.build([{"elements":[bad]}], palette={"ink":"#FFFEEE"}))
        self.assertTrue({"contrast","off-slide"} <= {i["code"] for i in issues if i["level"]=="error"})
        self.assertFalse(audit_package(self.build([{"elements":[CARD]}])))
        repeated = [dict(type="textbox", left=1, top=1+i*.48, width=3, height=.4,
                         lines=[dict(text=str(i), size=10)]) for i in range(7)]
        warnings = audit_package(self.build([dict(elements=repeated)]*2))
        self.assertTrue({"small-text","repeated-layout"} <= {i["code"] for i in warnings})

    def test_rendered_bounds_are_audited(self):
        from types import SimpleNamespace as Obj
        from unittest.mock import Mock
        from visual_audit import measure_slide
        shapes = Mock()
        shapes.Count = 2
        shapes.side_effect = [Obj(Name=str(k), Type=17, Width=150, Height=30, Rotation=0, HasTextFrame=True,
                                  TextFrame=Obj(HasText=True, TextRange=Obj(Text="测量示例", BoundLeft=k,
                                  BoundTop=5, BoundWidth=148, BoundHeight=68))) for k in (0, 100)]
        issues = []
        measure_slide(Obj(Shapes=shapes), 1, issues)
        self.assertEqual([i["code"] for i in issues], ["text-overflow", "text-overflow", "text-intersection"])
        self.assertEqual(issues[0]["level"], "error")

    def test_legacy_json_and_preserved_click(self):
        el = dict(CARD, id="card", fill="#E0EEFA", anim={"kind":"fade", "trigger":"click"})
        path = self.build([dict(elements=[el], timeline={"on_click":[dict(target="card",kind="focus_pulse")]})])
        root = self.xml(path)
        self.assertEqual(len(root.findall(".//{*}cTn[@nodeType='clickEffect']")), 2)
        self.assertEqual(root.find(".//{*}spPr/{*}solidFill/{*}srgbClr").get("val"), "E0EEFA")
        with self.assertRaises(ValueError):
            self.build([dict(elements=[el,el])])

    def test_morph_requires_continuity(self):
        rule = {"elements": [dict(type="rect", name="!!ink_rule", width=1.5, height=.03)]}
        self.assertFalse(morph_matches(rule, rule, "byObject"))
        layer = {"layers": [{"name":"!!layer_0", "path":"landscape.png"}]}
        self.assertTrue(morph_matches(layer, layer, "byObject"))
        def page(name, text):
            return dict(elements=[dict(type="textbox", left=1, top=1, width=4, height=.8,
                                       name=name, lines=[dict(text=text)])],
                        transition=dict(type="morph", option="byChar"))
        deck = self.build([page("!!title", "书与光"), page("!!title", "书与人"),
                           page("!!title", "期待明天"), page("!!other", "期待春天")])
        self.assertIsNotNone(self.xml(deck, 2).find(".//{*}morph"))
        for n in (1,3,4):
            self.assertIsNone(self.xml(deck, n).find(".//{*}morph"))
            self.assertIsNotNone(self.xml(deck, n).find(".//{*}fade"))

    def test_baseline_and_automatic_timing(self):
        boxes = [dict(type="textbox", left=1, top=1+i*.7, width=5, height=.6,
                      lines=[dict(text=str(i), size=18)], anim=dict(kind="fade")) for i in range(6)]
        file = self.build([dict(elements=boxes)])
        old = self.folder / "old.pptx"
        old.write_bytes(file.read_bytes())
        file = self.build([dict(elements=boxes)], style="ink-and-mineral")
        self.assertIn("reused-body", [i["code"] for i in audit_package(file, old)])
        self.assertFalse(any(i["code"]=="entry-wait" for i in audit_package(file)))
        file = self.build([dict(elements=[dict(e,left=4) for e in boxes])])
        self.assertNotIn("reused-body", [i["code"] for i in audit_package(file, old)])

    def test_holdout_no_art(self):
        # Unstyled, non-medical data comparison with no external assets.
        page = dict(layout="L10", headline="两地库存", elements=[
            dict(type="table", slot="left", rows=[["区域","件数"],["南","20"],["北","15"]]),
            dict(type="chart", slot="right", categories=["南","北"], series=[dict(name="件数", values=[20,15])])])
        deck = Presentation(self.build([page]))
        shapes = deck.slides[0].shapes
        self.assertTrue(shapes[0].has_table and shapes[1].has_chart)
        self.assertLess(shapes[0].left+shapes[0].width, shapes[1].left)
        self.assertEqual(list(shapes[1].chart.series[0].values), [20,15])


if __name__ == "__main__":
    unittest.main()
