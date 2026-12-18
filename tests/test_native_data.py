from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from pptx import Presentation


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from native_data import add_native_data  # noqa: E402


PALETTE = {
    "bg": "#F7FAFC",
    "ink": "#142A43",
    "muted": "#60758A",
    "accent": "#0F6B78",
    "accent2": "#4E91A3",
    "accent3": "#C83B4A",
    "surface": "#EAF2F5",
    "border": "#B7CAD2",
}
FONTS = {"body": "微软雅黑", "display": "微软雅黑"}


class NativeDataTests(unittest.TestCase):
    def setUp(self) -> None:
        self.prs = Presentation()
        self.prs.slide_width = 12192000
        self.prs.slide_height = 6858000
        self.slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])

    def test_chart_is_editable_and_embeds_values(self) -> None:
        shape = add_native_data(
            self.slide,
            {
                "type": "chart",
                "name": "clinical_chart",
                "left": 0.6,
                "top": 0.6,
                "width": 6.0,
                "height": 3.0,
                "kind": "bar",
                "categories": ["肺癌", "结直肠癌", "肝癌"],
                "series": [{"name": "占比", "values": [0.22, 0.107, 0.076]}],
                "number_format": "0%",
            },
            PALETTE,
            FONTS,
        )
        self.assertEqual(shape.chart.plots[0].series[0].values, (0.22, 0.107, 0.076))
        self.assertTrue(shape.chart.plots[0].has_data_labels)
        with tempfile.TemporaryDirectory() as temp_dir:
            target = Path(temp_dir) / "chart.pptx"
            self.prs.save(target)
            reopened = Presentation(target)
            self.assertEqual(reopened.slides[0].shapes[0].name, "clinical_chart")
            with zipfile.ZipFile(target) as package:
                workbook_names = [name for name in package.namelist() if name.startswith("ppt/embeddings/")]
                self.assertTrue(workbook_names)
                with zipfile.ZipFile(package.open(workbook_names[0])) as workbook_package:
                    workbook_xml = b"\n".join(
                        workbook_package.read(name)
                        for name in workbook_package.namelist()
                        if name.endswith(".xml")
                    )
                self.assertIn(b"0.22", workbook_xml)
                self.assertIn("肺癌".encode("utf-8"), workbook_xml)

    def test_table_is_editable_and_round_trips(self) -> None:
        shape = add_native_data(
            self.slide,
            {
                "type": "table",
                "name": "evidence_table",
                "left": 0.6,
                "top": 0.6,
                "width": 6.0,
                "height": 1.9,
                "rows": [["指标", "结果"], ["局部控制率", "89.4%"], ["完全缓解率", "31.8%"]],
            },
            PALETTE,
            FONTS,
        )
        self.assertEqual(shape.table.cell(1, 0).text, "局部控制率")
        with tempfile.TemporaryDirectory() as temp_dir:
            target = Path(temp_dir) / "table.pptx"
            self.prs.save(target)
            reopened = Presentation(target)
            table = next(item.table for item in reopened.slides[0].shapes if item.has_table)
            self.assertEqual(table.cell(2, 1).text, "31.8%")

    def test_all_chart_kinds_and_multi_series_use_editable_series(self) -> None:
        for index, kind in enumerate(("bar", "column", "line")):
            shape = add_native_data(
                self.slide,
                {
                    "type": "chart",
                    "name": f"chart_{kind}",
                    "left": 0.4 + index * 4.2,
                    "top": 3.6,
                    "width": 3.8,
                    "height": 2.8,
                    "kind": kind,
                    "categories": ["A", "B", "C"],
                    "series": [
                        {"name": "队列一", "values": [1, 2, 3]},
                        {"name": "队列二", "values": [2, 3, 4]},
                    ],
                    "number_format": "0.0",
                },
                PALETTE,
                FONTS,
            )
            self.assertEqual(len(shape.chart.plots[0].series), 2)
            self.assertTrue(shape.chart.has_legend)
            self.assertEqual(shape.chart.value_axis.tick_labels.font.size.pt, 13)
            self.assertEqual(shape.chart.category_axis.tick_labels.font.size.pt, 13)
            self.assertTrue(shape.chart.plots[0].has_data_labels)
            self.assertEqual(shape.chart.plots[0].data_labels.font.size.pt, 14)

    def test_invalid_data_fails_fast(self) -> None:
        base = {"type": "chart", "left": 0, "top": 0, "width": 4, "height": 2, "categories": ["A"]}
        for bad_series in ([], [{"name": "x", "values": [float("nan")]}], [{"name": "x", "values": [1, 2]}]):
            with self.subTest(bad_series=bad_series), self.assertRaises(ValueError):
                add_native_data(self.slide, {**base, "series": bad_series}, PALETTE, FONTS)
        with self.assertRaises(ValueError):
            add_native_data(
                self.slide,
                {"type": "table", "left": 0, "top": 0, "width": 4, "height": 2, "rows": [["A"], ["B", "C"]]},
                PALETTE,
                FONTS,
            )

    def test_cjk_and_four_series(self) -> None:
        el = dict(type="chart", kind="line", left=1, top=1, width=10, height=4,
                  categories=["周一", "周二"], series=[
                      {"name": f"地区{i}", "values":[i, i + 1]} for i in range(4)])
        chart = add_native_data(self.slide, el, PALETTE, FONTS).chart
        ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        latin = list(chart._chartSpace.iter(ns+"latin"))
        self.assertTrue(latin)
        for node in latin:
            self.assertEqual(node.getparent().find(ns+"ea").get("typeface"), FONTS["body"])
        self.assertEqual(len({s.marker.style for s in chart.series}), 4)
        self.assertEqual(len({str(s.format.line.color.rgb) for s in chart.series}), 4)


if __name__ == "__main__":
    unittest.main()
