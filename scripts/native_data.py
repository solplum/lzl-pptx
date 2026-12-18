"""Editable PowerPoint charts with embedded workbooks, and native tables."""

from __future__ import annotations

import math
import re
from collections.abc import Sequence
from typing import Any

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_DATA_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt
from lxml import etree

import ooxml_motion as om
from slide_design import readable


_COLOR_KEYS = ("bg", "ink", "muted", "accent", "accent2", "accent3", "surface", "border")
_HEX_RE = re.compile(r"^#[0-9a-fA-F]{6}$")
_CHART_KINDS = {"bar", "column", "line"}


def _fail(message: str) -> None:
    raise ValueError(f"native data: {message}")


def _rgb(value: Any, key: str) -> RGBColor:
    if not isinstance(value, str) or not _HEX_RE.fullmatch(value):
        _fail(f"palette[{key!r}] must be a #RRGGBB string")
    return RGBColor.from_string(value[1:].upper())


def _palette(palette: dict[str, str]) -> dict[str, RGBColor]:
    if not isinstance(palette, dict):
        _fail("palette must be a mapping")
    missing = [key for key in _COLOR_KEYS if key not in palette]
    if missing:
        _fail(f"palette is missing {', '.join(missing)}")
    return {key: _rgb(palette[key], key) for key in _COLOR_KEYS}


def _fonts(fonts: dict[str, str]) -> dict[str, str]:
    if not isinstance(fonts, dict):
        _fail("fonts must be a mapping")
    for key in ("body", "display"):
        if not isinstance(fonts.get(key), str) or not fonts[key].strip():
            _fail(f"fonts[{key!r}] must be a non-empty font family")
    return {"body": fonts["body"], "display": fonts["display"]}


def _geometry(el: dict[str, Any]) -> tuple[float, float, float, float]:
    if not isinstance(el, dict):
        _fail("element must be a mapping")
    values: list[float] = []
    for key in ("left", "top", "width", "height"):
        try:
            value = float(el[key])
        except (KeyError, TypeError, ValueError) as exc:
            raise ValueError(f"native data: element[{key!r}] must be numeric") from exc
        if not math.isfinite(value):
            _fail(f"element[{key!r}] must be finite")
        if key in ("width", "height") and value <= 0:
            _fail(f"element[{key!r}] must be greater than zero")
        if key in ("left", "top") and value < 0:
            _fail(f"element[{key!r}] must be non-negative")
        values.append(value)
    return tuple(values)  # type: ignore[return-value]


def _set_shape_name(shape: Any, name: Any) -> None:
    if name is None:
        return
    if not isinstance(name, str) or not name.strip():
        _fail("name must be a non-empty string when supplied")
    om.set_shape_name(shape, name)


def _validate_chart(el: dict[str, Any]) -> tuple[list[str], list[dict[str, Any]], str, str | None]:
    categories = el.get("categories")
    if not isinstance(categories, Sequence) or isinstance(categories, (str, bytes)) or not categories:
        _fail("chart.categories must be a non-empty list")
    if not all(isinstance(item, str) for item in categories):
        _fail("chart categories must be strings")
    category_values = list(categories)
    if any(not item.strip() for item in category_values):
        _fail("chart.categories cannot contain blank labels")
    series = el.get("series")
    if not isinstance(series, Sequence) or isinstance(series, (str, bytes)) or not series:
        _fail("chart.series must be a non-empty list")
    checked: list[dict[str, Any]] = []
    for index, item in enumerate(series):
        if not isinstance(item, dict) or not isinstance(item.get("name"), str) or not item["name"].strip():
            _fail(f"chart.series[{index}] must have a non-empty name")
        values = item.get("values")
        if not isinstance(values, Sequence) or isinstance(values, (str, bytes)) or len(values) != len(category_values):
            _fail(f"chart.series[{index}].values length must equal categories length")
        clean_values: list[float] = []
        for value_index, value in enumerate(values):
            if isinstance(value, bool):
                _fail(f"chart.series[{index}].values[{value_index}] must be finite numeric")
            try:
                number = float(value)
            except (TypeError, ValueError) as exc:
                raise ValueError(
                    f"native data: chart.series[{index}].values[{value_index}] must be finite numeric"
                ) from exc
            if not math.isfinite(number):
                _fail(f"chart.series[{index}].values[{value_index}] must be finite numeric")
            clean_values.append(number)
        checked.append({"name": item["name"], "values": clean_values})
    kind = el.get("kind", "bar")
    if kind not in _CHART_KINDS:
        _fail(f"chart.kind must be one of {sorted(_CHART_KINDS)}")
    number_format = el.get("number_format")
    if number_format is not None and (not isinstance(number_format, str) or not number_format.strip()):
        _fail("chart.number_format must be a non-empty string when supplied")
    return category_values, checked, kind, number_format


def _chart_type(kind: str) -> XL_CHART_TYPE:
    return {
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
    }[kind]


def _set_chart_background(chart: Any, color: RGBColor) -> None:
    """Set chartSpace/plotArea fills through the stable OOXML surface.

    python-pptx 1.0.x exposes axis and series formatting but does not expose
    chartArea or plotArea objects.  These are ordinary chart-space ``spPr``
    elements, so setting them directly keeps the chart editable and avoids a
    default white rectangle on a tinted slide.
    """

    ns_c = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"

    def make_sppr(parent: Any) -> Any:
        old = parent.find(f"{{{ns_c}}}spPr")
        if old is not None:
            parent.remove(old)
        sp_pr = etree.Element(f"{{{ns_c}}}spPr")
        solid = etree.SubElement(sp_pr, f"{{{ns_a}}}solidFill")
        etree.SubElement(solid, f"{{{ns_a}}}srgbClr", val=str(color))
        ln = etree.SubElement(sp_pr, f"{{{ns_a}}}ln")
        etree.SubElement(ln, f"{{{ns_a}}}noFill")
        before = next((e for e in parent if etree.QName(e).localname in
                       {"txPr", "externalData", "printSettings", "userShapes", "extLst"}), None)
        if before is not None:
            parent.insert(parent.index(before), sp_pr)
        else:
            parent.append(sp_pr)
        return sp_pr

    make_sppr(chart._chartSpace)
    plot_area = chart._chartSpace.find(f".//{{{ns_c}}}plotArea")
    if plot_area is not None:
        make_sppr(plot_area)


def _format_chart(chart: Any, colors: dict[str, RGBColor], fonts: dict[str, str], kind: str, number_format: str | None) -> None:
    chart.has_title = False
    chart.has_legend = False
    _set_chart_background(chart, colors["bg"])
    chart.chart_style = 2
    plot = chart.plots[0]
    if kind in ("bar", "column"):
        plot.gap_width = 55
    series_count = len(plot.series)
    if series_count > 1:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = fonts["body"]
        chart.legend.font.size = Pt(13)
        chart.legend.font.color.rgb = colors["ink"]
    series_colors = [colors[key] for key in ("accent", "accent2", "accent3", "ink", "muted")]
    markers = (XL_MARKER_STYLE.CIRCLE, XL_MARKER_STYLE.SQUARE, XL_MARKER_STYLE.TRIANGLE,
               XL_MARKER_STYLE.DIAMOND, XL_MARKER_STYLE.STAR, XL_MARKER_STYLE.X)
    for index, series in enumerate(plot.series):
        color = series_colors[index % len(series_colors)]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = color
        series.format.line.color.rgb = color
        series.format.line.width = Pt(2.25 if kind == "line" else 1.0)
        if kind == "line":
            series.marker.style = markers[index % len(markers)]
            series.marker.size = 7
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = color
            series.marker.format.line.color.rgb = color
    value_axis = chart.value_axis
    value_axis.has_major_gridlines = False
    value_axis.tick_labels.font.name = fonts["body"]
    value_axis.tick_labels.font.size = Pt(13)
    value_axis.tick_labels.font.color.rgb = colors["muted"]
    value_axis.format.line.color.rgb = colors["border"]
    category_axis = chart.category_axis
    category_axis.tick_labels.font.name = fonts["body"]
    category_axis.tick_labels.font.size = Pt(13)
    category_axis.tick_labels.font.color.rgb = colors["ink"]
    category_axis.format.line.color.rgb = colors["border"]
    if kind == "bar":
        category_axis.reverse_order = True
    if number_format:
        value_axis.tick_labels.number_format = number_format
    if series_count == 1 or number_format:
        plot.has_data_labels = True
        labels = plot.data_labels
        labels.show_value = True
        labels.show_legend_key = False
        labels.show_category_name = False
        labels.position = XL_DATA_LABEL_POSITION.ABOVE if kind == "line" else XL_DATA_LABEL_POSITION.OUTSIDE_END
        labels.font.name = fonts["body"]
        labels.font.size = Pt(14)
        labels.font.color.rgb = colors["ink"]
        if number_format:
            labels.number_format = number_format
    for latin in chart._chartSpace.iter(f"{{{om.NS_A}}}latin"):
        props = latin.getparent()
        props.set("lang", "zh-CN")
        east_asian = props.find(f"{{{om.NS_A}}}ea")
        if east_asian is None:
            east_asian = etree.Element(f"{{{om.NS_A}}}ea")
            latin.addnext(east_asian)
        east_asian.set("typeface", fonts["body"])


def _add_chart(slide: Any, el: dict[str, Any], colors: dict[str, RGBColor], fonts: dict[str, str]) -> Any:
    left, top, width, height = _geometry(el)
    categories, series, kind, number_format = _validate_chart(el)
    if kind == "bar" and (width < 3.0 or height < max(1.4, 0.36 * len(categories) + 0.65)):
        _fail("bar chart is too small for its category labels")
    if kind == "bar" and max(map(len, categories), default=0) > 12 and width < 5.5:
        _fail("bar chart is too narrow for its category labels")
    if kind == "column" and max(map(len, categories), default=0) > 7 and width < 5.5:
        _fail("column chart is too narrow for its category labels")
    if kind == "column" and height < 1.7:
        _fail("column chart height must be at least 1.7 inches")
    if kind == "line" and (width < 3.0 or height < 1.7):
        _fail("line chart must be at least 3.0 x 1.7 inches")
    data = CategoryChartData()
    data.categories = categories
    for item in series:
        data.add_series(item["name"], item["values"], number_format=number_format)
    shape = slide.shapes.add_chart(_chart_type(kind), Inches(left), Inches(top), Inches(width), Inches(height), data)
    _set_shape_name(shape, el.get("name"))
    _format_chart(shape.chart, colors, fonts, kind, number_format)
    return shape


def _validate_table_rows(rows: Any) -> list[list[str]]:
    if not isinstance(rows, Sequence) or isinstance(rows, (str, bytes)) or not rows:
        _fail("table.rows must be a non-empty rectangular list")
    if any(not isinstance(row, Sequence) or isinstance(row, (str, bytes)) or not row for row in rows):
        _fail("table.rows must contain non-empty row lists")
    width = len(rows[0])
    if any(len(row) != width for row in rows):
        _fail("table.rows must be rectangular")
    if not all(isinstance(v, str) for row in rows for v in row):
        _fail("table cells must be strings with explicit units/formatting")
    values = [list(row) for row in rows]
    if any(any(not value.strip() for value in row) for row in values):
        _fail("table.rows cannot contain blank cells")
    return values


def _format_cell(cell: Any, text: str, font: str, color: RGBColor, size: float, bold: bool, fill_color: RGBColor) -> None:
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill_color
    cell.margin_left = Inches(0.08)
    cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.05)
    cell.margin_bottom = Inches(0.05)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    om.style_run(p.add_run(), text, size, color, bold=bold, font_name=font)


def _add_table(slide: Any, el: dict[str, Any], colors: dict[str, RGBColor], fonts: dict[str, str]) -> Any:
    left, top, width, height = _geometry(el)
    rows = _validate_table_rows(el.get("rows"))
    row_count, col_count = len(rows), len(rows[0])
    min_height = 0.58 * row_count
    if height < min_height:
        _fail(f"table height must be at least {min_height:.2f} inches for {row_count} rows")
    if width < 1.35 * col_count:
        _fail(f"table width must be at least {1.35 * col_count:.2f} inches for {col_count} columns")
    column_width = width / col_count
    for row in rows:
        for value in row:
            approximate_lines = max(1, math.ceil(len(value) * 0.15 / max(0.01, column_width - 0.16)))
            if height / row_count < 0.3 * approximate_lines + 0.16:
                _fail("table cell text does not fit the supplied height")
    shape = slide.shapes.add_table(row_count, col_count, Inches(left), Inches(top), Inches(width), Inches(height))
    _set_shape_name(shape, el.get("name"))
    table = shape.table
    for column in table.columns:
        column.width = Inches(width / col_count)
    for row in table.rows:
        row.height = Inches(height / row_count)
    for row_index, row in enumerate(rows):
        for col_index, value in enumerate(row):
            header = row_index == 0
            if header:
                fill = colors["accent"]
                text_color = om.hex_to_rgb(readable(str(colors["bg"]), str(fill), str(colors["ink"])))
            else:
                fill = colors["surface"] if row_index % 2 else colors["bg"]
                text_color = colors["ink"]
            _format_cell(
                table.cell(row_index, col_index),
                value,
                fonts["body"],
                text_color,
                16.0 if header else 15.0,
                header,
                fill,
            )
    return shape


def add_native_data(slide: Any, el: dict[str, Any], palette: dict[str, str], fonts: dict[str, str]) -> Any:
    """Add an editable chart or table from a validated declarative element."""

    colors = _palette(palette)
    font_map = _fonts(fonts)
    if not isinstance(el, dict):
        _fail("element must be a mapping")
    element_type = el.get("type")
    if element_type == "chart":
        return _add_chart(slide, el, colors, font_map)
    if element_type == "table":
        return _add_table(slide, el, colors, font_map)
    _fail("element.type must be 'chart' or 'table'")
    raise AssertionError("unreachable")
