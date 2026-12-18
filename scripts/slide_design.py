"""Content regions, aspect-safe image placement and native branching diagrams."""
from __future__ import annotations

import json
import math
from collections import Counter
from pathlib import Path

from PIL import Image
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt

import ooxml_motion as om


def theme(spec):
    preset = {}
    if spec.get("style"):
        path = Path(__file__).resolve().parents[1] / "references" / "style-presets.json"
        styles = json.loads(path.read_text(encoding="utf-8"))["styles"]
        preset = next((s for s in styles if s["id"] == spec["style"]), None)
        if preset is None:
            raise ValueError(f"Unknown style {spec['style']!r}")
    p = {**preset.get("palette", {}), **spec.get("palette", {})}
    semantic = any(page.get("layout") for page in spec.get("slides", []))
    if not p and semantic:
        p = dict(bg="#FAFBFA", surface="#E8F0F2", ink="#142F42", muted="#425D68",
                 accent="#01685E", accent2="#B64514", accent3="#345D94",
                 border="#B4C9CC", track="#DBE5E7")
    # Explicit legacy 'card' and per-element 'fill' still take precedence.
    p.setdefault("surface", p.get("card", "#F6F0E3"))
    p.setdefault("card", p["surface"])
    for key, default in dict(bg="#E6D5BA", ink="#1E2420", muted="#4E564E", border="#C2B297",
                             track="#D3C3A8", accent="#B83B2A", accent2="#1F4E5F",
                             accent3="#2E6F5E").items():
        p.setdefault(key, default)
    fonts = {"display": "微软雅黑" if semantic else "宋体", "body": "微软雅黑", "mono": "微软雅黑",
             **preset.get("fonts", {}), **spec.get("fonts", {})}
    return p, fonts, {**preset.get("surface_style", {}), **spec.get("surface_style", {})}


def contrast(a, b):
    def lum(color):
        rgb = [v / 255 for v in om.hex_to_rgb(color)]
        return sum(w * (x / 12.92 if x <= .04045 else ((x + .055) / 1.055) ** 2.4)
                   for x, w in zip(rgb, (.2126, .7152, .0722)))
    low, high = sorted((lum(a), lum(b)))
    return (high + .05) / (low + .05)


def readable(preferred, ground, fallback):
    if contrast(preferred, ground) >= 4.5:
        return preferred
    return max((fallback, "#FFFFFF", "#101820"), key=lambda c: contrast(c, ground))


# Reference coordinates are inches at 13.333 x 7.5. Boxes are intentionally
# disjoint except for hero art where the selected image must have a quiet area.
W = 13.333
H = 7.5
HEADER = dict(eyebrow=(.66, .34, 12, .34), title=(.64, .83, 12, .82),
              source=(.67, 6.88, 12, .38))
REGIONS = {
    "L01": dict(visual=(0, 0, W, H), eyebrow=(.77, 1.13, 5.6, .4),
                title=(.72, 1.78, 5.85, 1.94), body=(.76, 4.03, 5.6, 2.25)),
    "L02": dict(visual=(0, 0, W, 4.47), title=(.64, 4.94, 5.1, 1.83),
                body=(6.05, 4.98, 6.59, 1.83), source=HEADER["source"]),
    "L03": dict(visual=(0, 2.55, W, 4.95), title=(.62, .47, 6.16, 1.77),
                body=(7.27, .52, 5.38, 1.7)),
    "L04": dict(eyebrow=(.67, 1, 5.1, .38), title=(.62, 1.68, 5.13, 1.75),
                body=(.65, 3.74, 5.06, 2.79), visual=(6.12, 0, 7.213, H),
                source=(.65, 6.82, 5.14, .41)),
    "L05": dict(visual=(0, 0, 9.88, H), title=(11.77, .71, .94, 6.12),
                body=(10.39, .76, .93, 6.1)),
    "L06": {**HEADER, "visual": (3.9, 1.85, 5.5, 4.76),
            "left": (.62, 2.28, 3, 3.91), "right": (9.7, 2.28, 3, 3.91)},
    "L07": dict(visual=(0, 0, 8.28, H), title=(8.79, 1.08, 4, 2.23),
                body=(8.82, 3.56, 3.85, 2.89), source=(8.82, 6.67, 3.85, .59)),
    "L08": {**HEADER, "visual": (.63, 1.92, 7.93, 4.64), "body": (9.04, 2.27, 3.63, 4.05)},
    "L09": dict(eyebrow=(1.3, 1.51, 10.73, .54), title=(1.25, 2.32, 10.83, 1.74),
                body=(1.83, 4.46, 9.67, 1.63), source=HEADER["source"]),
    "L10": {**HEADER, "left": (.64, 1.98, 5.79, 4.56), "right": (6.92, 1.98, 5.78, 4.56)},
    "L11": {**HEADER, "visual": (.64, 1.91, 12.05, 4.64)},
    "L12": {**HEADER, "body": (.66, 1.83, 11.93, .73), "visual": (.65, 2.77, 12.03, 3.87)},
}


def morph_matches(previous, current, option):
    """Prefer a short fade to an unmatched morph that flashes the bare background."""
    if option not in {"byObject", "byWord", "byChar"}:
        raise ValueError(f"Unsupported morph option {option!r}")
    def anchors(page):
        out = {}
        for item in [*page.get("layers", []), *page.get("elements", [])]:
            name = item.get("name") or ""
            if not name.startswith("!!"):
                continue
            if name in out:
                raise ValueError(f"Duplicate Morph anchor {name}")
            out[name] = item
        return out
    before, after = anchors(previous), anchors(current)
    for key in before.keys() & after.keys():
        a, b = before[key], after[key]
        if a.get("type") != b.get("type") or key.lower().startswith(("!!bg", "!!seal", "!!page")):
            continue
        if option == "byObject":
            if a.get("type") == "rect" and any(
                min(float(item.get("width", 0)), float(item.get("height", 0))) < .1 for item in (a, b)
            ):
                continue  # A shared decorative hairline cannot carry a scene change.
            if a.get("path") == b.get("path"):
                return True
            continue
        if len(a.get("lines", [])) != 1 or len(b.get("lines", [])) != 1:
            continue
        first, second = (item["lines"][0]["text"] for item in (a, b))
        if any("\n" in t or "\r" in t for t in (first, second)):
            continue
        if option == "byWord":
            if set(first.split()) & set(second.split()):
                return True
            continue
        first, second = "".join(first.split()), "".join(second.split())
        length = max(len(first), len(second))
        if 0 < length <= 14 and sum((Counter(first) & Counter(second)).values()) >= length * .3:
            return True
    return False


def compose(slide, width, height, palette):
    code = slide.get("layout")
    if code is None:
        if any(k in slide for k in ("headline", "eyebrow", "body", "source", "image")) or any(
            "slot" in e for k in ("layers", "elements") for e in slide.get(k, [])
        ):
            raise ValueError("Content fields and slots require layout L01–L12")
        return slide
    if code not in REGIONS:
        raise ValueError(f"Unknown layout {code!r}")
    regions = REGIONS[code]
    used = set()
    ground = palette.get(slide.get("bg", "bg"), slide.get("bg", palette["bg"]))
    def place(element):
        slot = element.get("slot")
        if not slot:
            return element
        if slot not in regions:
            raise ValueError(f"{code}: invalid slot {slot!r}. Available: {', '.join(regions)}")
        if slot in used or any(key in element for key in ("left", "top", "width", "height")):
            raise ValueError(f"{code}: duplicate or conflicting placement for {slot}")
        used.add(slot)
        x, y, w, h = regions[slot]
        return {**element, "left": x * width / W, "top": y * height / H,
                "width": w * width / W, "height": h * height / H}
    elements = [place(e) for e in slide.get("elements", [])]
    layers = [place(layer) for layer in slide.get("layers", [])]
    if "image" in slide:
        image = slide["image"]
        image = {"path": image} if isinstance(image, str) else image
        layers.append(place({"fit": "cover" if code in ("L01", "L02", "L03", "L04", "L07") else "contain",
                             **image, "slot": "visual"}))
    for field, slot, size, color in (
        ("headline", "title", 42 if code in ("L01", "L09") else 32, "ink"),
        ("eyebrow", "eyebrow", 14, "accent"), ("body", "body", 19, "ink"),
        ("source", "source", 11, "muted")
    ):
        if field not in slide:
            continue
        value = slide[field]
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"Expected non-empty {field} text")
        is_title = field == "headline"
        align = "center" if code == "L09" else "left"
        lines = [{"text": line, "size": size, "font": "display" if is_title else "body",
                  "color": readable(palette[color], ground, palette["ink"]),
                  "bold": field in ("headline", "eyebrow"), "line_spacing": 1.1,
                  "space_after": 6 if field == "body" else 0} for line in value.splitlines()]
        elements.append(place({"type": "vertical_textbox" if code == "L05" else "textbox",
                               "lines": lines, "slot": slot, "name": f"{code}.{field}",
                               "align": align, "anchor": "middle" if field != "body" else "top"}))
    if not used:
        raise ValueError(f"{code} requires a content field or positioned slot. Omit layout for free coordinates.")
    return {**slide, "layers": layers, "elements": elements}


def add_picture(slide, path, layer, w, h):
    x, y = float(layer.get("left", 0)), float(layer.get("top", 0))
    fit = layer.get("fit", "contain" if layer.get("slot") else "stretch")
    if fit not in ("contain", "cover", "stretch") or min(w, h) <= 0:
        raise ValueError(f"Invalid image fit or dimensions: {fit}, {w}, {h}")
    with Image.open(path) as im:
        ratio = im.width / im.height
    aspect = w / h
    if fit == "contain":
        new_w, new_h = min(w, h * ratio), min(h, w / ratio)
        x, y = x + (w - new_w) / 2, y + (h - new_h) / 2
        w, h = new_w, new_h
    pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(w), Inches(h))
    if fit == "cover":
        fx, fy = float(layer.get("focus_x", .5)), float(layer.get("focus_y", .5))
        if not (0 <= fx <= 1 and 0 <= fy <= 1):
            raise ValueError("Image focus must be in [0,1]")
        dx, dy = max(0, 1 - aspect / ratio), max(0, 1 - ratio / aspect)
        pic.crop_left, pic.crop_right = dx * fx, dx * (1 - fx)
        pic.crop_top, pic.crop_bottom = dy * fy, dy * (1 - fy)
    return pic


def add_process(slide, el, palette, fonts):
    """One editable group per depth. Incoming edges always reveal with their children."""
    x, y, w, h = (float(el[k]) for k in ("left", "top", "width", "height"))
    size = float(el.get("size", 18))
    mode = el.get("reveal", "static")
    if mode not in ("static", "auto", "click") or "anim" in el or "id" in el:
        raise ValueError("process takes reveal=static/auto/click and owns its timeline, not anim/id")
    rows = []
    def visit(node, depth, start, parent):
        if isinstance(node, str):
            node = {"label": node}
        if not isinstance(node, dict) or not isinstance(node.get("label"), str) or not node["label"].strip():
            raise ValueError("process requires a label at every node")
        children = node.get("children", [])
        if not isinstance(children, list):
            raise ValueError("children must be a list")
        if depth == len(rows):
            rows.append([])
        item = {"label": node["label"], "start": start, "parent": parent}
        rows[depth].append(item)
        count = 0
        for child in children:
            count += visit(child, depth + 1, start + count, item)
        item["span"] = max(1, count)
        return item["span"]

    leaves = visit(el["tree"], 0, 0, None)
    if len(rows) < 2 or not math.isfinite(size) or size <= 0:
        raise ValueError("process requires at least two levels and a positive font size")
    col, pitch = w / leaves, h / len(rows)
    height = min(pitch * .68, 1.07)
    if col < 1.35 or height * 72 < size * 1.32:
        raise ValueError("Process is too dense for its region. Use a wider slot or split at a branch.")
    ink = om.hex_to_rgb(palette["ink"])
    accent = om.hex_to_rgb(palette["accent"])
    surface = om.hex_to_rgb(palette["surface"])
    items = []
    for level, row in enumerate(rows):
        group = slide.shapes.add_group_shape()
        group.name = f"{el.get('name', 'Process')} / {level + 1}"
        top = y + level * pitch + (pitch - height) / 2
        for item in row:
            center = x + col * (item["start"] + item["span"] / 2)
            item["cx"] = center
            parent = item["parent"]
            if parent:
                prior = top - pitch + height
                mid = (top + prior) / 2
                path = [(parent["cx"], prior), (parent["cx"], mid), (center, mid), (center, top)]
                for (x1, y1), (x2, y2) in zip(path, path[1:]):
                    if (x1, y1) != (x2, y2):
                        edge = group.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                            Inches(x1), Inches(y1), Inches(x2), Inches(y2))
                        edge.line.color.rgb, edge.line.width = accent, Pt(1.5)
            width = min(w * .8 if not level else 6.1, col * item["span"] - .22)
            fill = ink if level == 0 else (accent if level == 1 else surface)
            fg = readable(palette["ink"], str(fill), palette["bg"])
            # add_rect accepts slide-like group objects with a .shapes collection.
            node = om.add_rect(group, center - width / 2, top, width, height, fill, name=item["label"])
            tf = node.text_frame
            tf.word_wrap, tf.auto_size, tf.vertical_anchor = True, MSO_AUTO_SIZE.NONE, MSO_ANCHOR.MIDDLE
            tf.margin_top = tf.margin_bottom = Pt(0)
            tf.margin_left = tf.margin_right = Pt(5)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            om.style_run(p.add_run(), item["label"], size, om.hex_to_rgb(fg), level < 2, fonts["body"])
        if level and mode != "static":
            items.append({"spid": group.shape_id, "kind": "fade", "dur_ms": 320,
                          "delay_ms": 0 if mode == "click" else 100 + (level - 1) * 550,
                          "trigger": "click" if mode == "click" else "auto"})
    return items
