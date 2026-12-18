"""Report measured defects separately from items requiring a visual decision."""
from __future__ import annotations

from collections import Counter
from itertools import combinations
import json
from pathlib import Path
import subprocess
import zipfile

from lxml import etree
import numpy as np
from PIL import Image, ImageDraw

from slide_design import contrast


def finding(issues, page, code, detail, level="review"):
    issues.append({"page": page, "level": level, "code": code, "detail": detail})


def rect(shape):
    t = shape.find("./{*}spPr/{*}xfrm")
    if t is None:
        t = shape.find("./{*}xfrm")
    if t is None or t.find("{*}off") is None or t.find("{*}ext") is None:
        return None
    off, ext = t.find("{*}off"), t.find("{*}ext")
    x, y, w, h = (int(v) / 12700 for v in
                  (off.get("x"), off.get("y"), ext.get("cx"), ext.get("cy")))
    return x, y, x + w, y + h


def intersection(a, b):
    return (max(0, min(a[2], b[2]) - max(a[0], b[0])),
            max(0, min(a[3], b[3]) - max(a[1], b[1])))


def solid(shape):
    if shape is None:
        return None
    color = shape.find("./{*}solidFill/{*}srgbClr")
    if color is not None and not len(color):
        return color.get("val")
    return None


def text_of(shape):
    return "".join(t.text or "" for t in shape.findall(".//{*}t")).strip()


def body_boxes(path):
    """Read the positions of editable content from two generated deck versions."""
    with zipfile.ZipFile(path) as z:
        height = int(etree.fromstring(z.read("ppt/presentation.xml")).find("{*}sldSz").get("cy"))/12700
        result = []
        for page in slide_paths(z):
            tree = etree.fromstring(z.read(page)).find("./{*}cSld/{*}spTree")
            rows = Counter()
            for shape in tree:
                box = rect(shape)
                text = text_of(shape)
                if text and box and height*.10 <= box[1] < height*.88:
                    rows[(text, tuple(round(v) for v in box))] += 1
            result.append(rows)
        return result


def slide_paths(z):
    pres = etree.fromstring(z.read("ppt/presentation.xml"))
    rels = {r.get("Id"): r.get("Target") for r in
            etree.fromstring(z.read("ppt/_rels/presentation.xml.rels"))}
    for s in pres.findall("./{*}sldIdLst/{*}sldId"):
        target = rels[s.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")]
        yield target.lstrip("/") if target.startswith("/") else "ppt/" + target


def audit_package(path, baseline=None):
    issues, signatures = [], []
    if baseline:
        for n, (new, old) in enumerate(zip(body_boxes(path), body_boxes(baseline)), 1):
            same = sum((new & old).values())
            total = sum(new.values())
            if same >= 4 and same >= .75 * total:
                finding(issues, n, "reused-body", f"{same}/{total} editable body boxes unchanged vs baseline")
    with zipfile.ZipFile(path) as z:
        sz = etree.fromstring(z.read("ppt/presentation.xml")).find("{*}sldSz")
        width, height = int(sz.get("cx")) / 12700, int(sz.get("cy")) / 12700
        media_pages = {}
        for n, fname in enumerate(slide_paths(z), 1):
            root = etree.fromstring(z.read(fname))
            slide_bg = solid(root.find("./{*}cSld/{*}bg/{*}bgPr"))
            tree = root.find("./{*}cSld/{*}spTree")
            signature, stack = Counter(), []
            small = count = 0
            for s in tree:
                box = rect(s)
                if not box:
                    continue
                content = text_of(s)
                geom = s.find("./{*}spPr")
                fill = solid(geom)
                if content:
                    if min(box[:2]) < -1 or box[2] > width + 1 or box[3] > height + 1:
                        finding(issues, n, "off-slide", content[:44], "error")
                    if height * .1 <= box[1] < height * .88:
                        signature[tuple(round(v / 4) for v in box)] += 1
                    # Only use definite, uniform backgrounds. Image, gradient, group,
                    # theme and partial overlaps must be judged on the actual render.
                    ground = fill
                    transparent = geom is not None and geom.find("./{*}noFill") is not None
                    if transparent:
                        ground = slide_bg
                        for under, color in reversed(stack):
                            dx, dy = intersection(under, box)
                            if dx * dy > 0:
                                ground = color if dx >= box[2]-box[0]-.1 and dy >= box[3]-box[1]-.1 else None
                                break
                    sizes = []
                    poor = []
                    for r in s.findall(".//{*}rPr"):
                        size = float(r.get("sz", 0)) / 100
                        if size:
                            sizes.append(size)
                        ink = solid(r)
                        if ink and ground:
                            ratio = contrast(ink, ground)
                            if ratio < 4.5:
                                poor.append(ratio)
                    if poor:
                        finding(issues, n, "contrast", f"{min(poor):.2f}:1  {content[:38]}",
                                "error" if min(poor) < 3 else "review")
                    if sizes and box[1] < height * .88:
                        count += 1
                        small += max(sizes) < 14
                if not (geom is not None and geom.find("./{*}noFill") is not None):
                    stack.append((box, fill))
            if small >= 5 and small * 3 >= count:
                finding(issues, n, "small-text", f"{small}/{count} boxes entirely below 14pt above footer")
            if count >= 35:
                finding(issues, n, "density", f"{count} text shapes above footer")
            for prev, other in enumerate(signatures, 1):
                matches = sum((signature & other).values())
                if matches >= 4 and matches >= .8 * max(sum(signature.values()), sum(other.values())):
                    finding(issues, n, "repeated-layout", f"Similar to slide {prev}: {matches} matching regions")
                    break
            signatures.append(signature)
            effects = root.findall(".//{*}cTn[@presetClass='entr']")
            first = root.find(".//{*}cTn[@nodeType='mainSeq']/{*}childTnLst/{*}par/{*}cTn/{*}stCondLst/{*}cond")
            if effects and first is not None and first.get("delay") == "indefinite" and any(
                    t.get("nodeType") == "afterEffect" for t in root.findall(".//{*}cTn")):
                finding(issues, n, "entry-wait", "Check for an initial hold in CreateVideo")
            arrows = tree.xpath("./*[local-name()='cxnSp']//*[local-name()='tailEnd' or local-name()='headEnd'][@type!='none']")
            if len(arrows) >= 2 and effects:
                finding(issues, n, "flow-order", "Check free connectors against delayed nodes in playback")
            if len(effects) >= 10 and all(t.get("nodeType") != "clickEffect" for t in effects):
                delays = [int(t.find("./{*}stCondLst/{*}cond").get("delay", "0"))
                          for t in effects if t.find("./{*}stCondLst/{*}cond") is not None and
                          t.find("./{*}stCondLst/{*}cond").get("delay", "0").isdigit()]
                if delays and max(delays)-min(delays) < 350:
                    finding(issues, n, "burst", f"{len(effects)} entrances within {max(delays)-min(delays)}ms")
            relpath = str(Path(fname).parent.as_posix()) + "/_rels/" + Path(fname).name + ".rels"
            if relpath in z.namelist():
                for rel in etree.fromstring(z.read(relpath)):
                    if rel.get("Type", "").endswith("/video"):
                        key = rel.get("Target")
                        if key in media_pages:
                            finding(issues, n, "repeat-video", f"Same media as slide {media_pages[key]}. Check pacing.")
                        media_pages[key] = n
    return issues


def measure_slide(slide, n, issues):
    """Measure the real PowerPoint text bounds in points, without altering the presentation."""
    boxes = []
    def inspect(shape):
        if shape.Type == 6:  # msoGroup
            for j in range(1, shape.GroupItems.Count + 1):
                inspect(shape.GroupItems.Item(j))
            return
        if not shape.HasTextFrame or not shape.TextFrame.HasText or shape.Rotation:
            return
        tr = shape.TextFrame.TextRange
        if not tr.Text.strip():
            return
        x, y, w, h = tr.BoundLeft, tr.BoundTop, tr.BoundWidth, tr.BoundHeight
        label = f"{shape.Name} {tr.Text[:24]}"
        if w > shape.Width + 3 or h > shape.Height + 3:
            finding(issues, n, "text-overflow", f"{label} text {w:.0f}x{h:.0f}pt in {shape.Width:.0f}x{shape.Height:.0f}pt",
                    "error" if w > shape.Width + 9 or h > shape.Height + 9 else "review")
        boxes.append((label, (x, y, x+w, y+h), w*h))
    for i in range(1, slide.Shapes.Count + 1):
        try:
            inspect(slide.Shapes(i))
        except Exception as exc:
            finding(issues, n, "measurement-unavailable", f"shape {i}: {str(exc)[:100]}")
    for (name, a, area), (other, b, other_area) in combinations(boxes, 2):
        dx, dy = intersection(a, b)
        if dx > 2 and dy > 2 and dx*dy > min(area, other_area) * .08:
            finding(issues, n, "text-intersection", f"{name} / {other} ({dx:.1f}x{dy:.1f}pt)")


def playback_sheets(video, directory, issues):
    """Sheet every 0.5 seconds, including the first hold after each scene change."""
    args = ["ffmpeg", "-v", "error", "-i", str(video), "-an", "-vf",
            "fps=2,scale=384:216:force_original_aspect_ratio=decrease,pad=384:216:(ow-iw)/2:(oh-ih)/2",
            "-pix_fmt", "rgb24", "-f", "rawvideo", "pipe:1"]
    last, run, start, frames, peak = None, 0, 0, 0, 0.
    with subprocess.Popen(args, stdout=subprocess.PIPE) as proc:
        while True:
            data = proc.stdout.read(384 * 216 * 3)
            if not data:
                break
            frame = Image.frombytes("RGB", (384, 216), data)
            if frames % 16 == 0:
                sheet = Image.new("RGB", (4*388, 4*238), "#171B21")
                draw = ImageDraw.Draw(sheet)
            x, y = (frames % 4) * 388, (frames // 4 % 4) * 238
            sheet.paste(frame, (x, y))
            draw.text((x+4, y+217), f"{frames/2:.1f} s", fill="white")
            mono = np.asarray(frame.convert("L"), dtype=np.float32)
            delta = float(np.abs(mono-last).mean()) if last is not None else 0.
            peak = max(peak, delta)
            if last is not None and delta < .20:
                run += 1
            else:
                if run >= 12:
                    finding(issues, None, "long-hold", f"Check {start/2:.1f}–{(frames-1)/2:.1f}s")
                run, start = 0, frames
            last = mono
            frames += 1
            if frames % 16 == 0:
                sheet.save(directory / f"playback_{(frames-1)//16+1:03}.jpg", quality=91)
        if proc.wait() or not frames:
            raise RuntimeError("Could not decode playback review frames")
    if frames % 16:
        sheet.save(directory / f"playback_{(frames-1)//16+1:03}.jpg", quality=91)
    if run >= 12:
        finding(issues, None, "long-hold", f"Check {start/2:.1f}–{(frames-1)/2:.1f}s")
    return (frames + 15) // 16, peak


def report(directory, issues, stage, sheets=0):
    path = directory / "visual_review.json"
    result = {"stage": stage, "playback_sheets": sheets, "visual_decision": "pending",
              "scope": "Solid text runs, text bounds, repeated geometry and timing risks. Inspect images, charts, tables, overlap, reading order and transition frames visually.",
              "findings": issues}
    path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    errors = [i for i in issues if i["level"] == "error"]
    for item in issues[:20]:
        print(f"[{item['level']}] slide {item['page']} {item['code']}: {item['detail']}")
    print(f"[AUDIT] {len(errors)} errors, {len(issues)-len(errors)} review flags. Visual decision pending: {path}")
    return 4 if errors else 0
