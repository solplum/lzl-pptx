"""Compile a declarative JSON deck spec into a native dynamic .pptx file."""

from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ooxml_motion as om  # noqa: E402
import slide_design as design  # noqa: E402

ALIGN_MAP = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
}

ANCHOR_MAP = {
    "top": MSO_ANCHOR.TOP,
    "middle": MSO_ANCHOR.MIDDLE,
    "bottom": MSO_ANCHOR.BOTTOM,
}

SUPPORTED_TRANSITIONS = frozenset({"morph", "push", "fade", "split", "circle"})


def resolve_color(val: str | None, palette: dict[str, str], default: RGBColor) -> RGBColor:
    if not val:
        return default
    if val in palette:
        return om.hex_to_rgb(palette[val])
    return om.hex_to_rgb(val)


def resolve_font(val: str | None, fonts: dict[str, str], default_key: str = "body") -> str:
    if not val:
        return fonts.get(default_key, "微软雅黑")
    return fonts.get(val, val)


def resolve_image(
    src_path: str | Path,
    opt_cache_dir: Path | None,
    keep_alpha: bool = False,
) -> Path:
    src = Path(src_path)
    if opt_cache_dir is None:
        return src
    st = src.stat()
    sig = f"{src.resolve()}|{keep_alpha}|{st.st_size}|{st.st_mtime_ns}"
    tag = hashlib.sha1(sig.encode()).hexdigest()[:10]
    ext = ".png" if keep_alpha else ".jpg"
    dst = opt_cache_dir / f"{src.stem}_{tag}{ext}"
    if not dst.exists():
        dst = om.optimize_image_1080p(src, dst, keep_alpha=keep_alpha)
    return dst


def build_from_spec(spec_path: Path, out_pptx: Path) -> Path:
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    palette, fonts, surface = design.theme(spec)

    bg_default = resolve_color(palette.get("bg"), palette, om.hex_to_rgb("#E6D5BA"))
    ink_default = resolve_color(palette.get("ink"), palette, om.hex_to_rgb("#1E2420"))
    muted_default = resolve_color(palette.get("muted"), palette, om.hex_to_rgb("#4E564E"))
    card_default = resolve_color(palette.get("card"), palette, om.hex_to_rgb("#F6F0E3"))
    border_default = resolve_color(palette.get("border"), palette, om.hex_to_rgb("#C2B297"))
    track_default = resolve_color(palette.get("track"), palette, om.hex_to_rgb("#D3C3A8"))
    accent_default = resolve_color(palette.get("accent"), palette, om.hex_to_rgb("#B83B2A"))

    opt_dir = out_pptx.parent / "_opt_1080p_cache" if spec.get("auto_optimize_1080p", True) else None

    slide_w = float(spec.get("width_in", 13.333))
    slide_h = float(spec.get("height_in", 7.5))

    prs = Presentation()
    prs.slide_width = Inches(slide_w)
    prs.slide_height = Inches(slide_h)
    blank = prs.slide_layouts[6]

    slides_cfg = spec.get("slides", [])
    total_slides = len(slides_cfg)
    if not total_slides or slide_w <= 0 or slide_h <= 0:
        raise ValueError("Deck requires slides and a positive canvas")

    previous = {}
    for s_idx, s_cfg in enumerate(slides_cfg, start=1):
        s_cfg = design.compose(s_cfg, slide_w, slide_h, palette)
        slide = prs.slides.add_slide(blank)
        s_bg = resolve_color(s_cfg.get("bg"), palette, bg_default)
        om.set_slide_bg(slide, s_bg)

        # 1. Slide transition (fail-fast on unknown type)
        tr = s_cfg.get("transition")
        if tr:
            ttype = tr.get("type", "morph")
            if ttype not in SUPPORTED_TRANSITIONS:
                raise ValueError(f"Slide {s_idx}: unsupported transition.type={ttype!r}")
            dur = int(tr.get("duration_ms", 1100))
            if ttype == "morph":
                option = tr.get("option", "byObject")
                if design.morph_matches(previous, s_cfg, option) or (option == "byObject" and tr.get("auto_match")):
                    om.add_morph_transition(slide, duration_ms=dur, option=option)
                else:
                    print(f"[WARN] Slide {s_idx}: unmatched {option} Morph, using fade", file=sys.stderr)
                    om.add_fade_transition(slide, duration_ms=min(dur, 420))
            elif ttype == "push":
                om.add_push_transition(slide, duration_ms=dur, direction=tr.get("direction", "l"))
            elif ttype == "fade":
                om.add_fade_transition(slide, duration_ms=dur)
            elif ttype == "split":
                om.add_split_transition(
                    slide,
                    duration_ms=dur,
                    orient=tr.get("orient", "vert"),
                    direction=tr.get("direction", "out"),
                )
            elif ttype == "circle":
                om.add_circle_transition(slide, duration_ms=dur)

        previous = s_cfg
        # 2. Optional video background
        video_spid = None
        loop_video = True
        v_cfg = s_cfg.get("video_bg")
        if v_cfg:
            mov = slide.shapes.add_movie(
                str(v_cfg["path"]),
                Inches(float(v_cfg.get("left", 0.0))),
                Inches(float(v_cfg.get("top", 0.0))),
                Inches(float(v_cfg.get("width", slide_w))),
                Inches(float(v_cfg.get("height", slide_h))),
                poster_frame_image=str(v_cfg["poster"]),
                mime_type="video/mp4",
            )
            if v_cfg.get("name"):
                om.set_shape_name(mov, v_cfg["name"])
            video_spid = mov.shape_id
            loop_video = bool(v_cfg.get("loop", True))

        anim_items: list[dict] = []
        id_to_spid: dict[str, int] = {}

        def _make_anim_entry(spid: int, anim: dict) -> dict:
            entry = {
                "spid": spid,
                "kind": anim.get("kind", "fade_float"),
                "delay_ms": int(anim.get("delay_ms", 0)),
                "dur_ms": int(anim.get("dur_ms", 550)),
                "trigger": anim.get("trigger", "auto"),
            }
            for extra in ("dx", "dy", "scale", "focus_x", "focus_y", "cx", "cy"):
                if extra in anim:
                    entry[extra] = anim[extra]
            return entry

        def register_anim(shp, elem_cfg: dict) -> None:
            if elem_cfg.get("id"):
                if str(elem_cfg["id"]) in id_to_spid:
                    raise ValueError(f"Slide {s_idx}: duplicate element id {elem_cfg['id']!r}")
                id_to_spid[str(elem_cfg["id"])] = shp.shape_id
            anim = elem_cfg.get("anim")
            if anim:
                anim_items.append(_make_anim_entry(shp.shape_id, anim))

        # 3. Back-to-front image layers
        for l_cfg in s_cfg.get("layers", []):
            lw = float(l_cfg.get("width", slide_w))
            lh = float(l_cfg.get("height", slide_h))
            is_alpha = bool(l_cfg.get("alpha", False))
            if v_cfg is not None and (not is_alpha) and lw >= slide_w * 0.85 and lh >= slide_h * 0.85:
                raise ValueError(
                    f"Slide {s_idx}: opaque full-bleed layer {l_cfg.get('name') or l_cfg.get('path')!r} "
                    "cannot be stacked on top of video_bg (it hides the video)."
                )
            img_path = resolve_image(l_cfg["path"], opt_dir, keep_alpha=is_alpha)
            pic = design.add_picture(slide, img_path, l_cfg, lw, lh)
            if l_cfg.get("name"):
                om.set_shape_name(pic, l_cfg["name"])
            register_anim(pic, l_cfg)

        # 4. Foreground native editable elements
        for el in s_cfg.get("elements", []):
            etype = el["type"]
            if etype == "rect":
                fill_c = None if el.get("fill") is None else resolve_color(el.get("fill"), palette, card_default)
                bdr_c = None if el.get("border") is None else resolve_color(el.get("border"), palette, border_default)
                shp = om.add_rect(
                    slide,
                    float(el["left"]),
                    float(el["top"]),
                    float(el["width"]),
                    float(el["height"]),
                    fill_color=fill_c,
                    border_color=bdr_c,
                    border_pt=float(el.get("border_pt", 1.0)),
                    rounded=bool(el.get("rounded", False)),
                    radius=float(el.get("radius", 0.06)),
                    transparency=el.get("transparency"),
                    name=el.get("name"),
                )
                if el.get("text"):
                    tf = shp.text_frame
                    tf.auto_size = MSO_AUTO_SIZE.NONE
                    tf.vertical_anchor = ANCHOR_MAP.get(el.get("anchor", "middle"), MSO_ANCHOR.MIDDLE)
                    tf.margin_left = Inches(float(el.get("pad_x", 0.18)))
                    tf.margin_right = Inches(float(el.get("pad_x", 0.18)))
                    p = tf.paragraphs[0]
                    p.alignment = ALIGN_MAP.get(el.get("align", "left"), PP_ALIGN.LEFT)
                    om.style_run(
                        p.add_run(),
                        el["text"],
                        float(el.get("size", 12)),
                        resolve_color(el.get("color"), palette, ink_default),
                        bold=bool(el.get("bold", False)),
                        font_name=resolve_font(el.get("font"), fonts, "body"),
                    )
                register_anim(shp, el)

            elif etype in ("textbox", "vertical_textbox"):
                lines = []
                default_line_font = fonts["display"] if etype == "vertical_textbox" else fonts["body"]
                for ln in el.get("lines", []):
                    lines.append(
                        {
                            "text": ln["text"],
                            "size": float(ln.get("size", 15)),
                            "color": resolve_color(ln.get("color"), palette, ink_default),
                            "bold": bool(ln.get("bold", False)),
                            "font": resolve_font(ln.get("font"), fonts, "display" if etype == "vertical_textbox" else "body"),
                            "align": ALIGN_MAP.get(ln.get("align", el.get("align", "left")), PP_ALIGN.LEFT),
                            **({"space_after": ln["space_after"]} if "space_after" in ln else {}),
                            **({"line_spacing": ln["line_spacing"]} if "line_spacing" in ln else {}),
                        }
                    )
                if etype == "vertical_textbox":
                    tb = om.add_vertical_textbox(
                        slide,
                        float(el["left"]),
                        float(el["top"]),
                        float(el["width"]),
                        float(el["height"]),
                        lines=lines,
                        anchor=ANCHOR_MAP.get(el.get("anchor", "top"), MSO_ANCHOR.TOP),
                        default_font=default_line_font,
                        default_color=ink_default,
                        name=el.get("name"),
                    )
                else:
                    tb = om.add_textbox(
                        slide,
                        float(el["left"]),
                        float(el["top"]),
                        float(el["width"]),
                        float(el["height"]),
                        lines=lines,
                        align=ALIGN_MAP.get(el.get("align", "left"), PP_ALIGN.LEFT),
                        anchor=ANCHOR_MAP.get(el.get("anchor", "top"), MSO_ANCHOR.TOP),
                        default_font=default_line_font,
                        default_color=ink_default,
                        name=el.get("name"),
                    )
                register_anim(tb, el)

            elif etype == "seal":
                seal = om.add_seal_badge(
                    slide,
                    float(el["left"]),
                    float(el["top"]),
                    text=el.get("text", "青绿"),
                    size=float(el.get("size", 0.50)),
                    fill_color=resolve_color(el.get("fill"), palette, accent_default),
                    font_name=resolve_font(el.get("font"), fonts, "display"),
                    name=el.get("name", "!!seal"),
                )
                register_anim(seal, el)

            elif etype in ("chart", "table"):
                from native_data import add_native_data
                register_anim(add_native_data(slide, el, palette, fonts), el)

            elif etype == "process":
                anim_items.extend(design.add_process(slide, el, palette, fonts))

            elif etype == "card":
                bdr_cfg = el.get("border", "border" if surface.get("card_border", False) else None)
                bdr_c = None if bdr_cfg is None else resolve_color(bdr_cfg, palette, border_default)
                card_fill = resolve_color(el.get("fill"), palette, card_default)
                heading = design.readable(str(accent_default), str(card_fill), str(ink_default))
                radius = float(el.get("radius", surface.get("corner_radius", 0.03)))
                card = om.add_rect(
                    slide,
                    float(el["left"]),
                    float(el["top"]),
                    float(el["width"]),
                    float(el["height"]),
                    fill_color=card_fill,
                    border_color=bdr_c,
                    border_pt=float(el.get("border_pt", 1.0)),
                    rounded=radius > 0,
                    radius=radius,
                    transparency=el.get("transparency", surface.get("card_transparency")),
                    name=el.get("name"),
                )
                tf = card.text_frame
                tf.word_wrap = True
                tf.auto_size = MSO_AUTO_SIZE.NONE
                tf.vertical_anchor = MSO_ANCHOR.TOP
                tf.margin_left = tf.margin_right = Inches(float(el.get("pad_x", 0.24)))
                tf.margin_top = Inches(float(el.get("pad_y", 0.24)))
                p0 = tf.paragraphs[0]
                p0.space_after = Pt(8)
                om.style_run(
                    p0.add_run(),
                    el.get("title", ""),
                    float(el.get("title_size", 19)),
                    resolve_color(el.get("title_color"), palette, om.hex_to_rgb(heading)),
                    bold=True,
                    font_name=resolve_font(el.get("title_font"), fonts, "display"),
                )
                bullets = el.get("bullets", [])
                for b_idx, b_text in enumerate(bullets):
                    pb = tf.add_paragraph()
                    pb.space_after = Pt(6 if b_idx < len(bullets) - 1 else 0)
                    pb.line_spacing = 1.25
                    om.style_run(
                        pb.add_run(),
                        f"•  {b_text}",
                        float(el.get("body_size", 16)),
                        ink_default,
                        font_name=fonts["body"],
                    )
                register_anim(card, el)

            elif etype == "kpi_bar":
                lx, ty, total_w = float(el["left"]), float(el["top"]), float(el["width"])
                bar_ratio = max(0.0, min(1.0, float(el.get("ratio", 1.0))))
                bar_col = resolve_color(el.get("color"), palette, accent_default)
                delay = int(el.get("delay_ms", 200))
                lbl_tb = om.add_textbox(
                    slide,
                    lx,
                    ty,
                    total_w * 0.66,
                    0.36,
                    [{"text": el["label"], "size": 14, "color": ink_default, "bold": True, "font": fonts["body"]}],
                )
                val_tb = om.add_textbox(
                    slide,
                    lx + total_w * 0.68,
                    ty - 0.04,
                    total_w * 0.32,
                    0.40,
                    [
                        {
                            "text": el["value"],
                            "size": 16,
                            "color": bar_col,
                            "bold": True,
                            "font": resolve_font(el.get("value_font"), fonts, "body"),
                            "align": PP_ALIGN.RIGHT,
                        }
                    ],
                )
                om.add_rect(slide, lx, ty + 0.44, total_w, 0.14, track_default, rounded=True, radius=0.45)
                anim_items.append({"spid": lbl_tb.shape_id, "kind": "fade_float", "delay_ms": max(0, delay - 60), "dur_ms": 420})
                anim_items.append({"spid": val_tb.shape_id, "kind": "fade_float", "delay_ms": max(0, delay - 60), "dur_ms": 420})
                if bar_ratio > 0.0:
                    fill_w = total_w * bar_ratio
                    fill_bar = om.add_rect(
                        slide, lx, ty + 0.44, fill_w, 0.14, bar_col, rounded=True, radius=0.45
                    )
                    anim_items.append({"spid": fill_bar.shape_id, "kind": "wipe_right", "delay_ms": delay, "dur_ms": 650})

            else:
                raise ValueError(f"Unsupported element type: {etype!r}")

        if s_cfg.get("page_pill", False):
            om.add_page_pill(
                slide,
                f"{s_idx:02d} / {total_slides:02d}",
                fill_color=card_default,
                border_color=border_default,
                text_color=ink_default,
                font_name=fonts["mono"],
                slide_width_in=slide_w,
                slide_height_in=slide_h,
            )

        # Optional timeline block (resolves target IDs -> spids)
        tl_cfg = s_cfg.get("timeline")
        timeline = None
        if tl_cfg is not None:
            def _resolve_tl_item(raw: dict) -> dict:
                tgt = raw.get("target")
                if tgt is not None:
                    if str(tgt) not in id_to_spid:
                        raise ValueError(f"Slide {s_idx}: timeline target id={tgt!r} not found")
                    spid = id_to_spid[str(tgt)]
                else:
                    spid = int(raw["spid"])
                return _make_anim_entry(spid, raw)

            on_entry = [it for it in anim_items if it.get("trigger", "auto") != "click"]
            on_entry.extend(_resolve_tl_item(x) for x in tl_cfg.get("on_entry", []))
            on_click = [[it] for it in anim_items if it.get("trigger") == "click"]
            for grp in tl_cfg.get("on_click", []):
                grp_list = grp if isinstance(grp, list) else [grp]
                on_click.append([_resolve_tl_item(x) for x in grp_list])
            timeline = {"on_entry": on_entry, "on_click": on_click}

        if timeline is not None or video_spid is not None or anim_items:
            om.apply_slide_timing(
                slide,
                video_spid=video_spid,
                loop_video=loop_video,
                anim_items=None if timeline is not None else anim_items,
                timeline=timeline,
            )

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    size_mb = out_pptx.stat().st_size / (1024 * 1024)
    print(f"[OK] Built {out_pptx} ({size_mb:.2f} MB)")
    if size_mb > 20.0:
        raise RuntimeError(f"Output {size_mb:.2f} MB exceeds 20 MB WeChat single-file delivery cap!")
    if size_mb > 15.0:
        print(f"[WARN] File size {size_mb:.2f} MB exceeds 15 MB target budget", file=sys.stderr)
    return out_pptx


def main() -> int:
    if len(sys.argv) != 3:
        print("Usage: python build_from_spec.py <spec.json> <output.pptx>", file=sys.stderr)
        return 2
    build_from_spec(Path(sys.argv[1]), Path(sys.argv[2]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
