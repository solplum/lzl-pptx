"""OOXML motion, transition, media, and safe typography primitives for lzl-pptx."""

from __future__ import annotations

import json
import subprocess
import tempfile
from pathlib import Path

import numpy as np
from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.util import Inches, Pt

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

SUPPORTED_ANIM_KINDS = frozenset(
    {
        "fade",
        "fade_float",
        "drift_in",
        "wipe_right",
        "wipe_left",
        "wipe_down",
        "wipe_up",
        "slow_zoom",
        "focus_pulse",
        "fade_out",
    }
)


def hex_to_rgb(hex_str: str) -> RGBColor:
    """Convert '#RRGGBB' or 'RRGGBB' into a python-pptx RGBColor."""
    s = hex_str.strip().lstrip("#")
    if len(s) != 6:
        raise ValueError(f"Expected 6-digit hex color, got {hex_str!r}")
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def sample_ground_color(
    img_path: str | Path,
    region: tuple[float, float, float, float] = (0.05, 0.10, 0.30, 0.50),
) -> RGBColor:
    """Sample median RGB from a calm negative-space region (x0, y0, x1, y1 in 0..1)."""
    with Image.open(img_path) as im:
        arr = np.array(im.convert("RGB"))
    h, w, _ = arr.shape
    x0, y0, x1, y1 = region
    patch = arr[int(h * y0) : int(h * y1), int(w * x0) : int(w * x1)]
    if patch.size == 0:
        raise ValueError(f"Empty sample region {region!r} for image {img_path}")
    med = np.median(patch.reshape(-1, 3), axis=0).astype(int)
    return RGBColor(int(med[0]), int(med[1]), int(med[2]))


def set_shape_name(shape, name: str) -> None:
    """Set cNvPr/@name on a shape so PowerPoint & WPS Morph match by !!name."""
    cNvPr = shape._element.xpath(".//*[local-name()='cNvPr']")
    if cNvPr:
        cNvPr[0].set("name", name)


def collect_slide_spids(slide) -> set[int]:
    """Return every shape id (including nested/group shapes) present on a slide."""
    spids: set[int] = set()
    for val in slide.element.xpath(".//*[local-name()='cNvPr']/@id"):
        try:
            spids.add(int(val))
        except ValueError:
            continue
    return spids


def _insert_transition(slide, frag) -> None:
    """Remove existing transition nodes cleanly and insert strictly before <p:timing> or <p:extLst>."""
    sld = slide.element
    for old in sld.findall(f"{{{NS_P}}}transition"):
        sld.remove(old)
    for old in sld.findall(f"{{{NS_MC}}}AlternateContent"):
        if old.xpath(".//*[local-name()='transition']"):
            sld.remove(old)

    insert_before = None
    for tag in (f"{{{NS_P}}}timing", f"{{{NS_P}}}extLst"):
        node = sld.find(tag)
        if node is not None:
            insert_before = node
            break
    if insert_before is not None:
        sld.insert(list(sld).index(insert_before), frag)
    else:
        sld.append(frag)


def add_morph_transition(slide, duration_ms: int = 1100, option: str = "byObject") -> None:
    """Insert Morph transition (byObject | byChar | byWord) with Fade fallback."""
    if int(duration_ms) < 0:
        raise ValueError(f"duration_ms must be >= 0, got {duration_ms}")
    if option not in ("byObject", "byChar", "byWord"):
        raise ValueError(f"Unsupported morph option: {option!r}")
    morph_xml = f"""
    <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
      <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
        <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                      xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                      spd="med" p14:dur="{int(duration_ms)}">
          <p159:morph option="{option}"/>
        </p:transition>
      </mc:Choice>
      <mc:Fallback>
        <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med">
          <p:fade/>
        </p:transition>
      </mc:Fallback>
    </mc:AlternateContent>
    """
    _insert_transition(slide, parse_xml(morph_xml))


def add_push_transition(slide, duration_ms: int = 800, direction: str = "l") -> None:
    """Insert Push transition (direction: l | r | u | d) before <p:timing> or <p:extLst>."""
    if int(duration_ms) < 0:
        raise ValueError(f"duration_ms must be >= 0, got {duration_ms}")
    if direction not in ("l", "r", "u", "d"):
        raise ValueError(f"Unsupported push direction: {direction!r}")
    push_xml = f"""
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                  spd="med" p14:dur="{int(duration_ms)}">
      <p:push dir="{direction}"/>
    </p:transition>
    """
    _insert_transition(slide, parse_xml(push_xml))


def add_fade_transition(slide, duration_ms: int = 700) -> None:
    """Insert Fade transition before <p:timing> or <p:extLst>."""
    if int(duration_ms) < 0:
        raise ValueError(f"duration_ms must be >= 0, got {duration_ms}")
    fade_xml = f"""
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                  spd="med" p14:dur="{int(duration_ms)}">
      <p:fade/>
    </p:transition>
    """
    _insert_transition(slide, parse_xml(fade_xml))


def add_split_transition(
    slide,
    duration_ms: int = 850,
    orient: str = "vert",
    direction: str = "out",
) -> None:
    """Insert Split scroll-unroll transition (orient: horz|vert, direction: in|out)."""
    if int(duration_ms) < 0:
        raise ValueError(f"duration_ms must be >= 0, got {duration_ms}")
    if orient not in ("horz", "vert"):
        raise ValueError(f"Unsupported split orient: {orient!r}")
    if direction not in ("in", "out"):
        raise ValueError(f"Unsupported split direction: {direction!r}")
    split_xml = f"""
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                  spd="med" p14:dur="{int(duration_ms)}">
      <p:split orient="{orient}" dir="{direction}"/>
    </p:transition>
    """
    _insert_transition(slide, parse_xml(split_xml))


def add_circle_transition(slide, duration_ms: int = 850) -> None:
    """Insert native OOXML <p:circle/> transition (safe cross-engine radial reveal)."""
    if int(duration_ms) < 0:
        raise ValueError(f"duration_ms must be >= 0, got {duration_ms}")
    circle_xml = f"""
    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                  xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                  spd="med" p14:dur="{int(duration_ms)}">
      <p:circle/>
    </p:transition>
    """
    _insert_transition(slide, parse_xml(circle_xml))


def _fmt_ppt_expr(axis: str, offset: float) -> str:
    if abs(offset) < 1e-7:
        return f"#{axis}"
    sign = "+" if offset > 0 else "-"
    return f"#{axis}{sign}{abs(offset):.5f}".rstrip("0").rstrip(".")


def apply_slide_timing(
    slide,
    video_spid: int | None = None,
    loop_video: bool = True,
    anim_items: list[dict] | None = None,
    timeline: dict | None = None,
) -> None:
    """Build schema-valid <p:timing> with strictly unique cTn/@id values.

    Supports both flat `anim_items` (trigger: "auto" | "click") and grouped
    `timeline={"on_entry": [...], "on_click": [[...], ...]}`.

    Allowed kinds:
      entr: fade, fade_float, drift_in, wipe_right, wipe_left, wipe_down, wipe_up
      emph: slow_zoom, focus_pulse
      exit: fade_out
    """
    sld = slide.element
    valid_spids = collect_slide_spids(slide)
    if video_spid is not None and int(video_spid) not in valid_spids:
        raise ValueError(f"video_spid={video_spid} does not exist on slide")

    for old_timing in sld.findall(f"{{{NS_P}}}timing"):
        sld.remove(old_timing)

    next_id = 1

    def alloc_id() -> int:
        nonlocal next_id
        val = next_id
        next_id += 1
        return val

    def validate_item(item: dict) -> dict:
        spid = int(item["spid"])
        if spid not in valid_spids:
            raise ValueError(f"Animation target spid={spid} does not exist on slide")
        kind = item.get("kind", "fade_float")
        if kind not in SUPPORTED_ANIM_KINDS:
            raise ValueError(f"Unsupported animation kind: {kind!r}")
        delay_ms = int(item.get("delay_ms", 0))
        dur_ms = int(item.get("dur_ms", 550))
        if delay_ms < 0 or dur_ms < 0:
            raise ValueError(f"Negative timing not allowed: delay_ms={delay_ms}, dur_ms={dur_ms}")
        return {**item, "spid": spid, "kind": kind, "delay_ms": delay_ms, "dur_ms": dur_ms}

    def build_effect_par(raw_item: dict, node_type: str) -> str:
        item = validate_item(raw_item)
        spid = item["spid"]
        kind = item["kind"]
        delay_ms = item["delay_ms"]
        dur_ms = item["dur_ms"]
        par_id = alloc_id()

        # Emphasis family
        if kind in ("slow_zoom", "focus_pulse"):
            scale = float(item.get("scale", 1.045 if kind == "slow_zoom" else 1.03))
            if scale <= 0.1 or scale > 3.0:
                raise ValueError(f"Invalid scale {scale!r} for {kind}")
            scale_pct = int(round(scale * 100000))
            anim_scale_id = alloc_id()

            if kind == "focus_pulse":
                half_dur = max(150, dur_ms // 2)
                c_tn_attrs = f'id="{anim_scale_id}" dur="{half_dur}" autoRev="1" accel="20000" decel="20000" fill="hold"'
                drift_xml = ""
            else:
                c_tn_attrs = f'id="{anim_scale_id}" dur="{dur_ms}" decel="30000" fill="hold"'
                drift_xml = ""
                if all(k in item for k in ("focus_x", "focus_y", "cx", "cy")):
                    dx = (1.0 - scale) * (float(item["focus_x"]) - float(item["cx"]))
                    dy = (1.0 - scale) * (float(item["focus_y"]) - float(item["cy"]))
                    for axis, delta in (("ppt_x", dx), ("ppt_y", dy)):
                        if abs(delta) >= 1e-4:
                            mid = alloc_id()
                            drift_xml += f"""
                            <p:anim calcmode="lin" valueType="num">
                              <p:cBhvr additive="base">
                                <p:cTn id="{mid}" dur="{dur_ms}" decel="30000" fill="hold"/>
                                <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                                <p:attrNameLst><p:attrName>{axis}</p:attrName></p:attrNameLst>
                              </p:cBhvr>
                              <p:tavLst>
                                <p:tav tm="0"><p:val><p:strVal val="#{axis}"/></p:val></p:tav>
                                <p:tav tm="100000"><p:val><p:strVal val="{_fmt_ppt_expr(axis, delta)}"/></p:val></p:tav>
                              </p:tavLst>
                            </p:anim>
                            """

            return f"""
            <p:par>
              <p:cTn id="{par_id}" presetID="6" presetClass="emph" presetSubtype="0"
                     fill="hold" nodeType="{node_type}">
                <p:stCondLst><p:cond delay="{delay_ms}"/></p:stCondLst>
                <p:childTnLst>
                  <p:animScale>
                    <p:cBhvr>
                      <p:cTn {c_tn_attrs}/>
                      <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                    </p:cBhvr>
                    <p:from x="100000" y="100000"/>
                    <p:to x="{scale_pct}" y="{scale_pct}"/>
                  </p:animScale>
                  {drift_xml}
                </p:childTnLst>
              </p:cTn>
            </p:par>
            """

        # Exit family
        if kind == "fade_out":
            eff_id = alloc_id()
            set_id = alloc_id()
            return f"""
            <p:par>
              <p:cTn id="{par_id}" presetID="10" presetClass="exit" presetSubtype="0"
                     fill="hold" nodeType="{node_type}">
                <p:stCondLst><p:cond delay="{delay_ms}"/></p:stCondLst>
                <p:childTnLst>
                  <p:animEffect transition="out" filter="fade">
                    <p:cBhvr>
                      <p:cTn id="{eff_id}" dur="{dur_ms}" fill="hold"/>
                      <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                    </p:cBhvr>
                  </p:animEffect>
                  <p:set>
                    <p:cBhvr>
                      <p:cTn id="{set_id}" dur="1" fill="hold">
                        <p:stCondLst><p:cond delay="{dur_ms}"/></p:stCondLst>
                      </p:cTn>
                      <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                      <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                    </p:cBhvr>
                    <p:to><p:strVal val="hidden"/></p:to>
                  </p:set>
                </p:childTnLst>
              </p:cTn>
            </p:par>
            """

        # Entrance family
        set_id = alloc_id()
        eff_id = alloc_id()

        # Empirically verified in PowerPoint COM (`s4_045.png` / `s4_048.png`):
        # DX Wipe filter specifies the origin edge: wipe(left) grows left -> right,
        # wipe(right) grows right -> left.
        if kind == "wipe_right":
            preset_id, subtype, filt = 22, 8, "wipe(left)"
        elif kind == "wipe_left":
            preset_id, subtype, filt = 22, 2, "wipe(right)"
        elif kind == "wipe_down":
            preset_id, subtype, filt = 22, 1, "wipe(down)"
        elif kind == "wipe_up":
            preset_id, subtype, filt = 22, 4, "wipe(up)"
        else:
            preset_id, subtype, filt = 10, 0, "fade"

        motion_xml = ""
        if kind in ("fade_float", "drift_in"):
            dx = float(item.get("dx", 0.0))
            dy = float(item.get("dy", 0.022 if kind == "fade_float" else 0.0))
            if kind == "drift_in" and abs(dx) < 1e-7 and abs(dy) < 1e-7:
                dy = 0.022
            for axis, delta in (("ppt_x", dx), ("ppt_y", dy)):
                if abs(delta) >= 1e-6:
                    anim_id = alloc_id()
                    motion_xml += f"""
                    <p:anim calcmode="lin" valueType="num">
                      <p:cBhvr additive="base">
                        <p:cTn id="{anim_id}" dur="{dur_ms}" decel="60000" fill="hold"/>
                        <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                        <p:attrNameLst><p:attrName>{axis}</p:attrName></p:attrNameLst>
                      </p:cBhvr>
                      <p:tavLst>
                        <p:tav tm="0"><p:val><p:strVal val="{_fmt_ppt_expr(axis, delta)}"/></p:val></p:tav>
                        <p:tav tm="100000"><p:val><p:strVal val="#{axis}"/></p:val></p:tav>
                      </p:tavLst>
                    </p:anim>
                    """

        return f"""
        <p:par>
          <p:cTn id="{par_id}" presetID="{preset_id}" presetClass="entr" presetSubtype="{subtype}"
                 fill="hold" nodeType="{node_type}">
            <p:stCondLst><p:cond delay="{delay_ms}"/></p:stCondLst>
            <p:childTnLst>
              <p:set>
                <p:cBhvr>
                  <p:cTn id="{set_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                  <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                  <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                </p:cBhvr>
                <p:to><p:strVal val="visible"/></p:to>
              </p:set>
              <p:animEffect transition="in" filter="{filt}">
                <p:cBhvr>
                  <p:cTn id="{eff_id}" dur="{dur_ms}" fill="hold"/>
                  <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                </p:cBhvr>
              </p:animEffect>
              {motion_xml}
            </p:childTnLst>
          </p:cTn>
        </p:par>
        """

    root_id = alloc_id()
    main_seq_id = alloc_id()

    if timeline is not None:
        on_entry_items = list(timeline.get("on_entry", []))
        raw_clicks = list(timeline.get("on_click", []))
        click_groups: list[list[dict]] = [
            grp if isinstance(grp, list) else [grp]
            for grp in raw_clicks
            if grp
        ]
    else:
        items = anim_items or []
        on_entry_items = [it for it in items if it.get("trigger", "auto") != "click"]
        click_groups = [[it] for it in items if it.get("trigger") == "click"]

    seq_children_xml: list[str] = []

    if video_spid is not None or on_entry_items:
        click_par_id = alloc_id()
        group_par_id = alloc_id()
        inner_pars_xml: list[str] = []
        if video_spid is not None:
            vpar_id = alloc_id()
            vcmd_id = alloc_id()
            inner_pars_xml.append(
                f"""
                <p:par>
                  <p:cTn id="{vpar_id}" presetID="1" presetClass="mediacall" presetSubtype="0"
                         fill="hold" nodeType="afterEffect">
                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                    <p:childTnLst>
                      <p:cmd type="call" cmd="playFrom(0.0)">
                        <p:cBhvr>
                          <p:cTn id="{vcmd_id}" dur="1" fill="hold"/>
                          <p:tgtEl><p:spTgt spid="{video_spid}"/></p:tgtEl>
                        </p:cBhvr>
                      </p:cmd>
                    </p:childTnLst>
                  </p:cTn>
                </p:par>
                """
            )
        for idx, item in enumerate(on_entry_items):
            node_type = "afterEffect" if (video_spid is None and idx == 0) else "withEffect"
            inner_pars_xml.append(build_effect_par(item, node_type))

        seq_children_xml.append(
            f"""
            <p:par>
              <p:cTn id="{click_par_id}" fill="hold">
                <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="{group_par_id}" fill="hold">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>
                        {''.join(inner_pars_xml)}
                      </p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:par>
            """
        )

    for grp in click_groups:
        cpar_id = alloc_id()
        cgroup_id = alloc_id()
        effs_xml = "".join(
            build_effect_par(it, "clickEffect" if idx == 0 else "withEffect")
            for idx, it in enumerate(grp)
        )
        seq_children_xml.append(
            f"""
            <p:par>
              <p:cTn id="{cpar_id}" fill="hold">
                <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                <p:childTnLst>
                  <p:par>
                    <p:cTn id="{cgroup_id}" fill="hold">
                      <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                      <p:childTnLst>{effs_xml}</p:childTnLst>
                    </p:cTn>
                  </p:par>
                </p:childTnLst>
              </p:cTn>
            </p:par>
            """
        )

    video_node_xml = ""
    if video_spid is not None:
        vnode_id = alloc_id()
        repeat_attr = ' repeatCount="indefinite"' if loop_video else ""
        video_node_xml = f"""
        <p:video>
          <p:cMediaNode vol="0" showWhenStopped="1">
            <p:cTn id="{vnode_id}" fill="hold" display="0"{repeat_attr}>
              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
            </p:cTn>
            <p:tgtEl><p:spTgt spid="{video_spid}"/></p:tgtEl>
          </p:cMediaNode>
        </p:video>
        """

    timing_xml = f"""
    <p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
      <p:tnLst>
        <p:par>
          <p:cTn id="{root_id}" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="{main_seq_id}" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst>
                    {''.join(seq_children_xml)}
                  </p:childTnLst>
                </p:cTn>
                <p:prevCondLst>
                  <p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                </p:prevCondLst>
                <p:nextCondLst>
                  <p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>
                </p:nextCondLst>
              </p:seq>
              {video_node_xml}
            </p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
    </p:timing>
    """
    timing_el = parse_xml(timing_xml)
    ext_lst = sld.find(f"{{{NS_P}}}extLst")
    if ext_lst is not None:
        sld.insert(list(sld).index(ext_lst), timing_el)
    else:
        sld.append(timing_el)


def optimize_image_1080p(
    src_path: str | Path,
    dst_path: str | Path,
    max_size: tuple[int, int] = (1920, 1080),
    keep_alpha: bool = False,
    jpeg_quality: int = 89,
) -> Path:
    """Resize image cleanly to <= 1920x1080 via LANCZOS; ensure output extension matches encoding."""
    src = Path(src_path)
    dst = Path(dst_path)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(src) as im:
        has_alpha = im.mode in ("RGBA", "LA") or ("transparency" in im.info)
        use_png = bool(keep_alpha or has_alpha)
        expected_ext = ".png" if use_png else ".jpg"
        if dst.suffix.lower() not in (".png", ".jpg", ".jpeg"):
            dst = dst.with_suffix(expected_ext)
        elif use_png and dst.suffix.lower() != ".png":
            dst = dst.with_suffix(".png")
        elif (not use_png) and dst.suffix.lower() not in (".jpg", ".jpeg"):
            dst = dst.with_suffix(".jpg")

        if use_png:
            out_im = im.convert("RGBA")
            out_im.thumbnail(max_size, Image.Resampling.LANCZOS)
            out_im.save(dst, "PNG", optimize=True)
        else:
            out_im = im.convert("RGB")
            out_im.thumbnail(max_size, Image.Resampling.LANCZOS)
            out_im.save(dst, "JPEG", quality=jpeg_quality, optimize=True)
    return dst


def crop_alpha_with_bbox(
    src_png: str | Path,
    dst_png: str | Path,
    pad_px: int = 4,
    alpha_threshold: int = 6,
) -> tuple[Path, tuple[float, float, float, float]]:
    """Trim empty alpha margins around an RGBA layer; return (dst_path, (x, y, w, h) normalized)."""
    src = Path(src_png)
    dst = Path(dst_png)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with Image.open(src) as im:
        rgba = im.convert("RGBA")
        w, h = rgba.size
        alpha = np.array(rgba.getchannel("A"))
        ys, xs = np.where(alpha > alpha_threshold)
        if xs.size == 0 or ys.size == 0:
            rgba.save(dst, "PNG", optimize=True)
            return dst, (0.0, 0.0, 1.0, 1.0)
        x0 = max(0, int(xs.min()) - pad_px)
        y0 = max(0, int(ys.min()) - pad_px)
        x1 = min(w, int(xs.max()) + 1 + pad_px)
        y1 = min(h, int(ys.max()) + 1 + pad_px)
        rgba.crop((x0, y0, x1, y1)).save(dst, "PNG", optimize=True)
        return dst, (x0 / w, y0 / h, (x1 - x0) / w, (y1 - y0) / h)


def _ffprobe_json(video_path: Path, count_frames: bool = False) -> dict:
    cmd = [
        "ffprobe",
        "-v",
        "quiet",
        "-print_format",
        "json",
        "-show_streams",
        "-show_format",
    ]
    if count_frames:
        cmd.append("-count_frames")
    cmd.append(str(video_path))
    probe = subprocess.run(cmd, capture_output=True, text=True, check=True)
    return json.loads(probe.stdout)


def transcode_video_wechat_safe(
    src_mp4: str | Path,
    dst_mp4: str | Path,
    poster_png: str | Path,
    crf: int = 22,
    loop_mode: str = "none",
    crossfade_sec: float = 0.8,
    target_fps: int = 24,
) -> dict:
    """Transcode video to PowerPoint/WPS/WeChat-safe H.264 Main yuv420p bt709 + frame-0 poster.

    loop_mode:
      - "none": linear encode with normalized CFR + even dimensions + colorspace.
      - "crossfade": forward continuous blend wrapping [N-K..N-1] into [0..K-1] so loop seam ends on
        frame K-1 and jumps cleanly into frame K at t=0 without backward water/cloud motion.
      - "pingpong": [0..N-1] + reversed [1..N-2] interior frames.
    """
    if loop_mode not in ("none", "crossfade", "pingpong"):
        raise ValueError(f"Unsupported loop_mode: {loop_mode!r}")

    src = Path(src_mp4)
    dst = Path(dst_mp4)
    poster = Path(poster_png)
    dst.parent.mkdir(parents=True, exist_ok=True)
    poster.parent.mkdir(parents=True, exist_ok=True)

    cfr_vf = f"fps={int(target_fps)},scale=trunc(iw/2)*2:trunc(ih/2)*2,setsar=1,format=yuv420p"

    def encode_final(input_args: list[str]) -> None:
        subprocess.run(
            [
                "ffmpeg",
                "-y",
                *input_args,
                "-c:v",
                "libx264",
                "-pix_fmt",
                "yuv420p",
                "-profile:v",
                "main",
                "-level",
                "4.0",
                "-crf",
                str(crf),
                "-movflags",
                "+faststart",
                "-colorspace",
                "bt709",
                "-color_primaries",
                "bt709",
                "-color_trc",
                "bt709",
                "-r",
                str(int(target_fps)),
                "-an",
                str(dst),
            ],
            capture_output=True,
            check=True,
        )

    if loop_mode == "none":
        encode_final(["-i", str(src), "-vf", cfr_vf])
    else:
        with tempfile.TemporaryDirectory() as tmpdir:
            norm_path = Path(tmpdir) / "norm_cfr.mp4"
            subprocess.run(
                [
                    "ffmpeg",
                    "-y",
                    "-i",
                    str(src),
                    "-vf",
                    cfr_vf,
                    "-c:v",
                    "libx264",
                    "-crf",
                    "10",
                    "-preset",
                    "ultrafast",
                    "-pix_fmt",
                    "yuv420p",
                    "-r",
                    str(int(target_fps)),
                    "-an",
                    str(norm_path),
                ],
                capture_output=True,
                check=True,
            )
            norm_info = _ffprobe_json(norm_path, count_frames=True)
            v_norm = next(s for s in norm_info["streams"] if s["codec_type"] == "video")
            n_frames = int(v_norm.get("nb_read_frames") or v_norm.get("nb_frames") or 0)
            if n_frames < 12:
                raise RuntimeError(f"Video too short for loop_mode={loop_mode!r}: {n_frames} frames")

            if loop_mode == "crossfade":
                k = max(6, min(n_frames // 3, int(round(float(crossfade_sec) * int(target_fps)))))
                d_sec = k / int(target_fps)
                offset_sec = (n_frames - 2 * k) / int(target_fps)
                fc = (
                    f"[0:v]split=2[va][vb];"
                    f"[va]trim=start_frame={k}:end_frame={n_frames},setpts=PTS-STARTPTS[a];"
                    f"[vb]trim=start_frame=0:end_frame={k},setpts=PTS-STARTPTS[b];"
                    f"[a][b]xfade=transition=fade:duration={d_sec:.6f}:offset={offset_sec:.6f},format=yuv420p[vout]"
                )
            else:
                fc = (
                    f"[0:v]split=2[vf][vr_in];"
                    f"[vr_in]trim=start_frame=1:end_frame={n_frames - 1},setpts=PTS-STARTPTS,reverse[vr];"
                    f"[vf][vr]concat=n=2:v=1:a=0,format=yuv420p[vout]"
                )
            encode_final(["-i", str(norm_path), "-filter_complex", fc, "-map", "[vout]"])

    subprocess.run(
        ["ffmpeg", "-y", "-i", str(dst), "-frames:v", "1", str(poster)],
        capture_output=True,
        check=True,
    )
    info = _ffprobe_json(dst, count_frames=True)
    v_stream = next(s for s in info["streams"] if s["codec_type"] == "video")
    if v_stream.get("codec_name") != "h264" or v_stream.get("pix_fmt") != "yuv420p":
        raise RuntimeError(f"Transcode check failed: {v_stream}")
    return {
        "mp4": str(dst),
        "poster": str(poster),
        "loop_mode": loop_mode,
        "size_kb": round(dst.stat().st_size / 1024, 1),
        "width": v_stream.get("width"),
        "height": v_stream.get("height"),
        "frames": int(v_stream.get("nb_read_frames") or v_stream.get("nb_frames") or 0),
        "duration": float(info["format"]["duration"]),
    }


def set_slide_bg(slide, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor | None,
    border_color: RGBColor | None = None,
    border_pt: float = 1.0,
    rounded: bool = False,
    radius: float = 0.06,
    transparency: float | None = None,
    name: str | None = None,
):
    if transparency is not None and not (0.0 <= float(transparency) <= 1.0):
        raise ValueError(f"transparency must be in [0.0, 1.0], got {transparency!r}")
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded and shp.adjustments:
        shp.adjustments[0] = radius
    if fill_color is not None:
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill_color
        if transparency is not None:
            alpha_val = int(round((1.0 - float(transparency)) * 100000))
            srgb = shp._element.xpath(".//*[local-name()='solidFill']/*[local-name()='srgbClr']")
            if srgb:
                for old_a in srgb[0].xpath("./*[local-name()='alpha']"):
                    srgb[0].remove(old_a)
                srgb[0].append(etree.Element(f"{{{NS_A}}}alpha", val=str(alpha_val)))
    else:
        shp.fill.background()

    if border_color is not None:
        shp.line.color.rgb = border_color
        shp.line.width = Pt(border_pt)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    if name:
        set_shape_name(shp, name)
    return shp


def style_run(
    run,
    text: str,
    size_pt: float,
    color: RGBColor,
    bold: bool = False,
    font_name: str = "微软雅黑",
    lang: str = "zh-CN",
):
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    run.font.bold = bold
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", lang)
    latin = rPr.find(f"{{{NS_A}}}latin")
    if latin is None:
        latin = etree.SubElement(rPr, f"{{{NS_A}}}latin")
    latin.set("typeface", font_name)
    ea = rPr.find(f"{{{NS_A}}}ea")
    if ea is None:
        ea = etree.Element(f"{{{NS_A}}}ea")
        rPr.insert(list(rPr).index(latin) + 1, ea)
    ea.set("typeface", font_name)
    return run


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    lines: list[dict],
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    default_font: str = "微软雅黑",
    default_color: RGBColor = RGBColor(0x1E, 0x24, 0x20),
    name: str | None = None,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    for idx, spec in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = spec.get("align", align)
        if "space_after" in spec:
            p.space_after = Pt(spec["space_after"])
        if "line_spacing" in spec:
            p.line_spacing = spec["line_spacing"]
        style_run(
            p.add_run(),
            spec["text"],
            spec.get("size", 15),
            spec.get("color", default_color),
            bold=spec.get("bold", False),
            font_name=spec.get("font", default_font),
            lang=spec.get("lang", "zh-CN"),
        )
    if name:
        set_shape_name(tb, name)
    return tb


def add_vertical_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    lines: list[dict],
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    default_font: str = "宋体",
    default_color: RGBColor = RGBColor(0x1E, 0x24, 0x20),
    name: str | None = None,
):
    """Create a native East-Asian vertical colophon textbox (<a:bodyPr vert='eaVert'/>)."""
    tb = add_textbox(
        slide,
        left,
        top,
        width,
        height,
        lines=lines,
        align=PP_ALIGN.LEFT,
        anchor=anchor,
        default_font=default_font,
        default_color=default_color,
        name=name,
    )
    bodyPr = tb.text_frame._txBody.find(f"{{{NS_A}}}bodyPr")
    if bodyPr is not None:
        bodyPr.set("vert", "eaVert")
    return tb


def add_seal_badge(
    slide,
    left: float,
    top: float,
    text: str,
    size: float = 0.50,
    fill_color: RGBColor = RGBColor(0xB8, 0x3B, 0x2A),
    border_color: RGBColor = RGBColor(0x93, 0x29, 0x1B),
    text_color: RGBColor = RGBColor(0xFF, 0xFC, 0xF5),
    font_name: str = "宋体",
    name: str = "!!seal",
):
    seal = add_rect(
        slide,
        left,
        top,
        size,
        size,
        fill_color=fill_color,
        border_color=border_color,
        border_pt=0.8,
        rounded=True,
        radius=0.10,
        name=name,
    )
    tf = seal.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    style_run(p.add_run(), text, 11 if size >= 0.5 else 9.5, text_color, bold=True, font_name=font_name)
    return seal


def add_page_pill(
    slide,
    text: str,
    fill_color: RGBColor = RGBColor(0xF6, 0xF0, 0xE3),
    border_color: RGBColor = RGBColor(0xC2, 0xB2, 0x97),
    text_color: RGBColor = RGBColor(0x1E, 0x24, 0x20),
    font_name: str = "微软雅黑",
    slide_width_in: float = 13.333,
    slide_height_in: float = 7.5,
    left: float | None = None,
    top: float | None = None,
):
    px = left if left is not None else max(0.2, slide_width_in - 1.383)
    py = top if top is not None else max(0.2, slide_height_in - 0.60)
    pill = add_rect(
        slide,
        px,
        py,
        0.96,
        0.32,
        fill_color=fill_color,
        border_color=border_color,
        border_pt=0.6,
        rounded=True,
        radius=0.35,
        transparency=0.18,
    )
    tf = pill.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    style_run(p.add_run(), text, 9.5, text_color, bold=False, font_name=font_name)
    return pill
