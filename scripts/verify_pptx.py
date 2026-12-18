"""Verify any generated .pptx with OPC structural checks + PowerPoint COM + CreateVideo pixel diff."""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

import numpy as np
import win32com.client
from lxml import etree
from PIL import Image
import visual_audit as audit

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def extract_frame(video_path: Path, timestamp_sec: float, out_png: Path) -> None:
    subprocess.run(
        ["ffmpeg", "-y", "-ss", f"{timestamp_sec:.3f}", "-i", str(video_path), "-frames:v", "1", str(out_png)],
        capture_output=True,
        check=True,
    )


def frame_diff(p1: Path, p2: Path) -> float:
    a = np.array(Image.open(p1).convert("RGB"), dtype=np.float32)
    b = np.array(Image.open(p2).convert("RGB"), dtype=np.float32)
    return float(np.abs(a - b).mean())


def verify_opc_and_media(pptx_path: Path) -> list[str]:
    """Run static OPC / OOXML / embedded video codec checks prior to COM launch."""
    errors: list[str] = []
    size_mb = pptx_path.stat().st_size / (1024 * 1024)
    print(f"[SIZE] {pptx_path.name} = {size_mb:.2f} MB")
    if size_mb > 20.0:
        errors.append(f"Package size {size_mb:.2f} MB exceeds 20 MB WeChat hard cap")
    elif size_mb >= 15.0:
        print(f"[WARN] Package size {size_mb:.2f} MB >= 15 MB target budget")

    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = zf.namelist()

        # 1. Check .rels for external media links (must stay self-contained)
        for name in sorted(n for n in names if n.endswith(".rels")):
            root = etree.fromstring(zf.read(name))
            for rel in root:
                if rel.get("TargetMode") == "External":
                    rtype = (rel.get("Type") or "").lower()
                    if any(k in rtype for k in ("image", "video", "media", "audio")):
                        errors.append(f"{name}: external media link forbidden ({rel.get('Target')})")

        # 2. Check slide XML order & <p:timing> cTn/@id uniqueness
        slide_names = sorted(
            [n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int("".join(c for c in Path(s).stem if c.isdigit()) or "0"),
        )
        for sname in slide_names:
            sld = etree.fromstring(zf.read(sname))
            tags = [etree.QName(child).localname for child in sld]

            tr_idx = None
            for idx, child in enumerate(sld):
                lname = etree.QName(child).localname
                if lname == "transition" or (
                    lname == "AlternateContent" and child.xpath(".//*[local-name()='transition']")
                ):
                    tr_idx = idx
                    break
            tm_idx = tags.index("timing") if "timing" in tags else None
            ex_idx = tags.index("extLst") if "extLst" in tags else None

            if tr_idx is not None and tm_idx is not None and tr_idx > tm_idx:
                errors.append(f"{sname}: <p:transition> appears after <p:timing>")
            if tm_idx is not None and ex_idx is not None and tm_idx > ex_idx:
                errors.append(f"{sname}: <p:timing> appears after <p:extLst>")
            if tr_idx is not None and ex_idx is not None and tr_idx > ex_idx:
                errors.append(f"{sname}: <p:transition> appears after <p:extLst>")

            timing_el = sld.find(f"{{{NS_P}}}timing")
            if timing_el is not None:
                ids = timing_el.xpath(".//*[local-name()='cTn']/@id")
                if len(ids) != len(set(ids)):
                    errors.append(f"{sname}: duplicate cTn/@id found in <p:timing>")
                for attr in ("delay", "dur"):
                    for val in timing_el.xpath(f".//*[@{attr}]/@{attr}"):
                        if val != "indefinite":
                            try:
                                if int(val) < 0:
                                    errors.append(f"{sname}: negative {attr}={val}")
                            except ValueError:
                                errors.append(f"{sname}: invalid numeric {attr}={val!r}")

        # 3. Probe embedded MP4 codecs
        media_mp4s = [n for n in names if n.startswith("ppt/media/") and n.lower().endswith(".mp4")]
        with tempfile.TemporaryDirectory() as tmpdir:
            for mname in media_mp4s:
                tmp_mp4 = Path(tmpdir) / Path(mname).name
                tmp_mp4.write_bytes(zf.read(mname))
                probe = subprocess.run(
                    ["ffprobe", "-v", "quiet", "-print_format", "json", "-show_streams", str(tmp_mp4)],
                    capture_output=True,
                    text=True,
                    check=True,
                )
                streams = json.loads(probe.stdout).get("streams", [])
                vs = next((s for s in streams if s.get("codec_type") == "video"), None)
                if not vs or vs.get("codec_name") != "h264" or vs.get("pix_fmt") != "yuv420p":
                    errors.append(f"{mname}: unsafe video stream {vs}")
                else:
                    print(
                        f"[CODEC] {Path(mname).name}: {vs.get('codec_name')}/{vs.get('pix_fmt')} "
                        f"{vs.get('width')}x{vs.get('height')}"
                    )

    print(f"[OPC] Checked {len(slide_names)} slides, {len(errors)} error(s)")
    return errors


def single_play_targets(path):
    """Match an explicitly authored non-repeating media node by page and shape ID."""
    targets = set()
    with zipfile.ZipFile(path) as z:
        for page, name in enumerate(audit.slide_paths(z), 1):
            root = etree.fromstring(z.read(name))
            for media in root.findall(".//{*}video/{*}cMediaNode"):
                timing = media.find("{*}cTn")
                shape = media.find("./{*}tgtEl/{*}spTgt")
                if timing is not None and shape is not None and timing.get("repeatCount") is None:
                    targets.add((page, int(shape.get("spid"))))
    return targets


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify .pptx via OPC checks + Microsoft PowerPoint COM")
    parser.add_argument("pptx", type=Path, help="Input .pptx file path")
    parser.add_argument("--verify-dir", type=Path, required=True, help="Directory for exported slide PNGs & diffs")
    parser.add_argument("--video", type=Path, default=None, help="Optional output preview MP4 via CreateVideo")
    parser.add_argument("--audit-only", action="store_true", help="Static preflight only, never a delivery pass")
    parser.add_argument("--baseline", type=Path, help="Prior deck in matching page order for redesign review")
    parser.add_argument("--slide-duration", type=int, default=4, help="DefaultSlideDuration seconds for CreateVideo")
    args = parser.parse_args()

    pptx_path = args.pptx.resolve()
    if not pptx_path.exists():
        raise FileNotFoundError(f"Missing PPTX: {pptx_path}")
    verify_dir = args.verify_dir.resolve()
    if args.audit_only and args.video:
        parser.error("--audit-only cannot create video")
    if args.video and (args.video.suffix.lower() != ".mp4" or args.video.resolve() == pptx_path):
        parser.error("--video requires a separate .mp4 path")
    verify_dir.mkdir(parents=True, exist_ok=True)

    opc_errors = verify_opc_and_media(pptx_path)
    if opc_errors:
        for err in opc_errors:
            print(f"[FAIL-OPC] {err}", file=sys.stderr)
        return 1

    issues = audit.audit_package(pptx_path, args.baseline)
    if args.audit_only:
        return audit.report(verify_dir, issues, "static-only")
    if args.video and args.video.exists():
        parser.error("Preview path exists. Choose a new .mp4 path to preserve the previous export.")
    single_play = single_play_targets(pptx_path)
    launched_by_us = False
    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        app = win32com.client.Dispatch("PowerPoint.Application")
        launched_by_us = True

    pres = None
    media_checks: list[dict] = []
    try:
        pres = app.Presentations.Open(str(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False)
        print(f"[OK] PowerPoint opened {pptx_path.name}: {pres.Slides.Count} slides")

        for s_idx in range(1, pres.Slides.Count + 1):
            slide = pres.Slides(s_idx)
            audit.measure_slide(slide, s_idx, issues)
            for shp_idx in range(1, slide.Shapes.Count + 1):
                shp = slide.Shapes(shp_idx)
                if shp.Type == 16:
                    ps = shp.AnimationSettings.PlaySettings
                    info = {
                        "slide": s_idx,
                        "name": shp.Name,
                        "play_on_entry": bool(ps.PlayOnEntry),
                        "expected_loop": (s_idx, shp.Id) not in single_play,
                        "loop_until_stopped": bool(ps.LoopUntilStopped),
                    }
                    media_checks.append(info)
                    print(
                        f"[MEDIA] Slide {s_idx} '{shp.Name}': "
                        f"PlayOnEntry={info['play_on_entry']}, LoopUntilStopped={info['loop_until_stopped']}"
                    )

        for s_idx in range(1, pres.Slides.Count + 1):
            out_png = verify_dir / f"slide_{s_idx}.png"
            pres.Slides(s_idx).Export(str(out_png), "PNG", 1920, 1080)
            print(f"[EXPORT] {out_png.name} ({out_png.stat().st_size // 1024} KB)")

        if args.video is not None:
            video_out = args.video.resolve()
            video_out.parent.mkdir(parents=True, exist_ok=True)
            print("[VIDEO] Starting PowerPoint CreateVideo...")
            pres.CreateVideo(str(video_out), False, args.slide_duration, 720, 30, 85)
            deadline = time.time() + 180
            status = 0
            while time.time() < deadline:
                status = pres.CreateVideoStatus
                if status == 3:
                    break
                if status == 4:
                    raise RuntimeError("PowerPoint CreateVideo returned status=4 (Failed)")
                time.sleep(1.5)
            else:
                raise TimeoutError(f"PowerPoint CreateVideo timed out (status={status})")
            print(f"[OK] CreateVideo completed: {video_out} ({video_out.stat().st_size / (1024 * 1024):.2f} MB)")
    finally:
        if pres is not None:
            pres.Close()
        if launched_by_us and app.Presentations.Count == 0:
            app.Quit()

    if media_checks and not all(m["play_on_entry"] and m["loop_until_stopped"] == m["expected_loop"] for m in media_checks):
        audit.report(verify_dir, issues, "PowerPoint-media-failed")
        print("[FAIL] Embedded video(s) failed PlayOnEntry/LoopUntilStopped verification!", file=sys.stderr)
        return 2

    if args.video is None:
        return audit.report(verify_dir, issues, "PowerPoint-PNG")
    if not args.video.is_file():
        raise FileNotFoundError(f"Missing video export: {args.video}")
    probe = subprocess.run(
        ["ffprobe", "-v", "quiet", "-print_format", "json", "-show_format", str(args.video)],
        capture_output=True,
        text=True,
        check=True,
    )
    dur = float(json.loads(probe.stdout)["format"]["duration"])
    print(f"[PROBE] {args.video.name} duration = {dur:.2f}s")
    f_a = verify_dir / "chk_s1_t008.png"
    f_b = verify_dir / "chk_s1_t090.png"
    f_c = verify_dir / "chk_s1_t300.png"
    extract_frame(args.video, min(0.08, dur * 0.1), f_a)
    extract_frame(args.video, min(0.90, dur * 0.3), f_b)
    extract_frame(args.video, min(3.00, dur * 0.6), f_c)
    d_entr = frame_diff(f_a, f_b)
    d_vid = frame_diff(f_b, f_c)

    sheets, peak = audit.playback_sheets(args.video, verify_dir, issues)
    status_code = audit.report(verify_dir, issues, "PowerPoint-CreateVideo", sheets)
    peak_diff = max(d_entr, d_vid, peak)

    print(
        f"[DIFF] Slide 1 entrance (0.08s vs 0.90s)={d_entr:.2f}, "
        f"post-entrance (0.90s vs 3.00s)={d_vid:.2f}, peak sampled diff={peak_diff:.2f}"
    )
    if any(m["slide"] == 1 for m in media_checks) and d_vid < 0.8:
        print("[FAIL] Slide 1 has embedded video but post-entrance diff < 0.8 (frozen playback)", file=sys.stderr)
        return 3
    if peak_diff < 1.0:
        print("[FAIL] Deck video shows peak diff < 1.0 across entire presentation", file=sys.stderr)
        return 3

    return status_code


if __name__ == "__main__":
    raise SystemExit(main())
