---
name: lzl-pptx
description: >-
  Native dynamic & 2.5D/3D-feeling PowerPoint (.pptx) generator combining lzl-canvas
  single-pack fine-art direction, Google Flow (Nano Banana 3 images, Image Extract
  2.5D layers, Omni 1.2 Flash cinemagraphs) via lzl-google-flow, OOXML Morph &
  staggered timing animations, WeChat single-file delivery, and Microsoft PowerPoint
  COM visual verification. Use when the user asks to make a dynamic or 3D-style
  editable .pptx (NOT HTML slides), combine lzl-canvas / Google Flow into PPT, or
  ensure cross-platform PowerPoint + WPS + WeChat compatibility.
---

# LZL PPTX (`lzl-pptx`) — Native Dynamic `.pptx` Director

Build **100% native, editable `.pptx` presentations** (never flattened HTML-to-image decks) that deliver **2.5D/3D cinematic motion, gallery-grade `lzl-canvas` art direction, and reliable WeChat + PowerPoint delivery** in a single compact file (`< 15 MB target`, `20 MB hard cap`).

## Core Positioning

1. **True Editable `.pptx` First**: Every headline, subtitle, vertical colophon (`eaVert`), KPI bar, card, and seal is a native `python-pptx` shape/textbox—double-click editable with explicit `a:latin` + `a:ea` + `<a:noAutofit/>` typography lock.
2. **WeChat + Cross-Engine Conservative OOXML**:
   - **Never embed `.glb` 3D models** for external/WeChat delivery (WPS degrades `.glb` into a static 2D placeholder).
   - **Use 2.5D decomposed RGBA layers + Morph (`!!` anchors), `slow_zoom`/`focus_pulse`/`drift_in`, `split`/`circle`, and seamless crossfaded H.264 `yuv420p` cinemagraphs**.
   - **Never link external media**; embed everything inside the `.pptx` with frame-0 poster images and Windows pre-installed Chinese fonts (`宋体`, `微软雅黑`, `楷体`).
   - Microsoft PowerPoint behavior is verified via COM + `CreateVideo`; WPS behavior relies on conservative OOXML/H.264 choices and should be reported as **WPS pending manual verification** unless actually tested on WPS.
3. **Single-Pack Aesthetic & Layout Variety (`lzl-canvas`)**: Lock **one** `lzl-canvas` physical medium pack per deck and vary spatial compositions across [references/layout-grammar.md](references/layout-grammar.md) (`L01–L09`)—never repeat the exact same left-void + seal + corner-pill template across every slide.

---

## Standard 5-Step Workflow

### Step 1: Extract Brief & Lock `lzl-canvas` Style Pack + Spatial Grammar
- Identify topic, audience, slide count, and whether Google Flow video budget (`max_credits`) is authorized.
- Select **one** matching style pack from `lzl-canvas/SKILL.md` and read **only** that pack's `references/styles/<pack>.md`.
- Read [references/layout-grammar.md](references/layout-grammar.md) and assign distinct grammars (`L01–L09`) across slides. Use the **5-level text-over-art priority hierarchy** (native void -> crop/reframe -> split strip -> soft edge -> translucent card only as last resort for structured metrics, never covering delicate foreground art).

### Step 2: Storyboard & Choose Motion Choreography
Read [references/motion-choreography.md](references/motion-choreography.md) and assign restrained, varied motion:
1. **Cover Cinemagraph + Immediate Entrance**: Seamless crossfaded 4–6s H.264 loop (`loop_mode="crossfade"`, `PlayOnEntry=True`, `LoopUntilStopped=True`, frame-0 poster) + `wipe_right` / `drift_in` (`delay_ms=40..180`).
2. **2.5D Decomposed Parallax Morph (`byObject`)**: Use tiered lens presets (`quiet 1.08×`, `cinematic 1.24×`, `dramatic 1.34×`) across 3–4 depth planes (`!!layer_0..3`).
3. **Ambient `slow_zoom` & `focus_pulse`**: Subtle `animScale` motion (`1.045×`) on high-res scroll stills and restrained emphasis pulses.
4. **`split` (`p:split`) & `circle` (`p:circle`) / Guardrailed `byChar`**: Use `split` (`vert` / `horz`) or `fade` between distinct scenes; only use `byChar` Morph when consecutive short titles share `>=30%` characters.
5. **Wipe Growth & Timeline Steps (`<p:timing>`)**: Grow KPI bars **left -> right** via fixed `wipe_right`, and group presenter reveals under `timeline.on_entry` / `timeline.on_click`.

### Step 3: Generate Visual & 2.5D Assets via `lzl-google-flow`
Read [references/flow-and-canvas-pipeline.md](references/flow-and-canvas-pipeline.md) before calling Flow:
- Prefer **`ego-browser` directly on `https://flow.google.com/`**.
- Zero-video-credit core: **Nano Banana 3** (`16:9`, `2k`, `High`) + **Tools -> Templates -> Image Extract** for 2.5D depth planes.
- Optional cinemagraph video: check balance & get user confirmation first, generate via **Omni 1.2 Flash** at `360p` + free `720p/1080p Upscaled` download, then finish Ego (`await task.finish({ keep: [] })`).
- Standardize locally with `ooxml_motion.optimize_image_1080p` and `ooxml_motion.transcode_video_wechat_safe(..., loop_mode="crossfade")`.

### Step 4: Compile Native `.pptx`
Pass a validated JSON spec (see [references/deck-spec-schema.md](references/deck-spec-schema.md)) to:
```powershell
python scripts/build_from_spec.py <spec.json> <output.pptx>
```
Keep output under **15 MB target** (builds hard-fail above **20 MB**).

### Step 5: OPC + PowerPoint COM + Visual Verification (Mandatory)
Run the strict verifier against every built `.pptx`:
```powershell
python scripts/verify_pptx.py <output.pptx> --verify-dir <verify_dir> --video <preview.mp4>
```
`verify_pptx.py` enforces pre-COM OPC checks (package size `<= 20 MB`, zero external media `.rels`, valid `<p:transition>`/`<p:timing>` ordering, unique `cTn/@id`, H.264/yuv420p codecs), COM `PlayOnEntry=True` + `LoopUntilStopped=True`, and non-zero video motion diffs. Then **inspect every exported `slide_*.png`** and key transition/wipe frames via `read_file` before delivering.

---

## Hard Redlines

1. **OOXML Child Order**: `<p:transition>` / transition `<mc:AlternateContent>` MUST precede `<p:timing>` and `<p:extLst>` inside `<p:sld>`.
2. **Unique `cTn/@id` & Fail-Fast Timing**: Never duplicate `cTn/@id`, invent unknown `kind` names, or pass non-existent `spid` values.
3. **Zero Opaque Layer Over Video**: Never stack an opaque full-bleed image layer over `video_bg`.
4. **Never Ship Uninspected Slides**: Always export PNGs + `CreateVideo` via real PowerPoint COM and view them via `read_file`.
