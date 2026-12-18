# Native `.pptx` Motion Choreography & Compatibility Guide

## 先排阅读顺序

- 先检查完整静态页。讲解时默认保留标题、先决条件和坐标轴，只让新证据出现。复杂图以可独立理解的单元分步，父节点常驻，子节点和进入该节点的连线同时出现。不需要时整图常驻。
- 标准 process 可用 reveal=auto（首层常驻，其他层相隔 550 ms）或 click（每层一次点击）。自定义脚本把同一语义组的图、字、底板与相关连线同步，禁止只延迟上游。自动组外层 delay=0，点击组外层 delay=indefinite。组内 delay 是相对该组开始的时间。
- 演讲时用有意义的停顿，自动预览以观众读完为准。4 秒是验证器默认抽查时长。长媒体按真实放映时间复核，不让同一支片子在两页意外占满演示。需完整保存的素材未经授权不剪短。
- 只有前后对象相同时使用 Morph。针对无匹配对象的纯场景切换，优先短淡入或直接切换。不要为了覆盖效果清单而轮换圆形、分割、脉冲。
- 查看每张 playback 联系表，按片中时间定位首帧、切换中点、入场前后及稳定状态。快动作可用 ffmpeg 在疑点前后取 0.1 秒间隔画面。用真实放映核对点击组、返回上页和视频循环，CreateVideo 不等于现场点击。

## 1. Motion Primitives & Verified Compatibility

| Primitive | OOXML Mechanism | Best Slide Role | Compatibility & Status |
|---|---|---|---|
| **1. 2.5D Parallax Push-In** | 3–4 full-canvas layers (`!!layer_0..3`) with tiered scale/offset across `p159:morph` (`byObject`) | Establisher → depth entry (zero video weight) | **PowerPoint COM Verified**; WPS Morph fallback pending manual check |
| **2. Slow Zoom / Ken Burns (`slow_zoom`)** | `<p:animScale>` `100000 -> 104500` (`presetClass="emph"`) + optional focus-compensated `ppt_x`/`ppt_y` | Ambient camera breath on full-bleed paintings (`L01`, `L07`) | **PowerPoint COM Supported** (OOXML standard `animScale`); WPS pending manual check |
| **3. Focus Pulse (`focus_pulse`)** | `<p:animScale autoRev="1">` `100000 -> 103000 -> 100000` | Subtle breathing emphasis on badge, stamp, or hero callout | **PowerPoint COM Supported** |
| **4. 2D Drift & Wipe (`drift_in`, `wipe_*`, `fade_out`)** | `<p:timing>` `entr`/`exit` + `<p:anim>` `ppt_x`/`ppt_y` decel & `wipe(left/right/down/up)` | Titles, rules, KPI bars, multi-step reveals | **PowerPoint COM Verified**; standard OOXML `<p:timing>` |
| **5. Split Scroll & Circle Transitions** | `<p:split orient="vert\|horz" dir="out\|in"/>` / `<p:circle/>` | Clean slide-to-slide unroll when adjacent layouts differ strongly | **PowerPoint COM Supported** (cross-engine safe) |
| **6. Seamless Cinemagraph Loop** | Embedded H.264 MP4 (`vol="0"`, `playFrom(0.0)`, `loop_mode="crossfade"`, frame-0 poster) | Cover living backdrop without reverse-motion artifacts | **PowerPoint COM Verified** (`PlayOnEntry=True`, `LoopUntilStopped=True`) |
| **7. Character Morph (`byChar`)** | `p159:morph` `option="byChar"` | **Only** shared-character headline pivots (see Guardrails below) | **PowerPoint COM Verified** (Fade fallback included, WPS pending) |

> Prior results describe examples only. Run verification on the current file. Report WPS and mobile WeChat as unverified until exercised on the target viewer.

---

## 2. Tiered 2.5D Parallax Lens Presets

Avoid over-pushing (`1.54×` foreground stretch blurs raster foliage and clips corners). Pick the smallest tier that matches slide energy:

| Lens Preset | `layer_0` (Sky) | `layer_1` (Far Ridge) | `layer_2` (Mid Subject) | `layer_3` (Foreground) | Best Use |
|---|---|---|---|---|---|
| **`quiet`** (Gentle Drift) | `1.015×` | `1.035×` | `1.055×` | `1.080×` | Contemplative/museum decks (`ink-and-mineral`) |
| **`cinematic`** (Recommended Default) | `1.030×` | `1.085×` | `1.150×` | `1.240×` | Story transitions (`L04 -> L05` / `L07`) |
| **`dramatic`** (Deep Approach) | `1.050×` | `1.120×` | `1.220×` | `1.340×` | Short action reveals (only with clean high-res alpha cutouts) |

Center-anchored or left/right-biased offsets must keep all positive-scale edges covering `[0, width_in] × [0, height_in]` (never pull a layer edge inside the visible slide!).

---

## 3. `byChar` Morph Guardrails (Prevent Title Ghosting)

When consecutive slides have completely different titles (as caught visually in `t_014.png`), `option="byChar"` scatters unrelated glyphs across the slide like confetti and leaves readable double-exposure ghosting mid-transition.

Use **`byChar` ONLY when ALL 3 conditions hold**:
1. Both shapes share the exact `!!` shape name (`cNvPr/@name`).
2. At least **30%** of non-whitespace characters overlap between Slide N and Slide N+1.
3. Title length is `<= 14` characters on a single clean line.

Otherwise use **`morph` (`option="byObject"`)** for spatial/layer continuity or **`split` / `fade`** for clean editorial scene changes.

---

## 4. Wipe Direction Quirk (`ooxml_motion.py`)

Empirically verified via PowerPoint COM (`CreateVideo` frame inspection):
- `<p:animEffect transition="in" filter="wipe(left)"/>` (`presetID="22"`, `presetSubtype="8"`) visually sweeps **from left to right (`->`)** — mapped to `kind="wipe_right"`.
- `<p:animEffect transition="in" filter="wipe(right)"/>` (`presetID="22"`, `presetSubtype="2"`) visually sweeps **from right to left (`<-`)** — mapped to `kind="wipe_left"`.

Always use `ooxml_motion.apply_slide_timing()` rather than hand-writing `filter="wipe(...)"`.

---

## 5. Critical OOXML Rules & Pacing Targets

1. **`<p:sld>` Child Order**:
   `cSld` -> `clrMapOvr` -> `transition` (or transition `mc:AlternateContent` + `mc:Fallback <p:fade/>`) -> `timing` -> `extLst`.
2. **Transition-to-Entrance Dead-Air Budget**:
   Keep first `on_entry` entrance delays between **`0 ms` and `180 ms`** after transition handoff. Large `400–650 ms` idle delays after a slow transition feel frozen in autoplay exports.
3. **Seamless Video Looping (`loop_mode="crossfade"`)**:
   Prefer forward continuous `crossfade` (`crossfade_sec=0.8–1.0`) over `pingpong` for flowing water, waterfall mist, ink bleed, or drifting clouds so motion never visibly runs backward.
4. **WeChat Single-File Budget**:
   Resize 2K paintings & RGBA layers to `1920×1080` (`LANCZOS`); keep total `.pptx` **< 15 MB target** (**20 MB hard cap** enforced by `build_from_spec.py` & `verify_pptx.py`).
5. **Safe Fonts**:
   Lock explicit `a:latin` + `a:ea` + `lang="zh-CN"` + `<a:noAutofit/>` (`宋体`, `微软雅黑`, `楷体`).
