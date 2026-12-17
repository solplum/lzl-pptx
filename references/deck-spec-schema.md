# Declarative Deck Spec JSON Schema (`build_from_spec.py`)

Canvas defaults to 16:9 widescreen (`13.333 in × 7.5 in`). Colors accept `#RRGGBB` or a named key from `palette`. Fonts accept `"display"`, `"body"`, `"mono"`, or a Windows font family name (`宋体`, `微软雅黑`, `楷体`).

---

## Supported Options Reference

- **`transition.type`**: `"morph"` (`option`: `"byObject" | "byChar" | "byWord"`), `"push"` (`direction`: `"l" | "r" | "u" | "d"`), `"fade"`, `"split"` (`orient`: `"vert" | "horz"`, `direction`: `"out" | "in"`), `"circle"`. Unknown types raise `ValueError`.
- **`page_pill`**: Optional boolean (`false` by default for gallery restraint; set `true` when explicit numbered corners are desired).
- **`video_bg` vs `layers`**: Full-bleed opaque `layers` (`alpha: false`, covering `>= 85%` width & height) cannot be stacked on top of `video_bg` (raises `ValueError`).
- **Element `type`**:
  - `rect`, `textbox`, `vertical_textbox` (`vert="eaVert"`), `seal` (`!!seal`), `card` (supports `"border": null` for borderless ground cards), `kpi_bar` (`ratio` clamped `[0, 1]`, zero-width fill suppressed when `ratio <= 0`).
- **Animation `kind`**:
  - Entrance (`entr`): `"fade"`, `"fade_float"`, `"drift_in"` (`dx`, `dy`), `"wipe_right"` (grows left -> right), `"wipe_left"` (grows right -> left), `"wipe_down"`, `"wipe_up"`.
  - Emphasis (`emph`): `"slow_zoom"` (`scale`, optional focus `focus_x`, `focus_y`, `cx`, `cy`), `"focus_pulse"` (`scale`, `autoRev="1"`).
  - Exit (`exit`): `"fade_out"`.
- **Slide `timeline`** (optional grouped steps in addition to per-element `anim`):
  - `"on_entry"`: list of steps referencing element `"id"` via `"target"`.
  - `"on_click"`: list of click groups (each item or sublist runs together on one click).

---

## Clean Multi-Slide Example (Non-Colliding Geometries)

```json
{
  "width_in": 13.333,
  "height_in": 7.5,
  "auto_optimize_1080p": true,
  "palette": {
    "bg": "#E6D5BA",
    "card": "#F6F0E3",
    "border": "#C2B297",
    "track": "#D3C3A8",
    "ink": "#1E2420",
    "muted": "#4E564E",
    "azurite": "#1F4E5F",
    "malachite": "#2E6F5E",
    "cinnabar": "#B83B2A"
  },
  "fonts": {
    "display": "宋体",
    "body": "微软雅黑",
    "mono": "微软雅黑"
  },
  "slides": [
    {
      "bg": "bg",
      "video_bg": {
        "name": "cover_cinemagraph",
        "path": "D:/path/to/cover_cinemagraph_loop.mp4",
        "poster": "D:/path/to/poster_cover_loop.png",
        "loop": true
      },
      "elements": [
        {
          "type": "seal",
          "name": "!!seal",
          "left": 0.85, "top": 1.15, "size": 0.50,
          "text": "青绿",
          "fill": "cinnabar",
          "anim": { "kind": "drift_in", "dx": 0.0, "dy": 0.015, "delay_ms": 60, "dur_ms": 480 }
        },
        {
          "type": "rect",
          "name": "!!ink_rule",
          "left": 0.85, "top": 1.88, "width": 1.55, "height": 0.032,
          "fill": "ink",
          "border": null,
          "anim": { "kind": "wipe_right", "delay_ms": 40, "dur_ms": 520 }
        },
        {
          "type": "textbox",
          "name": "!!hero_title",
          "left": 0.85, "top": 2.12, "width": 5.10, "height": 1.70,
          "lines": [
            { "text": "山川入画", "size": 46, "color": "ink", "bold": true, "font": "display", "space_after": 4 },
            { "text": "幻灯生风", "size": 46, "color": "ink", "bold": true, "font": "display" }
          ],
          "anim": { "kind": "fade_float", "delay_ms": 140, "dur_ms": 580 }
        }
      ]
    },
    {
      "bg": "bg",
      "transition": { "type": "split", "orient": "vert", "direction": "out", "duration_ms": 850 },
      "layers": [
        {
          "id": "detail_art",
          "name": "!!detail_crop",
          "path": "D:/path/to/detail_scroll.png",
          "alpha": false
        }
      ],
      "elements": [
        {
          "type": "vertical_textbox",
          "id": "colophon",
          "left": 0.88, "top": 0.82, "width": 0.55, "height": 2.35,
          "lines": [
            { "text": "石青三叠 · 绢本设色", "size": 15, "color": "ink", "font": "display" }
          ],
          "anim": { "kind": "fade", "delay_ms": 80, "dur_ms": 500 }
        },
        {
          "type": "kpi_bar",
          "left": 1.75, "top": 3.55, "width": 4.20,
          "label": "原生文字与排版可编辑度",
          "value": "100%",
          "ratio": 1.0,
          "color": "azurite",
          "delay_ms": 160
        },
        {
          "type": "card",
          "id": "note_card",
          "left": 1.75, "top": 4.55, "width": 4.20, "height": 1.85,
          "border": null,
          "transparency": 0.14,
          "title": "交互步骤",
          "title_color": "malachite",
          "bullets": ["点击触发下一步聚焦强调", "无边框衬底保持丝绢呼吸感"],
          "anim": { "kind": "fade_float", "delay_ms": 220, "dur_ms": 520 }
        }
      ],
      "timeline": {
        "on_entry": [
          { "target": "detail_art", "kind": "slow_zoom", "scale": 1.045, "delay_ms": 0, "dur_ms": 2800 }
        ],
        "on_click": [
          [
            { "target": "colophon", "kind": "focus_pulse", "scale": 1.03, "delay_ms": 0, "dur_ms": 800 }
          ]
        ]
      }
    }
  ]
}
```
