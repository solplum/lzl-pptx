# Declarative Deck Spec JSON Schema (`build_from_spec.py`)

Canvas defaults to 16:9 widescreen (`13.333 in × 7.5 in`). Colors accept `#RRGGBB` or a named key from `palette`. Fonts accept `"display"`, `"body"`, `"mono"`, or a Windows font family name (`宋体`, `微软雅黑`, `楷体`).

---

## 用内容驱动版式

可运行样例见 [brief-demo.json](../examples/brief-demo.json)。每页有两种写法。自由坐标保留旧机制，使用 left/top/width/height（英寸）并省略 layout。使用 `layout` 时，设置语义字段或给 elements、layers 中的对象指定区域 `slot`。同页可补充有独立坐标的标注。每个区域只占用一次，不能同时填区域和坐标。未知编号、重复占用或只写编号不给区域内容会报错。

- 顶层可选 `style` 使用 style-presets.json 中的 id。只读取该包的 palette、fonts、surface_style，用户配置覆盖默认值。卡片底色按显式 fill、palette.card、palette.surface 依次选取。自定义中性色板时显式设置 bg、surface、ink、muted、accent、accent2、accent3、border、track 等十六进制颜色。新区域模式无色板时使用中性浅底和微软雅黑，旧式纯坐标稿沿用原默认值。
- 快捷字段 `headline`、`eyebrow`、`body`、`source` 均为字符串，依次占用 title、eyebrow、body、source。自定义字号、对齐或动效时，换成该 slot 上的 textbox。尺寸按画布缩放，字号不自动缩小。超长文字必须改版。
- `image` 为本地路径字符串或含 path、fit、focus_x、focus_y 的对象，占用 visual。cover 居中裁切，可按 0–1 调整裁切偏向。contain 完整保留画面，适合证据图。旧式 layers 默认 stretch 保持原行为，配准景深层使用同一画布。相对路径以执行目录为准。
- `chart` 传 `kind` 为 bar / column / line，categories 是标签列表，series 为若干含 name 和等长有限 values 数组的对象。百分比用小数值并给 number_format 为 "0%"。如需固定上下限，须额外明确设置坐标轴并核对各页基准。表格 `table` 用 rows，首行表头，等长字符串行，不足区域时拆分。数据图表原生嵌入工作簿。
- `process` 表示自上而下的树。tree 为含 label 和 children 的节点，叶子可用字符串。每一层和进入本层的连线是一组。reveal 为 static（默认）、auto 或 click。组件掌管自己的时序，不能再传 anim/id。循环、汇合、跨层连线用自定义图元精确表达。不要把有环关系擅改为树。
- 自动匹配 Morph 需要前一页有同名 !! 锚点。图片需相同路径，字符变形还需单行、长度与重合度符合要求。不匹配自动改用短淡入。确需 PowerPoint 自动匹配 byObject 可在 transition 中显式启用 auto_match 并实看中间帧。

| layout | 可用 slot |
|---|---|
| L01 / L04 | visual、eyebrow、title、body，L04 另有 source |
| L02 / L07 | visual、title、body、source |
| L03 / L05 | visual、title、body，L05 快捷文字为竖排 |
| L06 | eyebrow、title、left、visual、right、source |
| L08 / L12 | eyebrow、title、visual、body、source，分别为并排和上下结构 |
| L09 | eyebrow、title、body、source |
| L10 | eyebrow、title、left、right、source |
| L11 | eyebrow、title、visual、source |

`verify_pptx.py --audit-only` 只做静态预检，还需要 pptx 路径与 --verify-dir。正常交付使用完整命令和新目录。加 --baseline 可逐页对照重设计前后正文位置。正文区内至少四个且占 75% 以上的文本与位置相同会提醒复核。机器提示不推断用户要求，固定母版、对照与分步页按目标判断。实色对比低于 3、明显越界或严重溢出返回 4。图像上文字、透明叠层、图表内部标签和表格单元格必须目检。playback_*.jpg 是半秒间隔的导航图，瞬时动画需额外抽帧。

## Supported Options Reference

- **`transition.type`**: `"morph"` (`option`: `"byObject" | "byChar" | "byWord"`), `"push"` (`direction`: `"l" | "r" | "u" | "d"`), `"fade"`, `"split"` (`orient`: `"vert" | "horz"`, `direction`: `"out" | "in"`), `"circle"`. Unknown types raise `ValueError`.
- **`page_pill`**: Optional boolean (`false` by default for gallery restraint; set `true` when explicit numbered corners are desired).
- **`video_bg` vs `layers`**: Full-bleed opaque `layers` (`alpha: false`, covering `>= 85%` width & height) cannot be stacked on top of `video_bg` (raises `ValueError`). A background defaults to looping. Set `loop: false` for an intentional single playback. The verifier checks playback against the authored media node. Give each export a fresh MP4 path.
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

## Legacy Coordinate Example (replace paths and check actual font metrics)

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
