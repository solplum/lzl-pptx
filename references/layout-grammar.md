# 版式、阅读顺序与视觉验收

## 从问题出发

先把本页写成「一个结论 + 最有力的证据 + 必要条件」。试着移除一半装饰。若观众仍不知道看哪里，重排信息。标题给判断，最大面积给证据，标注贴近所解释的对象。示意图不能冒充实拍或原始数据。

| 需要回答的问题 | 首选表现 | 需要避免 |
|---|---|---|
| 为什么值得听 | 能说明主题的主体与短标题，L01、L03、L04 | 通用风景、型号堆叠、标题加副题重复 |
| 如何工作 | 真实对象、局部细节、直接标注，L06、L07 | 无关底图、把主体塞进小白框 |
| 哪一项不同 | 同一量纲、同一基线、直接标数，L08、L10 | 装饰进度条、不同分母混排 |
| 何时采取哪种行动 | 条件、分支、行动依次呈现，L11 | 先露出下游，漏分支或更改阈值 |
| 要精确查哪项数据 | 有单位的表格或全宽图，L12 | 细字截图、每格再套卡片 |
| 听完应做什么 | 一句结论与行动，L09 或复用主证据 | 固定三点总结、无关题跋 |

**密集页示例**。原稿同时有发病与死亡对比、分型树、解剖图、两个结论和四条引文时，先核对数据口径和主论点。允许拆页就分为「规模」「分型」「后果」。不可增页时，用一个共享刻度的双系列图替代散落数字，两列分别承载证据和推理，直接标注关键值，引文使用完整、有序的底部区域。分母不同需分图或在图上标清。保留所有必要条件和原图，无法兼顾可读性时解释冲突，征求范围决定。

## 结构与字号

- 16:9 投影稿从左右各 5% 安全区、标题 30–42 pt、正文 18–24 pt、图表标注 14–18 pt、来源 10–12 pt 起步。按距离、字体、品牌和中文长度调整。重要结论不能只出现在脚注中。数字保留同一单位，避免数字与百分号、数值与单位折行。
- 同组靠近、组间留白，文本和图的边界沿主轴对齐。可用跨栏、裁切、留白、成组比较产生节奏。不要用每段一个卡片、边框、编号来制造层级。连续可比页面保持相同基线，章节变化才切换构图。
- 先检验最难页的可读性。信息装不下时，减少重复、重排、拆分或改用旁注。禁止静默缩字、截断、删数字或省关键条件。

## 看图退回标准

| 实测方式 | 需要重做的信号 |
|---|---|
| 全稿缩小至约 320–480 像素宽 | 只能认出底图、每页同一轮廓或找不到主结论 |
| 全尺寸逐页对照原稿 | 文字截断、断词或压线，数值/方向/单位/引用错漏，视觉面积误导 |
| 查看图片与原图 | 拉伸、留白被主体占用、图像与论点无关，真实证据被艺术图替代 |
| 盲看一页，复述结论和依据 | 需要解释设计意图才知道该看哪里，装饰比分支条件抢眼 |
| 从切页前看到入场结束 | 卡片边框先飘出、孤立连线、缺判断条件、无意义停顿、标题重影 |
| 回看自动报告 | 未解释的高密度、模板复用、重播、溢出或低对比提示 |

明确区分机器检测、视觉判断和用户确认。对照页合法复用可以保留，说明比较目的。不因检查通过而省略逐张检查。

## 1. Spatial Layout Grammars (`L01–L12`)

| Code | Grammar Name | Visual Structure | Best Slide Roles |
|---|---|---|---|
| **L01** | **Full Bleed** (`通幅入镜`) | Full-canvas hero art or seamless looped video; title sits cleanly inside native quiet corner (`<=28%` area) | Cover hero, atmospheric establisher |
| **L02** | **Top Art / Bottom Text** (`上画下跋`) | Artwork occupies upper 58–68%; calm ground band below holds caption + 2–3 horizontal takeaways | Story beats, architectural elevations |
| **L03** | **Top Text / Bottom Art** (`上题下境`) | Editorial headline + tight subtitle in upper 30%; foreground peaks/water sweep below | Section openers, framing statements |
| **L04** | **Side Void** (`虚实留白`) | Artwork anchored right or left (`52–65%`); native silk/paper void on opposite side (`35–45%`) | Establisher → 2.5D multi-plane intro |
| **L05** | **Eastern Colophon / Vertical** (`立幅题跋`) | Right or upper-left open sky carries vertical Chinese colophon (`vert="eaVert"`), paired with sparse fine rule | `ink-and-mineral`, woodblock/lacquer close-ups, poetic transitions |
| **L06** | **Subject Surround** (`众星拱月`) | Central subject cleanly framed by 2–3 sparse marginalia callouts with wide air gaps (never dark scrims) | Product/artifact anatomy, diorama breakdown |
| **L07** | **Detail Crop** (`局部放大`) | Tight zoomed crop (`1.15×–1.35×` via Morph or `slow_zoom`) revealing brushwork, chisel grain, or joint detail | Technical/craft close-up, texture proof |
| **L08** | **Data Sheet** (`器物考据`) | Calm 45–52% analytical margin (`kpi_bar` / structured metrics / comparison rows) opposite cropped detail specimen | Quantitative proof, architecture specs |
| **L09** | **Quiet Finale** (`收束留余`) | Centered or symmetrical high-void colophon (`45–60%` negative space), restrained accent stamp, single clear action | Closing slide, thank-you, contact colophon |
| **L10** | **Comparison** | Two aligned regions for matched evidence, shared heading and sources | Paired profiles or comparable measures |
| **L11** | **Decision** | Full-width visual with branching groups | Decision, triage or process |
| **L12** | **Evidence** | Headline, interpretation, wide display and source | Chart, table, technical evidence |

### Anti-Monotony Deck Rhythm Rules
1. Repeat a structure only for a reason such as tracking the same object, comparing equivalent cases or respecting a mandated master. Change layout when the content relationship changes.
2. **Restrained Seals & Page Numbers**:
   - Signature seals (`!!seal`) belong on **Cover (`L01`) and Finale (`L09`)**—or at most one editorial pivot—not stamped mechanically at `(0.85, 0.72)` on every page.
   - Page counters (`01 / 05`) are opt-in (`"page_pill": false` by default). On gallery/museum decks (`ink-and-mineral`, `editorial-print-zine`), prefer quiet bare typography or omit page badges on Cover & Finale.
3. **Avoid Hardline Borders Around Text**: Floating badges and translucent cards never default to hairline outlines. Prefer pure typography over calm painted ground first.

---

## 2. Five-Level Text-Over-Art Priority Hierarchy

When placing editable text on slides with Flow artwork, follow this strict priority order from highest (cleanest) to lowest (last resort):

1. **Native Quiet Void**: Design the Flow prompt so sky, silk, fog, paper, or stone sits flat in the exact quadrant reserved for text (`contrast >= 4.5:1` without any shape fill).
2. **Crop / Reframe**: Shift or crop the image bounds so busy foliage/architecture moves off the text zone while leaving quiet sky or ground under the typography.
3. **Split Canvas / Solid Ground Strip**: Use `L02` or `L03` with a solid sampled ground strip (`sample_ground_color`) separated cleanly from the artwork edge.
4. **Natural Feathered Edge**: Use soft painting fade/cloud edge in the art itself—never add muddy dark-purple linear gradients or drop shadows.
5. **Translucent Card (Last Resort Only)**: Use a bordered or borderless `card` **only** for structured KPI/bullet blocks that cannot sit directly on texture—and NEVER place a translucent card over detailed foreground subjects (pine needles, figures, faces, intricate rooflines).

---

## 3. `lzl-canvas` 12 Style Packs × Layout Preference Table

Align polarity, typography, surface warmth, motif restraint, and dominant grammars with the locked `lzl-canvas` pack (see also `references/style-presets.json`):

| `lzl-canvas` Pack | Polarity | Recommended Grammars | Surface & Restraint Notes |
|---|---|---|---|
| `woven-impasto` | Dark | `L01`, `L07`, `L08`, `L09` | Deep linen slate (`#152432`), impasto warm/cool contrast, borderless panels, NO seals |
| `classical-and-impressionist` | Dark | `L04`, `L02`, `L08`, `L09` | Warm umber chiaroscuro (`#241810`), framed `3:4` oil plate (`L04`), museum hairline rule, NO seals |
| `ink-and-mineral` | Light | `L01`, `L04`, `L05` (`eaVert`), `L08`, `L09` | Xuan/silk void (`#F4EFE3`, `35–60%`), cinnabar seal Cover/Finale only, vertical colophon allowed |
| `transparent-watercolor` | Light | `L01`, `L04`, `L08`, `L09` | 300g cold-press cotton white (`#FAF9F1`), airy watercolor translucency, subtle indigo/teal washes, NO seals |
| `relief-printmaking` | Light | `L04`, `L03`, `L08`, `L09` | Rag printmaking paper (`#F3E6C9`), sharp inked block rules, left/right 3:4 print plate, NO seals |
| `editorial-and-anime-bg` | Light | `L01`, `L02`, `L08`, `L09` | Crisp sunlit sky paper (`#E5F4FD`), clean horizontal horizons (`L02`), fresh story clarity, NO seals |
| `charcoal-and-dry-media` | Light | `L04`, `L07`, `L08`, `L09` | Laid oatmeal rag (`#EFE4D0`), fine charcoal hairline dividers, tight detail crops (`L07`), NO seals |
| `analog-film-darkroom` | Dark | `L01`, `L04`, `L08`, `L09` | Halide darkroom matte (`#0E1F21`), tungsten highlight ink (`#F2ECE1`), cinema letterbox bars, NO seals |
| `tactile-craft-diorama` | Dark | `L01`, `L06`, `L08`, `L09` | Evening wool-navy depth (`#20253A`), soft rounded felt geometry (`radius=0.08`), tactile warmth, NO seals |
| `sacred-ornamental-craft` | Dark | `L01`, `L04`, `L08`, `L09` | Urushi lacquer ground (`#19130E`), champagne gold rules (`#D8B467`), restrained raden glow, NO seals |
| `architectural-material-light` | Dark | `L01`, `L07`, `L08`, `L09` | Matte slate concrete (`#1D2123`), crisp orthogonal rules, sharp architectural shadow void, NO seals |
| `editorial-luxury-still-life` | Dark | `L04`, `L07`, `L08`, `L09` | Espresso editorial obsidian (`#302118`), `3:4` framed studio plate, sparse serif typography, NO seals |
