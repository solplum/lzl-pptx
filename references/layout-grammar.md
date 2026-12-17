# Spatial Layout Grammar & Anti-Monotony Guide (`lzl-pptx`)

Never default every slide to "left 35–50% blank + right artwork" or force `!!seal` + `page_pill` on every page. Choose layout from the content role, the `lzl-canvas` physical medium, and adjacent-slide rhythm.

---

## 1. Nine Spatial Layout Grammars (`L01–L09`)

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

### Anti-Monotony Deck Rhythm Rules
1. **No Back-to-Back Identical Layouts**: Never place the same layout code (`L04 -> L04`) on two consecutive slides unless executing a deliberate matched-cut Morph push-in (`L04 -> L07` or `L04 -> L05`).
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
