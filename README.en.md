<p align="center">
  <a href="./README.md">简体中文</a> · <strong>English</strong>
</p>

# lzl-pptx

> **Create real, editable PowerPoint decks with 2.5D depth motion, museum-grade art direction, and seamless one-file sharing.**

Many "dynamic slide" tools secretly output web pages instead of real `.pptx` files—making last-minute text edits painful and mobile chat previews broken. **`lzl-pptx`** builds **100% native, double-click editable `.pptx` presentations** with layered parallax camera pushes, smooth transitions, gentle looped cover motion, and animated data bars—while staying compact enough to share directly in chat without missing fonts or broken links.

---

## Highlights

- **Truly Editable `.pptx` Files**: Every title, caption, card, and chart bar is a real PowerPoint shape—no flattened screenshot slides or HTML wrappers.
- **Smooth Motion & 2.5D Depth**: Combines seamless cover loops, multi-plane depth zoom-ins, soft directional drifts, and left-to-right progress bar reveals.
- **Clean Single-File Sharing**: Embeds every image, loop video, and system-safe font cleanly inside one compact file (typically **1–8 MB**).
- **12 Distinct Fine-Art Styles**: Built around 12 physical craft aesthetics—from impasto oil and mineral ink wash to transparent watercolor, woodcut printmaking, analog darkroom film, wool diorama, and urushi lacquer.

---

## 12-Style Visual Catalog

![12 Fine-Art Presentation Styles Overview](./assets/previews/all-12-styles-catalog.jpg)

---

## Featured 5-Slide Showcase: Ink & Mineral 2.5D Demo

Download this **5-slide animated demo (`7.21 MB`)** to experience a looping mountain-and-crane cover, 4-plane depth push-in, vertical Chinese colophon, and animated progress bars directly inside PowerPoint:

- 👉 **Download Editable 5-Slide Demo**: [`examples/demos/ink-and-mineral-2.5d-demo.pptx`](./examples/demos/ink-and-mineral-2.5d-demo.pptx)

![Ink and Mineral 5-Slide Animated Demo](./assets/previews/ink-and-mineral-2.5d-demo.jpg)

---

## 12 Style Sample Decks (Download & Edit Directly)

Each sample below is a **4-slide editable `.pptx` (`0.63–1.63 MB`)** tailored with its own palette, framing, transitions, and slide rhythm:

| # | Style Pack | Best For | Sample Deck (`.pptx`) | Preview Sheet |
|---|---|---|---|---|
| 01 | **Woven Impasto** (`woven-impasto`) | Keynotes, dramatic openers, bold launches | [01_woven-impasto.pptx](./examples/styles/01_woven-impasto.pptx) | [Preview](./assets/previews/woven-impasto.jpg) |
| 02 | **Classical & Impressionist** (`classical-and-impressionist`) | Exhibitions, arts, editorial profiles | [02_classical-and-impressionist.pptx](./examples/styles/02_classical-and-impressionist.pptx) | [Preview](./assets/previews/classical-and-impressionist.jpg) |
| 03 | **Ink & Mineral** (`ink-and-mineral`) | Heritage storytelling, executive briefs | [03_ink-and-mineral.pptx](./examples/styles/03_ink-and-mineral.pptx) | [Preview](./assets/previews/ink-and-mineral.jpg) |
| 04 | **Transparent Watercolor** (`transparent-watercolor`) | Urban notes, travel, publishing, essays | [04_transparent-watercolor.pptx](./examples/styles/04_transparent-watercolor.pptx) | [Preview](./assets/previews/transparent-watercolor.jpg) |
| 05 | **Relief Printmaking** (`relief-printmaking`) | Graphic design, zines, bold editorial stories | [05_relief-printmaking.pptx](./examples/styles/05_relief-printmaking.pptx) | [Preview](./assets/previews/relief-printmaking.jpg) |
| 06 | **Editorial & Anime BG** (`editorial-and-anime-bg`) | Product narratives, education, storytelling | [06_editorial-and-anime-bg.pptx](./examples/styles/06_editorial-and-anime-bg.pptx) | [Preview](./assets/previews/editorial-and-anime-bg.jpg) |
| 07 | **Charcoal & Dry Media** (`charcoal-and-dry-media`) | Craft profiles, portraits, deep features | [07_charcoal-and-dry-media.pptx](./examples/styles/07_charcoal-and-dry-media.pptx) | [Preview](./assets/previews/charcoal-and-dry-media.jpg) |
| 08 | **Analog Film Darkroom** (`analog-film-darkroom`) | Photo essays, night architecture, cinema mood | [08_analog-film-darkroom.pptx](./examples/styles/08_analog-film-darkroom.pptx) | [Preview](./assets/previews/analog-film-darkroom.jpg) |
| 09 | **Tactile Craft Diorama** (`tactile-craft-diorama`) | Playful brands, craft showcases, seasonal decks | [09_tactile-craft-diorama.pptx](./examples/styles/09_tactile-craft-diorama.pptx) | [Preview](./assets/previews/tactile-craft-diorama.jpg) |
| 10 | **Sacred Ornamental Craft** (`sacred-ornamental-craft`) | Museum showcases, luxury heritage, dark themes | [10_sacred-ornamental-craft.pptx](./examples/styles/10_sacred-ornamental-craft.pptx) | [Preview](./assets/previews/sacred-ornamental-craft.jpg) |
| 11 | **Architectural Material Light** (`architectural-material-light`) | Architecture, industrial design, crisp briefings | [11_architectural-material-light.pptx](./examples/styles/11_architectural-material-light.pptx) | [Preview](./assets/previews/architectural-material-light.jpg) |
| 12 | **Editorial Luxury Still Life** (`editorial-luxury-still-life`) | Lifestyle, beauty, tactile product lookbooks | [12_editorial-luxury-still-life.pptx](./examples/styles/12_editorial-luxury-still-life.pptx) | [Preview](./assets/previews/editorial-luxury-still-life.jpg) |

---

## Quick Setup

Install into your global agent skills folder (compatible with Codex, Antigravity, and Claude Code):

```powershell
git clone https://github.com/solplum/lzl-pptx.git "$HOME/.agents/skills/lzl-pptx"
```

Start a new conversation and simply ask your assistant in plain words—for example:
- *"Use `lzl-pptx` to build an editable 6-slide quarterly review deck in architectural-material-light style."*
- *"Create a dynamic 2.5D PowerPoint opener in the ink-and-mineral style that stays compact for chat sharing."*

## Companion Skill

- **[lzl-canvas](https://github.com/solplum/lzl-canvas)**: Art direction & physical-medium prompt library powering the 12 visual styles showcased here.

## License

[MIT License](./LICENSE)
