# Google Flow (`flow.google.com`) + `lzl-canvas` Asset Pipeline

Historical December 2026 UI reference. Check the live account, models, quoted costs and tool availability before use.

---

## 1. `lzl-canvas` Integration Rules

1. 先说明主体、信息作用、真实资料来源、画面裁切范围和是否叠字。图表页、密集临床路径和表格允许完全无画。需要艺术素材时读 lzl-canvas/SKILL.md、references/deliverable-adapters.md 与一个匹配的画材包。不要把整页截图、真实患者资料或未授权素材传给外部生成服务。
2. Derive the `.pptx` palette directly from the pack + generated artwork:
   - Use `ooxml_motion.sample_ground_color()` on the calm negative-space patch so slide backgrounds match the artwork seamlessly with zero box seams.
   - Pull primary ink, muted ink, and 2–3 mineral/craft accents from the pack's chromatic table.
3. 依据选定的 visual 区域决定画幅。图文分栏时让主体占据图片区。仅在叠字时为实际标题位置预留干净区域。以图换题后依然适合所有主题的背景通常缺乏信息价值。
4. For artwork with native overlays append `zero text, zero seals, zero glossy 3D rendering, zero glowing neon` (adapted to the chosen pack's Section 4 sanitizer) so PowerPoint's native editable seals and typography carry the text cleanly.

---

## 2. Live Google Flow (`ego-browser`) Recipes

> Prefer `ego-browser` on `https://flow.google.com/` over `gflow-cli` for interactive generation/extraction because Flow's frontend evolves rapidly (`Chats` / `All media` / `Tools` workspace). Always read `ego-browser skill` if needed, store one `.mjs` per round, and call `await task.finish({ keep: [] })` when done.

### A. Create Project & Generate 2K Paintings (0 Veo Credits)
1. Open `https://flow.google.com/`, click `+` (`New project`), then switch left nav to `All media`.
2. Focus the prompt box (`Describe your goal, @ to add media, / for direct prompting`), type `/`, and pick **`/image`** (`Direct generation · skips agent`).
3. Open `Settings trigger` → verify **`Nano Banana 3`**, **`16:9`**, **`2k`**, **`High` thinking**, **`x1`** (`Generating will use 0 credits`). Press `Escape` before pasting prompt text (`keyboard.paste`).
4. Click `Start generation`. Once the tile finishes in `Today`, click the tile to open the Image Editor → `Download media` → **`2K Original size (2K)`** via `page.waitForEvent("download")` + `download.saveAs(...)`.

### B. Extract 4-Plane 2.5D Transparent Layers (0 Veo Credits)
1. Open `Tools` in the left nav → `Templates` → **Nano Banana 3 tools** → **`Image Extract`** (*"Turn images into layers"*).
2. Inside the dialog, click **`Select from Flow`** (avoids cross-origin iframe file-chooser limits) → choose your 2.5D master painting → **`Add media`**.
3. Wait until extraction completes (~60–75s). Flow automatically saves the inpainted `Background` + extracted RGBA foreground layers into a new sidebar collection under **`Collections → Image Extract`**.
4. Open the **`Image Extract`** collection, open each of the 4 tiles in turn, and download **`1K Original size`** (the JPEG is the inpainted Layer 0 background; the PNGs are full-canvas `2720×1530` RGBA depth planes registered on the exact same coordinate frame!).
5. Visually inspect every downloaded layer via `read_file` and verify alpha coverage so back → mid → front z-order is unambiguous.

### C. Generate 1 Key-Slide Cinemagraph Video (Credit Gate + 0-Credit Upscale)
1. **Before submitting**: Check credits (`gflow_get_credits` or Flow UI) and get user confirmation if spending credits.
2. Open the cover painting in the Image Editor → click **`Animate`** (`motion_blur`).
3. Open Video `Settings trigger`:
   - Select **`Omni 1.2 Flash`** (never retired `omni_flash`, `veo_fast`, or `veo_quality`), **`16:9`**, **`360p`**, and adjust **`Length`** slider to **`4–6 Sec`** (`~1 credit/s`).
   - Read the live `"Generating will use X credits"` quote and verify it fits the approved budget before clicking `Start generation`.
4. Never click `Start generation` twice on a timeout—check `Today` for an in-progress/completed video tile first.
5. Once done, open the video tile → `Download media` → **`1080p Upscaled`** (if present) or **`720p Upscaled`** (**0 credits**; never click `4K` unless explicitly authorized).
6. Run a final round calling `await task.finish({ keep: [] })` to close Ego tabs cleanly.
