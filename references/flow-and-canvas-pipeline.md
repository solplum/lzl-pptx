# Google Flow (`flow.google.com`) + `lzl-canvas` Asset Pipeline

Verified against the live December 2026 Google Flow UI via `ego-browser` (v2.3.1).

---

## 1. `lzl-canvas` Integration Rules

1. Read `~/.agents/skills/lzl-canvas/SKILL.md` and select **exactly one** matching physical-medium pack (`references/styles/<pack>.md`). Never mix rules from two packs.
2. Derive the `.pptx` palette directly from the pack + generated artwork:
   - Use `ooxml_motion.sample_ground_color()` on the calm negative-space patch so slide backgrounds match the artwork seamlessly with zero box seams.
   - Pull primary ink, muted ink, and 2–3 mineral/craft accents from the pack's chromatic table.
3. Reserve **35–50% calm negative space (`留白`)** on the left or upper sky of 16:9 prompts so native editable text sits cleanly without dark overlay bars.
4. Always append `zero text, zero seals, zero glossy 3D rendering, zero glowing neon` (adapted to the chosen pack's Section 4 sanitizer) so PowerPoint's native editable seals and typography carry the text cleanly.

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
