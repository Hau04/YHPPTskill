---
name: ppt-morph-character-intro
description: Generate a 2-slide PowerPoint (.pptx) opener with one Morph (平滑) click - slide 1 shows only a big centred logo, slide 2 reveals a collage where the logo glides to the top-left, a torn-paper sunburst panel slides in, a badge, yellow highlight strip and intro text enter on the left, and 1-4 characters (plus small floating copies) fan up from the bottom. Use when the user asks for a Morph character/brand/product intro, an art-toy or blind-box style opener, a logo-to-collage reveal, or wants to recreate this kind of PPT opening animation from a video.
---

# Morph Character Intro (logo → collage reveal)

Builds a self-contained 16:9 `.pptx` with **native** PowerPoint effects (no video, no add-ins):

- **Slide 1:** paper background and the logo, centred. Every other object is parked **off-canvas** (below, above, left or right of the slide).
- **Slide 2 (Morph `byObject`):** the same objects, now on the slide. One click glides the logo to the upper-left, slides the torn-paper sunburst panel in from the right, brings the badge, highlight strip and body text in from the left, and fans the characters up from below while the minis drop in from above. Staggered start distances make the pieces arrive at different speeds.
- Objects are matched by `!!` names (`!!logo`, `!!panel`, `!!badge`, `!!highlight`, `!!body`, `!!char1..4`, `!!mini1..4`).

Always 2 slides. Put it at the start of a longer deck, or use it alone as an opener.

## Requirements

- Python 3.9+ with `numpy` and `pillow` (`pip install -r scripts/requirements.txt`).
- Morph plays only in **PowerPoint 2019 / Microsoft 365** or **WPS Office**, in Slide Show (`F5`). Older viewers show a fade.

## Workflow

1. **Collect details.** If the user gives nothing or says "freestyle", skip to step 3 (built-in demo: 4 original round mascots).
   - `logo_text` (or `logo_image_path` for a real logo PNG), `brand_tag`, `highlight_text`, `body_text`
   - **1–4 characters**, each optional `image_path` (best: **transparent PNG cut-outs**, any aspect ratio, never stretched). Without an image, an original round mascot is drawn in `color`/`accent`.
   - Only use characters, logos and brand names the user owns or is allowed to use. For well-known brands, use the user's own files rather than drawing look-alikes.

2. **Write `intro_config.json`** (all keys: [assets/example_config.json](assets/example_config.json)). Relative paths are resolved from the config file's folder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_morph_intro_pptx.py --config intro_config.json --output out/Morph_Intro.pptx
   # demo without a config:
   python scripts/generate_morph_intro_pptx.py --output out/demo.pptx
   ```

4. **Check the result:**
   - The script prints `Created <file> (<bytes>, 2 slides)`.
   - If PowerPoint is available (Windows), open it once (no "repair" prompt) and export both slides to PNG/JPG to look at them. The logo must sit on one line on slide 2; shorten `logo_text` if it does not.

5. **Deliver** the `.pptx` and tell the user:
   - Press **F5** and click once to play the reveal.
   - To swap a picture: right-click → **Change Picture → From a File** on **both** slides (slide 1 copies are off-canvas: use the Selection Pane, Alt+F10). Keep the `!!` names or Morph stops matching.

## Config reference

| Key | Default | Notes |
|---|---|---|
| `logo_text` | `mochi pals` | Editable text logo; font size is fitted to one line |
| `logo_image_path` | null | PNG/JPG logo instead of text (transparent PNG best) |
| `logo_hex` / `logo_outline_hex` | `5B3A29` / `FFF7E8` | Logo fill / thin outline |
| `brand_tag` / `badge_hex` | `NEW SERIES` / `E63946` | Rounded badge, top-left |
| `highlight_text` / `highlight_hex` | text / `FFD93D` | Tilted highlight strip (keep it to one line, ~14 CJK or ~30 Latin characters) |
| `body_text` / `text_hex` | text / `3D2B22` | Intro copy, `\n` for a new paragraph, keep under ~120 characters |
| `paper_hex` | `F9F4EA` | Generated paper background (ignored when `background_path` is set) |
| `panel_hex` / `ray_hex` | `F6B48A` / `FFE3C7` | Torn-paper panel and sunburst rays |
| `background_path` | null | Any 16:9 image instead of the paper |
| `minis` | `true` | Small floating copies of the characters at the top |
| `characters[]` | 4 mascots | 1–4 items: `name`, `image_path`, `color`, `accent` |

Chinese and other non-Latin text works (East Asian font: Microsoft YaHei).

## Customising

Positions, rotations, off-canvas start points and how to rebuild the effect by hand in PowerPoint: [references/technique.md](references/technique.md).

## Limits

- 1–4 characters (fan layout tuned for that range); always 2 slides.
- Long logo text is shrunk to fit one line; very long text gets small, so prefer a short logo or a logo image.
- Morph needs PowerPoint 2019+/365 or WPS; Google Slides and Keynote ignore it.
