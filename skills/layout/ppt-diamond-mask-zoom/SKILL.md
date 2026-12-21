---
name: ppt-diamond-mask-zoom
description: Generate PowerPoint (.pptx) "one photo + one paragraph" slides with a frosted diamond-window mask - a full-bleed photo under a 20%-transparent off-white overlay with 6 staggered 45° diamond cut-outs that show the photo sharp, title / English label / subtitle / body text on the other side, and a slow native Grow/Shrink (放大/缩小) zoom on the photo (100→112% over 10 s, starts automatically). Use when the user wants an elegant photo-and-text layout, a magazine or travel/nature style slide, a 菱形镂空 / 磨砂蒙版 / 一图一文 layout, or asks to recreate this layout from a video.
---

# Diamond Mask Zoom (one photo + one paragraph)

Builds a self-contained 16:9 `.pptx`, one slide per photo, using only **native** PowerPoint objects:

- **Photo** (full-bleed, centre-cropped to 16:9) at the bottom with a **Grow/Shrink** emphasis effect, *With Previous*, so it slowly zooms in as soon as the slide appears.
- **Frosted mask:** one freeform shape (`custGeom`) covering the whole slide, filled off-white at 20% transparency, with **6 diamond holes** on one side. The photo shows sharp through the holes and soft through the mask.
- Thin white outlines around each window and a small accent diamond outline.
- **Text** on the other side: small spaced-out label, big title (font size fitted to one line), short accent line, subtitle and body paragraph. All text is editable.
- Slides after the first get a Fade transition. `side` alternates right/left unless set.

## Requirements

- Python 3.9+ with `numpy` and `pillow` (`pip install -r scripts/requirements.txt`).
- The zoom plays in PowerPoint 2010+ / Microsoft 365 and WPS in Slide Show (`F5`). The layout itself works everywhere.

## Workflow

1. **Collect content.** For each slide: one photo (`image_path`) plus `title`, `label`, `subtitle`, `body`. If the user gives nothing or says "freestyle", skip to step 3 (built-in demo with a generated misty-ridge photo).
   - Best photos: landscape, with the subject on the window side; any size or ratio works (centre crop).
   - Keep `body` to about 60–90 CJK or 200–260 Latin characters so it stays a short paragraph.
   - Only use photos the user owns or may use.

2. **Write `diamond_config.json`.** Flat keys for one slide, or `{"slides": [...]}` with shared keys at the top level (see [assets/example_config.json](assets/example_config.json)). Relative paths are resolved from the config file's folder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_diamond_mask_pptx.py --config diamond_config.json --output out/Diamond_Mask.pptx
   # demo without a config:
   python scripts/generate_diamond_mask_pptx.py --output out/demo.pptx
   ```

4. **Check the result:**
   - The script prints `Created <file> (<bytes>, N slides)`.
   - If PowerPoint is available (Windows), open it once (no "repair" prompt), export the slides to JPG and look: the photo shows in every diamond, the title is on one line, the body does not run into the bottom edge.

5. **Deliver** the `.pptx` and tell the user:
   - Press **F5**; the photo starts zooming by itself.
   - To swap a photo, right-click it → **Change Picture → From a File**. This keeps the zoom animation (deleting and re-inserting the picture loses it). The mask can be selected with the Selection Pane (Alt+F10) if it is in the way.

## Config reference

| Key | Default | Notes |
|---|---|---|
| `title` | `Misty Highlands` | Big title, font size fitted to one line |
| `label` | `NATURE · 01` | Small spaced label above the title (e.g. English name) |
| `subtitle` | text | One line under the accent rule |
| `body` | text | Short paragraph, `\n` for a new paragraph |
| `image_path` | null | Photo; null = generated misty-ridge demo photo |
| `side` | alternate | `right` = windows right, text left; `left` = mirrored |
| `mask_hex` / `mask_transparency` | `FFFFFF` / `0.20` | Overlay colour and transparency (0–0.99) |
| `accent_hex` / `text_hex` | `2F6B4F` / `1F2937` | Label, rule and accent diamond / title and body |
| `window_border_pt` | `1.75` | White outline around each window, 0 = none |
| `zoom_percent` | `112` | 100–200; 100 = no zoom |
| `zoom_duration_sec` | `10` | 0.5–60 |

Every key can be set at the top level (shared) or per slide. Chinese text works (East Asian font: Microsoft YaHei).

## Customising

Window geometry, the mask path, the zoom XML and how to build the layout by hand in PowerPoint: [references/technique.md](references/technique.md).

## Limits

- Always 6 windows in a fixed staggered pattern; one photo per slide.
- Very long titles shrink to fit and long bodies can overflow; keep text short (this is a "one photo, one paragraph" layout).
- The zoom scales the photo from its centre, so the photo edges never show; zooms above ~130% look blurry on small photos.
