---
name: ppt-vertical-scroll-gallery
description: Generate a PowerPoint (.pptx) vertical-scroll photo and text gallery (动态图文逐个滑入出场 / 元素向上平滑移动) with native Morph (平滑) - one slide per item (3-8); on each click the text block scrolls up and out while the next one rises in from below in layers, the big rounded photo card flies up and the next card in the queue on the right grows into its place, a timeline on the left fills up to the next marker, and the blurred photo background cross-fades. Use when the user wants an animated photo + text showcase (travel stops, products, projects, milestones, team members, case studies), a scrolling card gallery or timeline deck, or asks to recreate this kind of PPT effect from a video.
---

# Vertical Scroll Gallery (text scrolls up, cards queue, Morph)

Builds a self-contained 16:9 `.pptx` with **native** PowerPoint objects (no video, no add-ins). One slide per item:

- **Background:** a soft, blurred and slightly darkened copy of the current item's photo (slide background), under a black → clear left-to-right gradient (`!!scrim`) so the text on the left stays readable. It cross-fades on every click.
- **Text block (left):** title, accent subtitle, body and up to 3 tag pills (`!!tK_title`, `!!tK_subtitle`, `!!tK_body`, `!!tK_tag1..3`), centred on the big card. Earlier items wait above the slide and later items below it, with each layer spaced a little further, so on the click the old block scrolls up and out and the new one rises in **layer by layer** (parallax).
- **Photo cards (right):** rounded 3:4 picture cards (`!!card1..N`) with a white border, shadow and reflection. The current card is the big hero; the next cards queue to its right, smaller and running off the slide; earlier cards have flown up above it.
- **Timeline (far left):** a rail (`!!rail`) with one marker per item (`!!marker1..N`: dot, heart or diamond) and an accent progress bar (`!!rail_fill`) that grows to the current marker, which is larger and lit; `!!counter` shows `02 / 04`.
- **Morph `byObject`** on slides 2..N moves all of the above in one smooth step.

## Requirements

- Python 3.9+ with `numpy` and `pillow` (`pip install -r scripts/requirements.txt`).
- Morph plays in **PowerPoint 2019 / Microsoft 365** or **WPS Office**, in Slide Show (`F5`). Older viewers show a fade.

## Workflow

1. **Collect content:** **3–8 items**, each with a `title`, optional `subtitle`, `body` and up to 3 `tags`, plus one photo (`image_path`). If the user gives nothing or says "freestyle", skip to step 3 (built-in 4-item demo with generated landscapes).
   - Keep titles short (fitted to one line; about 2–8 CJK or 6–18 Latin characters), subtitles to one line and bodies to 2–3 lines (about 40–60 CJK or 90–140 Latin characters). The first tag is a filled accent pill, the rest are outlines.
   - Photos are centre-cropped to 3:4 portrait for the cards and to 16:9 for the background, so keep the subject near the centre.
   - Only use photos the user owns or may use.

2. **Write `gallery_config.json`** (see [assets/example_config.json](assets/example_config.json)). Relative paths are resolved from the config file's folder; `image_path: null` gives a generated placeholder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_scroll_gallery_pptx.py --config gallery_config.json --output out/Vertical_Scroll_Gallery.pptx
   # demo without a config:
   python scripts/generate_scroll_gallery_pptx.py --output out/demo.pptx
   ```

4. **Check the result:**
   - The script prints `Created <file> (<bytes>, N slides)`; N must equal the number of items.
   - If PowerPoint is available (Windows), open it once (no "repair" prompt) and export the slides to JPG: on each slide the title and subtitle must be on one line, the body must not run into the big card, and the tags must sit on one row.

5. **Deliver** the `.pptx` and tell the user:
   - Press **F5** and click to scroll from item to item (or set `auto_advance_sec` for a looping show).
   - Each item's text and card exist on **every** slide (most of them off the slide edges), which is what Morph needs. To change text by hand, edit that item on every slide, or simply re-run the script.
   - A cover page should come first in a full presentation; design it freely.

## Config reference

| Key | Default | Notes |
|---|---|---|
| `items` | 4 demo items | 3–8 `{title, subtitle, body, tags, image_path}`; `\n` in `body` starts a new paragraph |
| `accent_hex` | `FACC15` | Subtitle, first tag, progress bar, current marker |
| `text_hex` / `body_hex` | `FFFFFF` / `D1D5DB` | Title + tags / body text |
| `marker` | `dot` | Timeline marker shape: `dot`, `heart` or `diamond` |
| `bg_blur` / `bg_brightness` | `6` / `0.8` | Background blur radius (0–40 px, 0 = sharp) and brightness (0.3–1.2) |
| `scrim` | `0.85` | Darkness of the gradient at the left edge (0–1) |
| `card_border_hex` / `reflection` | `FFFFFF` / `true` | Card border colour / mirror reflection under the cards |
| `counter` | `true` | `01 / 04` under the timeline |
| `morph_sec` | `1.2` | Morph duration (0.3–5 s) |
| `auto_advance_sec` | `null` | Advance automatically after N seconds |

See [references/technique.md](references/technique.md) for how the effect is built and how to rebuild it by hand.
