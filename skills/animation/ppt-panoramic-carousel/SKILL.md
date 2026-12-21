---
name: ppt-panoramic-carousel
description: Generate a PowerPoint (.pptx) curved panoramic photo carousel (PPT图片太多？这样轮播太高级了 / 弧形全景轮播) with native Morph (平滑) - black top and bottom frames with a concave curve and a soft white glow turn the slide into a curved cinema screen, all photos sit side by side in one long row behind it, and each click glides the row to the next photo while the title, subtitles and frame stay fixed and the caption changes. One slide per photo, 3-12 photos. Use when the user has many photos on one theme (travel, events, products, portfolio, team), wants a smooth photo carousel / filmstrip / gallery slide, or asks to recreate this kind of PPT effect from a video.
---

# Panoramic Carousel (curved screen + Morph photo glide)

Builds a self-contained 16:9 `.pptx` with **native** PowerPoint objects (no video, no add-ins). One slide per photo:

- **Curved screen:** two black frames (`!!band_top`, `!!band_bottom`) whose inner edges curve inward (deeper in the middle, shallower at the sides), with a soft white **glow** along the curve. They are editable freeform shapes, not a picture.
- **Photo row:** every photo is its own picture card (`!!photo1..N`) placed side by side. On slide *k* the row is shifted so photo *k* is centred; the neighbours peek in at the sides behind a dark fade (`!!fade_left`, `!!fade_right`).
- **Morph `byObject`** on slides 2..N glides the whole row by one card per click. The frames, the title (`!!title`), `!!en_subtitle`, `!!subtitle` and the page counter (`!!counter`) stay where they are; the caption (`!!caption`) changes per photo.

## Requirements

- Python 3.9+ with `numpy` and `pillow` (`pip install -r scripts/requirements.txt`).
- Morph plays in **PowerPoint 2019 / Microsoft 365** or **WPS Office**, in Slide Show (`F5`). Older viewers show a fade.

## Workflow

1. **Collect content:** a short `title`, optional `en_subtitle` (small spaced capitals) and `subtitle`, then **3–12 photos** on one theme, each with an optional one-line `caption`. If the user gives nothing or says "freestyle", skip to step 3 (built-in 4-photo demo with generated landscapes).
   - Landscape photos with the subject near the centre work best: each photo is centre-cropped to the card shape (about 1.24 : 1 at the default `card_width` 0.7), and the curved frames cover a little of the top and bottom.
   - Keep captions to about 30–40 CJK or 70–90 Latin characters.
   - Only use photos the user owns or may use.

2. **Write `carousel_config.json`** (see [assets/example_config.json](assets/example_config.json)). Relative paths are resolved from the config file's folder. A photo can be a plain path string or `{"image_path": ..., "caption": ...}`; `image_path: null` gives a generated placeholder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_carousel_pptx.py --config carousel_config.json --output out/Panoramic_Carousel.pptx
   # demo without a config:
   python scripts/generate_carousel_pptx.py --output out/demo.pptx
   ```

4. **Check the result:**
   - The script prints `Created <file> (<bytes>, N slides)`; N must equal the number of photos.
   - If PowerPoint is available (Windows), open it once (no "repair" prompt) and export the slides to JPG: photo *k* should be centred on slide *k*, the title should sit in the top band, and the caption in the bottom band.

5. **Deliver** the `.pptx` and tell the user:
   - Press **F5** and click to glide from photo to photo (or set `auto_advance_sec` for a looping kiosk show).
   - To swap a photo by hand: right-click `!!photoK` → *Change Picture* on **every** slide (it is the same card on each slide), or simply re-run the script.
   - To add a photo, re-run the script; the row positions are computed for you.

## Config reference

| Key | Default | Notes |
|---|---|---|
| `title` | `Around the World` | Required. Big title in `title_hex`, fitted to one line |
| `en_subtitle` / `subtitle` | text | Small spaced line and a normal subtitle under the title ("" = hide) |
| `photos` | `[]` | 3–12 photos (path or `{image_path, caption}`); empty = built-in demo |
| `caption` | text | Default caption for photos without their own |
| `title_hex` / `text_hex` / `sub_hex` | `FACC15` / `F8FAFC` / `CBD5E1` | Title / subtitle + caption / English subtitle + counter |
| `card_width` / `gap` | `0.70` / `0.015` | Photo card width and gap, fractions of the slide width (`1` = one full-screen photo per slide, no peeking neighbours) |
| `band_center` / `band_edge` | `0.24` / `0.13` | Black frame depth in the middle and at the sides (fraction of slide height). The bigger the difference, the stronger the curve; equal = straight bars |
| `glow_pt` / `glow_hex` / `glow_alpha` | `30` / `FFFFFF` / `0.6` | Soft glow on the curved edges (`0` = none) |
| `vignette` | `true` | Dark fade over the neighbouring photos at the sides |
| `counter` | `true` | `01 / 04` in the bottom-right corner |
| `morph_sec` | `1.2` | Morph duration (0.3–5 s) |
| `auto_advance_sec` | `null` | Advance automatically after N seconds |

## Design notes

- A **cover page** is still needed as the first page of a full presentation; this skill builds the carousel section. Add the cover in your own design (any style) before it.
- The carousel works best as one section with one theme. For several themes, make several carousels (one deck per theme, or merge them) and put a section title in between.
- See [references/technique.md](references/technique.md) for how the effect is built and how to recreate it by hand in PowerPoint.
