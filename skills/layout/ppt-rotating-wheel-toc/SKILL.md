---
name: ppt-rotating-wheel-toc
description: Generate a PowerPoint (.pptx) rotating wheel table of contents (旋转转盘目录动画 / 目录页) with native Morph (平滑) - a half wheel rises from the bottom of a dimmed photo backdrop with a frosted "Contents" hub, two photo rings and a fan of translucent sectors, one per section (3-6). One click counter-rotates the rings, blooms the fan out of the hub and flies each section label into its sector; optional focus slides then turn the dial so each section in turn sits at the top, highlighted, as section dividers. Use when the user wants a rotating / circular / dial agenda, a contents (目录) page that is not a plain text list, animated section dividers, or asks to recreate this kind of PPT effect from a video.
---

# Rotating Wheel TOC (dial contents page, Morph)

Builds a self-contained 16:9 `.pptx` with **native** PowerPoint objects (no video, no add-ins):

- **Slide 1 - closed:** a dimmed photo backdrop (`!!backdrop` + gradient `!!shade`), a frosted round hub with the contents title (`!!hub`) at the bottom centre, and two photo rings around it (`!!ring_inner`, `!!ring_outer`) turned by ±`spin_deg`. The sectors are folded up inside the hub and invisible; the section labels wait below the slide.
- **Slide 2 - open (Morph `byObject`):** the rings counter-rotate back into place, the fan of translucent sectors (`!!sector1..N`, editable freeform shapes) grows and turns out of the hub, and each label (`!!item1..N`: number, title, short description) flies out into its sector.
- **Focus slides 3..N+2 (optional, `focus_slides`):** the whole dial turns so section *k* sits at the top with its sector filled in the accent colour; sections that turn below the horizon tuck away under the hub. Put each focus slide in front of its part of the talk (or keep them together as a "tour" of the agenda).

## Requirements

- Python 3.9+ with `numpy` and `pillow` (`pip install -r scripts/requirements.txt`).
- Morph plays in **PowerPoint 2019 / Microsoft 365** or **WPS Office**, in Slide Show (`F5`). Older viewers show a fade.

## Workflow

1. **Collect content:** the hub title (e.g. `目录` / `Contents`) and an optional small subtitle (`CONTENTS`, `AGENDA`, a date), then **3–6 sections**, each with a short `title` and an optional one-line `desc`. A backdrop photo is optional. If the user gives nothing or says "freestyle", skip to step 3 (built-in 5-section demo with a generated mountain landscape).
   - Keep titles to about 2–6 CJK or 6–14 Latin characters and descriptions to about 12 CJK or 30 Latin characters; longer text is shrunk to fit the sector.
   - A calm landscape with its main subject in the upper middle works best: the wheel covers the lower half.
   - Only use photos the user owns or may use.

2. **Write `toc_config.json`** (see [assets/example_config.json](assets/example_config.json)). Relative paths are resolved from the config file's folder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_wheel_toc_pptx.py --config toc_config.json --output out/Rotating_Wheel_TOC.pptx
   # demo without a config:
   python scripts/generate_wheel_toc_pptx.py --output out/demo.pptx
   ```

4. **Check the result:**
   - The script prints `Created <file> (<bytes>, N slides, M sections)`; N must be 2 + M with `focus_slides`, otherwise 2.
   - If PowerPoint is available (Windows), open it once (no "repair" prompt) and export the slides to JPG: on slide 2 every label must sit inside its own sector on one line per row; on focus slide *k* section *k* is at the top and highlighted.

5. **Deliver** the `.pptx` and tell the user:
   - Press **F5** and click: the first click opens the wheel, each further click turns the dial to the next section.
   - To use it as section dividers, drag each focus slide in front of its part of the talk; Morph still works as long as the slide before it is another wheel slide (from any other slide it plays as a fade-in).
   - Text can be edited directly in each `!!item` box, but edit the **same** item on every wheel slide (or re-run the script) so the labels do not change during the Morph.

## Config reference

| Key | Default | Notes |
|---|---|---|
| `hub_title` / `hub_subtitle` | `Contents` / `AGENDA` | Hub text (title fitted to the hub; subtitle "" = hide) |
| `sections` | 5 demo sections | 3–6 items `{"title", "desc"}` (or plain strings); numbered 01, 02 … automatically |
| `image_path` | null | Backdrop photo, any size/ratio (centre crop to 16:9); null = generated landscape. The two rings are cut from the same photo |
| `accent_hex` | `FACC15` | Section numbers and the highlighted sector |
| `text_hex` / `desc_hex` | `FFFFFF` / `E5E7EB` | Titles / descriptions and hub subtitle |
| `shade` | `0.45` | Darkness of the overlay on the backdrop (0–0.9) |
| `sector_alpha` | `0.16` | White fill opacity of the sectors (0–0.8) |
| `focus_slides` | `true` | Add one "dial turned to section k" slide per section |
| `spin_deg` | `90` | How far the rings counter-rotate on the first click (0–360) |
| `morph_sec` | `1.6` | Morph duration (0.3–5 s) |
| `auto_advance_sec` | `null` | Advance automatically after N seconds |

## Design notes

- A **cover page** is still needed as the first page of a full presentation; the wheel is the contents page that follows it. Design the cover freely in any style.
- See [references/technique.md](references/technique.md) for how the effect is built and how to rebuild or tweak it by hand.
