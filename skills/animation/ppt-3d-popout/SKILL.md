---
name: ppt-3d-popout
description: Generate a PowerPoint (.pptx) deck with the viral "3D pop-out" effect - a PowerPoint-window stage that tilts back in 3D perspective while characters pop out of it, one per slide, with native Morph (平滑) transitions. Use when the user asks for a 3D pop-out PPT, a Morph character/team showcase, a tilting-stage slide deck, or wants to recreate this animation from a video.
---

# 3D Character Pop-Out PPT

Builds a self-contained 16:9 `.pptx` with **native** PowerPoint effects (no video, no add-ins):

- **3D perspective tilt** on the "stage" (a picture of a PowerPoint window), Y rotation 290°, perspective 60°.
- **Morph transitions** (`byObject`) wired with `!!` names, so the stage, characters and info card glide between slides.
- **Cover slide first (required, free design)** → flat window with all characters → one slide per character popping out (left/right alternating) with an info card → finale with everyone.

The script makes characters + 2 slides; with the cover the finished deck has **characters + 3**.

## Requirements

- Python 3.9+ with `matplotlib` and `numpy` (`pip install -r scripts/requirements.txt`). Pillow comes with matplotlib.
- The Morph animation plays only in **PowerPoint 2019 / Microsoft 365** or **WPS Office**, in Slide Show (`F5`). Older viewers show a fade instead.

## Workflow

1. **Collect deck details.** If the user says "freestyle" or gives nothing, skip to step 3 and use the built-in demo (NOVA, KAI, ARIA).
   - `deck_title` (shown on the window title bar and the finale card)
   - **2–4 characters**, each: `name` (required), `role`, `tagline`, `bio`, `accent_hex`, `primary_hex`, optional `image_path`
   - optional `background_path` (16:9 image; a night cityscape is generated when omitted)
   - Character images work best as **transparent PNG cut-outs** (people, mascots, products). Any aspect ratio is fine; they are fitted without stretching.

2. **Write `deck_config.json`** (schema and an example: [assets/example_config.json](assets/example_config.json)). Relative image paths are resolved from the config file's folder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_3d_popout_pptx.py --config deck_config.json --output out/3D_PopOut_Showcase.pptx
   # demo deck without a config:
   python scripts/generate_3d_popout_pptx.py --output out/demo.pptx
   ```

4. **Add a cover slide as the first page (required).** The script does not make it; the design is flexible:
   - e.g. the background image full-bleed with the deck title, a logo, or the user's own cover.
   - Insert it before the flat-window slide (PowerPoint, or python-pptx by moving the new slide's id to the top of `sldIdLst`). The cover needs no transition.
   - Nice option (as in the preview): put the same stage picture on the cover, zoomed in so only the background shows, name it `!!ui_frame`, and set Morph on the flat-window slide - the window then zooms out on the first click.

5. **Check the result** before handing it over:
   - The script prints `Created <file> (<bytes>, <n> slides)`; that count must be characters + 2, and characters + 3 after adding the cover.
   - If PowerPoint is available (Windows), open it once and confirm there is no "repair" prompt; optionally export slide PNGs to look at them.

6. **Deliver** the `.pptx` and tell the user:
   - Press **F5** to see the animation (Morph only runs in Slide Show).
   - To swap a character later: right-click it → **Change Picture → From a File**. Do not rename shapes starting with `!!` or Morph matching breaks.

## Config reference

| Key | Type | Default | Notes |
|---|---|---|---|
| `deck_title` | string | `NEXUS SQUAD` | Title bar + finale heading |
| `finale_subtitle` | string | `3D PERSPECTIVE MORPH SHOWCASE` | Finale card, line 2 |
| `finale_note` | string | swap-picture hint | Finale card, line 3 |
| `background_path` | path / null | generated cityscape | Any image format; stretched to 16:9 |
| `characters[].name` | string | **required** | Also drawn on generated robots (first 8 chars) |
| `characters[].role` | string | `""` | Card title: `NAME  \|  ROLE` |
| `characters[].tagline` | string | `""` | Card line 2 |
| `characters[].bio` | string | `""` | Card body, keep under ~180 characters |
| `characters[].accent_hex` | hex | `38BDF8` | Card border/title colour, `#` optional |
| `characters[].primary_hex` | hex | `#2563EB` | Body colour of generated robots |
| `characters[].image_path` | path / null | generated robot | PNG/JPG/WebP; transparent PNG recommended |

Text is XML-escaped automatically (`&`, `<`, `>` are safe). Chinese and other non-Latin text works in the slides; on the generated robot badges it needs a CJK font on the machine (Microsoft YaHei on Windows is picked up automatically).

## Customising the animation

How the effect is built (3D camera XML, Morph naming rules, positions per slide) and how to recreate it by hand in PowerPoint is in [references/technique.md](references/technique.md). Read it before changing layouts, adding slides, or porting the effect into another deck.

## Limits

- 2–4 characters (layouts are tuned for that range).
- The stage is a **picture** of a PowerPoint window (needed for the tilt); its contents are not editable slides.
- Morph needs PowerPoint 2019+/365 or WPS; Google Slides and Keynote ignore it.
