---
name: ppt-accordion-cards
description: Generate a PowerPoint (.pptx) accordion card showcase (卡片收缩展示 / 手风琴卡片) with native Morph (平滑) - a row of 3-6 tall rounded cards starts at equal width (number, title running down the card, small rotated subtitle); each click widens the next card into a detail panel with a big number, horizontal title, subtitle and bullet points while the other cards shrink to slim strips. Cards are colour steps of one base colour (monochrome) or photos that are revealed as the card opens. Use when the user has 3-6 parallel points, pillars, steps, values, services or places and wants an elegant expanding-card layout instead of a bullet list, or asks to recreate this kind of PPT effect from a video.
---

# Accordion Cards (expanding card showcase, Morph)

Builds a self-contained 16:9 `.pptx` with **native** PowerPoint shapes (no video, no add-ins):

- **Slide 1 - overview:** 3–6 rounded cards side by side at equal width. Each shows its number (`!!numK`), its title running down the card (Chinese/Japanese stacked top to bottom, Latin turned to read bottom-up) and a small turned subtitle (`!!subK`) at the bottom. Optional small header + heading above the row (`!!heading`).
- **Slides 2..N+1 - one card open each (Morph `byObject`):** card *k* (`!!cardK`) widens into a detail panel with a big number, a horizontal title, the subtitle, a short accent line and up to 5 bullet points; all other cards shrink to slim strips that keep their number and vertical title. The open card's text fades in as it widens; the corner radius stays the same at every width.
- **Optional last slide** (`end_with_overview`) folds everything back to the overview.
- **Card styles:** by default the cards are colour steps of `base_hex` from light to dark (monochrome, like the video); text turns dark or white automatically for contrast. Give a card an `image_path` and it becomes a photo card with a dark veil (`!!veilK`): the photo stays still and more of it is revealed as the card opens.

## Requirements

- Python 3.9+ with `pillow` (`pip install -r scripts/requirements.txt`; only used for photo cards).
- Morph plays in **PowerPoint 2019 / Microsoft 365** or **WPS Office**, in Slide Show (`F5`). Older viewers show a fade.

## Workflow

1. **Collect content:** **3–6 cards**, each with a short `title`, an optional `subtitle` (works best as a short English word or two in capitals) and 1–5 `bullets`; optionally a `header` and `title` for the slide, and a photo per card. If the user gives nothing or says "freestyle", skip to step 3 (built-in 5-card demo).
   - Keep card titles short: about 2–6 CJK or 4–16 Latin characters (they must fit down a slim strip). Keep bullets to one or two lines each.
   - Pick `bg_hex` / `base_hex` from the user's brand or theme; muted colours (sage, slate, navy, sand) look most like the original.
   - Only use photos the user owns or may use.

2. **Write `accordion_config.json`** (see [assets/example_config.json](assets/example_config.json)). Relative paths are resolved from the config file's folder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_accordion_pptx.py --config accordion_config.json --output out/Accordion_Cards.pptx
   # demo without a config:
   python scripts/generate_accordion_pptx.py --output out/demo.pptx
   ```

4. **Check the result:**
   - The script prints `Created <file> (<bytes>, N slides, M cards)`; N must be M + 1 (or M + 2 with `end_with_overview`).
   - If PowerPoint is available (Windows), open it once (no "repair" prompt) and export the slides to JPG: every strip title must fit inside its strip, and in the open panel the bullets must stay inside the card.

5. **Deliver** the `.pptx` and tell the user:
   - Press **F5** and click: each click opens the next card.
   - To edit text by hand, change it on every slide where that card appears (or re-run the script). To change a colour, select the same `!!cardK` on each slide.
   - A cover page should come first in a full presentation; design it freely.

## Config reference

| Key | Default | Notes |
|---|---|---|
| `cards` | 5 demo cards | 3–6 `{title, subtitle, bullets, image_path}` (or plain title strings) |
| `header` / `title` | "" / "" | Small spaced line and heading above the cards ("" = none) |
| `bg_hex` | `DDE3E0` | Slide background |
| `base_hex` | `3F5B52` | Darkest card colour; the others are lighter steps of it |
| `card_hexes` | null | One explicit colour per card instead of the steps |
| `header_hex` / `accent_hex` | auto | Heading colour (from the background) / accent line + bullet dots (base colour on light cards, yellow on dark cards) |
| `strip_width` | `0.075` | Width of a collapsed card, fraction of the slide width (0.04–0.12) |
| `corner` | `0.16` | Corner radius in inches, the same at every card width (0–0.5) |
| `title_motion` | `fade` | `fade` cross-fades the vertical title into the panel title; `rotate` turns Latin titles from vertical to horizontal (CJK titles always fade) |
| `end_with_overview` | `false` | Add a last slide that folds back to equal widths |
| `morph_sec` | `1.0` | Morph duration (0.3–5 s) |
| `auto_advance_sec` | `null` | Advance automatically after N seconds |

See [references/technique.md](references/technique.md) for how the effect is built and how to rebuild it by hand.
