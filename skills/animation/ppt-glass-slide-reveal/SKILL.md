---
name: ppt-glass-slide-reveal
description: Generate a PowerPoint (.pptx) cinematic "glass slide" colour reveal (高级丝滑的玻璃滑动效果) with native Morph (平滑) - a blurred black-and-white photo behind black cinema bars, then one click slides a slanted glass lens (parallelogram) over the subject that shows the same photo sharp and in full colour, exactly aligned with the photo behind it, while the title, subtitle pill, body text and tags slide in from the side. 2 slides per scene, 1-6 scenes. Use when the user wants a glass-slide / B&W-to-colour Morph reveal, a cinematic photo cover or section opener, or asks to recreate this kind of PPT effect from a video.
---

# Glass Slide Reveal (black & white → colour lens, Morph)

Builds a self-contained 16:9 `.pptx` with **native** PowerPoint objects (no video, no add-ins). Each scene is 2 slides:

- **Slide A:** the photo in **blurred black & white**, slightly darkened, behind black **cinema bars**. The lens and the text wait off-canvas.
- **Slide B (Morph `byObject`):** one click glides the **glass lens** - a slanted parallelogram picture with a thin white edge and soft shadow - in over the subject. Inside the lens the photo is **sharp and in colour, exactly lined up** with the black & white photo behind it, and it stays lined up while the lens moves (the window slides, the photo stays still). The title, subtitle pill, body and tags slide in from the other side at staggered speeds.
- Objects are matched by `!!` names (`!!backdrop`, `!!bar_top`, `!!bar_bottom`, `!!glass_lens`, `!!title`, `!!subtitle`, `!!body`, `!!tag1..3`).
- With several scenes, each new scene starts with a fade, then its own Morph reveal.

## Requirements

- Python 3.9+ with `numpy` and `pillow` (`pip install -r scripts/requirements.txt`).
- Morph plays in **PowerPoint 2019 / Microsoft 365** or **WPS Office**, in Slide Show (`F5`). Older viewers show a fade.

## Workflow

1. **Collect content** per scene: one photo (`image_path`), `title`, `subtitle`, `body`, up to 3 `tags` (e.g. presenter, date). If the user gives nothing or says "freestyle", skip to step 3 (built-in demo with a generated landscape).
   - Pick photos with a clear subject on one side. Set `lens_center` to the subject's horizontal position (0.2–0.8); the text goes on the other side automatically. Use `enter_from: "left"` when the lens sits on the left.
   - Keep `title` short (fitted to one line) and `body` to about 60–90 CJK or 150–220 Latin characters.
   - Only use photos the user owns or may use.

2. **Write `glass_config.json`**: flat keys for one scene, or `{"scenes": [...]}` with shared keys at the top level (see [assets/example_config.json](assets/example_config.json)). Relative paths are resolved from the config file's folder.

3. **Run the generator** from this skill's folder:
   ```bash
   python scripts/generate_glass_slide_pptx.py --config glass_config.json --output out/Glass_Slide_Reveal.pptx
   # demo without a config:
   python scripts/generate_glass_slide_pptx.py --output out/demo.pptx
   ```

4. **Check the result:**
   - The script prints `Created <file> (<bytes>, N slides, M scene(s))`; N must be 2 × M.
   - If PowerPoint is available (Windows), open it once (no "repair" prompt) and export the slides to JPG: the subject should sit inside the lens on slide B, and the tags and subtitle should each be on one line.

5. **Deliver** the `.pptx` and tell the user:
   - Press **F5** and click once per scene to play the reveal.
   - To change the photo, re-run the script with the new `image_path` (the black & white copy and the lens crop are made from it). Editing by hand needs the same picture in 4 places, so re-running is easier.
   - To move the lens by hand: move `!!glass_lens` on slide B **and** adjust its crop (Picture Format → Crop) so the colour lines up again.

## Config reference

| Key | Default | Notes |
|---|---|---|
| `title` | `Golden Fields` | Required. Big title in `accent_hex`, fitted to one line |
| `subtitle` | text | Filled pill under the title (one line) |
| `body` | text | Short paragraph, `\n` for a new paragraph |
| `tags` | 2 tags | 0–3 outline pills at the bottom (presenter, date, place …) |
| `image_path` | null | Photo; null = generated demo landscape. Any size/ratio (centre crop to 16:9) |
| `lens_center` / `lens_width` | `0.70` / `0.34` | Final lens centre and width as fractions of the slide width |
| `slant` | `0.18` | Parallelogram slant (0 = rectangle, max 0.5) |
| `enter_from` | `right` | Side the lens glides in from: `right` or `left` |
| `accent_hex` | `FACC15` | Title, subtitle pill, tag outlines |
| `text_hex` / `pill_text_hex` | `F3F4F6` / `111827` | Body text / text inside the pill |
| `blur` / `darken` | `8` / `0.62` | Backdrop blur radius (0–40 px) and brightness (0.2–1) |
| `letterbox` / `bar_height` | `true` / `0.08` | Black cinema bars and their height (fraction of slide height) |
| `morph_sec` | `1.6` | Morph duration, 0.5–5 s |

Every key can be shared at the top level or set per scene. Chinese text works (East Asian font: Microsoft YaHei).

## Customising

Why the lens is a cropped picture (and not a picture-filled shape), the crop formula and how to build the effect by hand: [references/technique.md](references/technique.md).

## Limits

- 1–6 scenes, one photo each, always 2 slides per scene.
- Very long titles shrink; long bodies can overflow - keep text short.
- Morph needs PowerPoint 2019+/365 or WPS; Google Slides and Keynote show a plain cut or fade.
