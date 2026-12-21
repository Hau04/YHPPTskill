# Technique: glass slide colour reveal

## Layer stack (bottom → top, same on slide A and B)

| id | Name | Object |
|---|---|---|
| 2 | `!!backdrop` | Full-bleed picture: the photo in grayscale, Gaussian-blurred (`blur`), darkened (`darken`) |
| 3, 4 | `!!bar_top`, `!!bar_bottom` | Black rectangles, `bar_height` × slide height (when `letterbox`) |
| 5 | `!!glass_lens` | **Picture** (`p:pic`) of the colour photo, geometry `parallelogram` (`adj` = `slant` × 100000), white 1.25 pt edge at 55 %, soft outer shadow |
| 6–11 | `!!title`, `!!subtitle`, `!!body`, `!!tag1..3` | Text; on slide A pushed off-canvas by 1.0 / 1.12 / 1.26 / 1.4+ × the column width, so they arrive at different speeds |

Slide B has `<p159:morph option="byObject"/>` (fallback: fade). The first slide of a later scene gets a fade instead of Morph.

## Why a cropped picture

Three ways to fill the lens were rendered frame by frame from PowerPoint's own video export:

| Lens | During Morph |
|---|---|
| Shape with picture fill (`p:sp` + `a:blipFill`) | The colour image slides **with** the lens and only lines up at the end |
| Shape with "slide background fill" (`useBgFill`), colour photo as slide background | Same: Morph moves a snapshot of the shape |
| **Picture object (`p:pic`) with a different crop on each slide** | **Correct:** Morph animates the crop, so the photo stays still and the window moves |

So the lens must be a `p:pic` whose crop (`a:srcRect`) on each slide is exactly the part of the photo it covers.

## Crop formula

The lens picture is the colour photo (1920 × 1080) with black padding of `pad` on the left and right, so the crop never leaves the picture when the lens starts off-canvas. With slide width `W`, lens box `x, y, cx, cy` (EMU) and `pad` in EMU:

```
l = (x + pad) / (W + 2·pad)          r = (W + pad − x − cx) / (W + 2·pad)
t = y / H                             b = (H − y − cy) / H        (× 100000 in srcRect)
```

`pad ≥ cx + 400000` EMU covers the off-canvas start position (`W + 250000` or `−cx − 250000`). The padding is only ever visible off-canvas.

## By hand in PowerPoint

1. Slide A: insert the photo full-bleed, Picture Color → Saturation 0 %, Artistic Effects → Blur; add black bars.
2. Insert the photo again on top, full-bleed. Crop → Crop to Shape → Parallelogram, then drag the crop handles inwards to a tall strip. Move the strip off the slide.
3. Duplicate the slide (slide B). Move the strip onto the subject **using the crop tool** (drag the picture inside the crop frame back so it matches the photo behind), add the text, set Transitions → Morph (Objects).

## Variations

- Calmer: `morph_sec` 2.5, `slant` 0.1.
- No bars: `letterbox: false` (the lens then runs the full slide height).
- Warmer black & white: lower `darken` to 0.5 and use a warm `accent_hex` like `F59E0B`.
