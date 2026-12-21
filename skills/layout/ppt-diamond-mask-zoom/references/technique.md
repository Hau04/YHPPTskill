# Technique: frosted diamond-window mask + slow zoom

## Layer stack (bottom → top)

| # | Shape | Notes |
|---|---|---|
| 2 | `Background Photo` | Full-bleed picture, 16:9 centre crop, JPEG ≤ 1920 px |
| 3 | `Frosted Mask` | One freeform: slide rectangle + 6 diamond sub-paths, solid fill `mask_hex`, alpha = 1 − `mask_transparency` |
| 10–15 | `Window Border n` | Diamond outlines (white, `window_border_pt`), no fill |
| 19 | `Accent Diamond` | Small outline in `accent_hex`, next to the windows on the text side |
| 20–24 | Label, Title, Accent Rule, Subtitle, Body | Text on the opposite side |

## Why the holes work

A `custGeom` with several sub-paths is filled with the even-odd rule in PowerPoint: the outer rectangle is filled and each closed diamond inside it becomes a hole. In PowerPoint by hand: draw a full-slide rectangle, draw 6 rotated squares (45°), select the rectangle **first**, then the squares, **Shape Format → Merge Shapes → Combine** (组合) or **Subtract** (剪除). Set the fill to white, transparency 20%, no line.

## Diamond lattice

- Half-diagonal `R = 1,200,000` EMU (≈ 1.31 in), gap `120,000` EMU between neighbours.
- Cells lie on a diagonal lattice with step `a = R + GAP/√2`; cell (i, j) has its centre at `(x0 + i·a, y0 + j·a)`.
- Pattern `(1,-1) (3,-1) (0,0) (2,0) (1,1) (3,1)` gives two rows of two windows with two windows in the middle row offset half a step (a staggered "W").
- `x0` is chosen so the outermost window sits `MARGIN = 450,000` EMU from the slide edge; `side = left` mirrors the x positions.

## Zoom animation (Grow/Shrink emphasis)

`presetClass="emph" presetID="6"`, `nodeType="withEffect"` inside the slide's main sequence, so it starts with the slide:

```xml
<p:animScale>
  <p:cBhvr><p:cTn id="6" dur="10000" fill="hold"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr>
  <p:by x="112000" y="112000"/>
</p:animScale>
```

`by` is in 1/1000 percent (112% → 112000). `fill="hold"` keeps the zoomed size until the slide ends. By hand: select the photo → **Animations → Grow/Shrink** → Effect Options → Custom 112% → Start *With Previous*, Duration 10.00.

## Variations

- Darker mood: `mask_hex` `111827`, `mask_transparency` 0.35, `text_hex` `F9FAFB`.
- Calmer motion: `zoom_percent` 106, `zoom_duration_sec` 15.
- Colour-match the accent to the photo (forest green, lake blue, sunset orange).
