# Technique: curved panoramic carousel

The look comes from a common Chinese PPT tutorial ("PPT图片太多？这样轮播太高级了！"): many photos on one theme shown as a smooth carousel on a curved "cinema screen". It is all native PowerPoint, so every part can be edited.

## 1. The curved screen

- Two black freeform shapes cover the top and bottom of the slide. Their inner edge is a quadratic Bézier: deeper in the middle (`band_center`, default 24 % of the slide height) and shallower at the left and right edges (`band_edge`, 13 %). The open window is shorter in the middle and taller at the sides, so a flat photo row looks like it is wrapped on a curved screen.
- The Bézier control point is `2·center − edge`, so the curve passes exactly through `band_center` in the middle.
- A **Glow** effect (Shape Format → Shape Effects → Glow, default 30 pt, white, 40 % transparency) on both bands gives the soft light along the curve. It is only visible on the photo side, because the outer side is black slide background anyway.
- By hand: Insert → Shapes → Freeform, or draw a rectangle and use *Edit Points* to pull the middle of the inner edge inward, then mirror it for the bottom.

## 2. The photo row

- Each photo is a separate picture, centre-cropped to the same size (`card_width` × slide height) and laid out in one row with a small gap.
- On slide *k*, card *k* is centred: `x_i = W/2 − card/2 + (i − k)·(card + gap)`. Every slide holds **all** cards, most of them off-canvas.
- Two black → transparent gradient rectangles at the sides dim the neighbouring cards, so the centre photo stands out but the row still reads as continuous.
- Separate cards (instead of one stitched picture) keep each photo swappable via *Change Picture*, and Morph still moves them together because each keeps its own `!!` name.

## 3. Morph

- Slides 2..N use the Morph transition with option *Objects* (`p159:morph option="byObject"`), duration about 1.2 s.
- Objects whose names start with `!!` and match between slides are paired, so `!!photo3` on slide 2 glides to its new position on slide 3. Objects that do not move (bands, title, counter frame) stay perfectly still.
- `!!caption` keeps its name but changes its text, so Morph cross-fades the old caption into the new one.
- Slide 1 has no transition. With `auto_advance_sec` every slide also gets `advTm`, which makes a hands-free loop when the show is set to *Loop continuously until Esc*.

## 4. Tips

- 4–8 photos feel best; with more than 8, consider splitting into two carousels.
- Use photos with similar brightness and colour so the glide feels smooth.
- For a wider panorama feeling, lower `card_width` to 0.55–0.6 so more of the neighbours show; for a single big photo per slide, use `card_width: 1` (the side fades are then left out).
