# Technique: rotating wheel table of contents

Recreates the "旋转转盘目录动画" idea (a contents page shaped like a turning dial) with plain PowerPoint shapes and the Morph transition.

## 1. Layers (back to front)

1. `!!backdrop` - the photo, full slide.
2. `!!shade` - black rectangle with a top-to-bottom gradient (lighter at the top, darker at the bottom) so white text reads well on the wheel.
3. `!!sector1..N` - the fan. N sectors share 180°, so each one spans 180/N degrees, from left (section 01) to right.
4. `!!ring_outer`, `!!ring_inner` - two rings cut from the same photo (zoomed a little more each, so they read as separate layers) with a soft dark shadow.
5. `!!item1..N` - one text box per section: number (accent colour), title, description, each with a light shadow.
6. `!!hub` - a circle with a white-to-clear gradient, a thin white outline and a shadow (the "frosted glass" look), carrying the contents title.

The wheel centre sits at the bottom centre of the slide (94 % down), so only the upper half of the wheel is visible.

## 2. The trick that makes the fan turn cleanly

Each sector is a freeform drawn inside a square box **as big as the whole wheel and centred on the wheel centre**. Because the box is centred on the wheel:

- resizing the box (slide 1: hub size, slide 2: full size) grows the sector straight out of the hub, and
- rotating the box turns the sector around the wheel centre, like a real dial.

Morph interpolates size and rotation of each `!!sector`, so the fan blooms and turns as one piece. On slide 1 the sectors are also fully transparent (fill and outline), so Morph fades them in while they grow.

By hand: draw one sector with *Edit Points* (or a *Block Arc*), then add an invisible full circle and group it, or simply copy the generated shapes.

## 3. Motion on each click

- **Open:** sectors grow from the hub size to full size and turn from −60° to 0°; the rings turn from ∓`spin_deg` back to 0°; the labels move from below the slide into the middle of their sectors.
- **Focus on section k:** every sector turns by the same angle so section k's centre line points straight up (90°); the rings turn by half that angle in opposite directions; the labels move to their new positions on the circle; section k's sector fill changes to the accent colour. Labels that would fall below the horizon move under the hub instead.
- Morph always takes the short way between two rotations, so stepping from one section to the next is a small turn (e.g. 36° for 5 sections).

## 4. Tips

- 4–5 sections look best; 6 still fits with short titles. 3 sections give wide, generous sectors.
- Keep the labels upright (they are never rotated); only the sectors and rings rotate.
- For a lighter look, lower `shade` and raise `sector_alpha`; for a dark corporate look, use a dark photo, `shade` 0.6 and a brand colour as `accent_hex`.
