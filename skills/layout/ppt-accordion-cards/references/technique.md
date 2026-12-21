# Technique: accordion cards

From a common Chinese PPT tutorial ("卡片收缩展示PPT"): several parallel points shown as tall cards; one card at a time opens into a detail panel while the others fold into strips. Only Morph is used.

## 1. Geometry

- The cards fill the width between two side margins with a fixed gap. On the overview all widths are equal.
- When card *k* is open, every other card has the strip width (`strip_width` × slide width) and card *k* takes all the remaining width, so the row always ends at the same right margin and nothing jumps.
- A rounded rectangle's corner setting is relative to its shorter side, so a slim strip and a wide panel would get very different corners. The generator sets the corner value per shape so the real radius (`corner`, in inches) is the same everywhere; Morph then only changes the width.

## 2. Text on the cards

| State | Number | Title | Subtitle | Bullets |
|---|---|---|---|---|
| Overview / strip | centred at the top | down the card: stacked characters (CJK, vertical text) or turned 270° (Latin) | turned 270° at the bottom | - |
| Open panel | large, top left | horizontal, fitted to the panel | horizontal under the title, spaced capitals | accent dots, 135 % line spacing |

- The number and subtitle keep the same `!!` name in both states, so Morph moves, resizes and turns them.
- The title uses **different names** in the two states by default (`!!vtitleK` on strips, `!!titleK` on the panel), so Morph cross-fades it. Morphing vertical CJK text into horizontal text scrambles the characters mid-way, and Latin titles break into separately flying words; the cross-fade is cleaner. `title_motion: "rotate"` keeps one name for Latin titles so they visibly turn.
- Bullets and the accent line exist only on the open panel, so they fade in and out.

## 3. Colours

- Monochrome steps: card *i* of *n* is `base_hex` mixed towards white by 78 % × (1 − i/(n−1)), from light (first) to the full base colour (last). This mirrors the "transparency method" in the tutorial (one colour at different transparencies) but uses solid colours, so the shadows and overlaps stay clean.
- Text colour is chosen per card from its brightness: dark text on light cards, white text on dark cards and on photos.

## 4. Photo cards

- The photo is cropped once to the open-panel shape (the widest the card will ever be). On each slide the picture keeps that full size and is cropped equally left and right to the card's current width (`srcRect`).
- Because Morph animates the crop together with the width, the photo stays still and is revealed from the centre outwards - it never stretches or slides.
- A dark gradient veil with the same shape sits on top of each photo so white text stays readable.

## 5. By hand

1. Draw the overview: N rounded rectangles of equal width with number, vertical title and turned subtitle; name them `!!card1`, `!!num1`, … in the Selection Pane.
2. Duplicate the slide; make card 1 wide and the others narrow, add the panel title, subtitle and bullets; set the transition to **Morph → Objects**.
3. Duplicate again for card 2, and so on.
