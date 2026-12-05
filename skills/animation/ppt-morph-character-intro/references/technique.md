# How the Morph character intro works

## Idea

Morph animates any object that exists on **both** slides with the same name, from its slide-1 position, size and rotation to its slide-2 ones. Objects that are fully off the slide on slide 1 therefore "fly in" when the slide changes. Nothing else (no animation timeline) is needed.

## Objects (back to front)

| Name | Slide 1 (start) | Slide 2 (end) |
|---|---|---|
| `!!panel` torn-paper sunburst picture | right of the slide (`x = W + 0.7M`) | `x = 4.75M`, full height |
| `!!mini1..n` small copies of the characters | above the slide, 2x rotation, staggered | top-right, small, tilted ±10–18° |
| `!!char1..n` big characters | below the slide, 2x rotation, each 0.65M further down | fanned bottom-right, rotation -14°, -5°, 7°, 16° |
| `!!badge` rounded rectangle text | `x - 5.6M` (off left) | `(0.7M, 0.7M)` |
| `!!highlight` yellow strip | `x - 6.4M` | `(0.7M, 3.3M)`, -1.5° |
| `!!body` text | `x - 7.3M` | `(0.7M, 4.2M)` |
| `!!logo` text (or picture) | centred, large | top-left, smaller |

Units are EMU (914400 per inch; slide 12192000 × 6858000). Larger start distances = faster movement, which gives the layered "pop-up" feel. Doubling the rotation on slide 1 makes figures swing upright as they arrive.

## XML details

- Transition on slide 2 only, wrapped for older viewers:
  ```xml
  <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
      <p:transition spd="slow"><p159:morph option="byObject"/></p:transition>
    </mc:Choice>
    <mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>
  </mc:AlternateContent>
  ```
- Rotation: `<a:xfrm rot="...">` in 60000ths of a degree, clockwise, so -14° is `(360 - 14) * 60000`.
- The logo is a text box (stays editable). Its font size changes between slides; Morph scales the text smoothly.
- Characters are fitted into their box by aspect ratio (standing on the box bottom), so any cut-out works.

## Build it by hand in PowerPoint

1. Slide 1: background, logo in the centre. Place every other picture/text **outside** the slide edges where it should come from.
2. Name each object in the Selection Pane (Alt+F10) with a `!!` prefix.
3. Duplicate the slide (Ctrl+D). On slide 2, drag everything into its final place, resize the logo and move it to the top-left.
4. Slide 2 → Transitions → **Morph**, Effect Options → **Objects**, Duration about 1.5–2 s.
5. F5 and click.

## Ideas for variants

- More characters: add slots in `MAIN_SLOTS` / `MINI_SLOTS` and extend `SLOT_PICK`.
- Product launch: use product cut-outs instead of characters and the price/slogan as `highlight_text`.
- A third slide can continue the Morph (e.g. zoom into one character) by reusing the same `!!` names.
