# 3D Pop-Out: how the effect works

Reference for changing the layout, porting the effect into another deck, or rebuilding it by hand.

## The idea

1. A **stage picture** (screenshot-style image of a PowerPoint window showing slide 1) fills slide 1 flat.
2. On the next slides the same picture is **tilted back in 3D** and moved down, so it looks like a table/floor.
3. One character is shown **big and un-tilted** in front of the stage (it "pops out"); the others stay small and tilted on the stage.
4. **Morph** between slides animates position, size and 3D rotation of every object that has the same name on both slides.

## Morph matching (`!!` names)

Morph pairs objects across slides by name when the name starts with `!!`.

| Object | Name | On slides |
|---|---|---|
| Stage picture | `!!ui_frame` | all |
| Character *i* | `!!char1` … `!!char4` | all |
| Info card | `bio_card` | 2…N+1 and finale (same name, so it slides from side to side) |

Rules:
- Keep each `!!` name **unique within a slide** and **identical across slides**.
- Slide 1 has no transition (it's the start). Every later slide carries the Morph transition.
- Change pictures with **Change Picture** (keeps name and 3D settings); deleting and re-inserting breaks matching.

## OOXML snippets

3D perspective tilt, inside `<p:spPr>` after `<a:prstGeom>`:

```xml
<a:scene3d>
  <a:camera prst="perspectiveRelaxedModerately" fov="3600000">
    <a:rot lat="17400000" lon="0" rev="0"/>   <!-- lat 17400000/60000 = 290° (PowerPoint "Y Rotation") -->
  </a:camera>
  <a:lightRig rig="threePt" dir="t"/>
</a:scene3d>
```

Morph transition, placed after `<p:clrMapOvr>` in the slide (with a Fade fallback for old viewers):

```xml
<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
    <p:transition spd="med"><p159:morph option="byObject"/></p:transition>
  </mc:Choice>
  <mc:Fallback>
    <p:transition spd="med"><p:fade/></p:transition>
  </mc:Fallback>
</mc:AlternateContent>
```

Paragraph spacing must be a child element, not an attribute (an attribute makes PowerPoint ask to repair the file):

```xml
<a:pPr><a:spcBef><a:spcPts val="400"/></a:spcBef></a:pPr>   <!-- 4 pt -->
```

## Layout (EMU, slide = 12192000 × 6858000)

| Slide | Stage `!!ui_frame` | Pop-out character | Others | Card |
|---|---|---|---|---|
| 1 | 0,0 full size, flat | – | all flat, y 2.1M, 2.2M×3.08M box | – |
| 2…N+1 | x −0.4M, y 2.75M, W+0.8M × H−1.5M, tilted | flat, 3.6M×5.04M box, x 1.1M (even) / 7.2M (odd) | tilted, 1.45M×2.03M box, y 3.75M | 5.8M×2.5M at x 5.4M / 0.95M |
| finale | y 3.15M, tilted | all flat, 2.9M×4.06M box, spread x 1.4M–7.9M | – | 8.0M×1.3M at top |

Character images are fitted into these boxes keeping aspect ratio, centred and standing on the box bottom.

## Rebuild by hand in PowerPoint

1. Slide 1: insert the stage picture full-size; insert characters on top. In **Selection Pane** (Alt+F10) rename them `!!ui_frame`, `!!char1`, …
2. Duplicate the slide. Select the stage → **Format Picture → Effects → 3-D Rotation**: Y Rotation **290°**, Perspective **60°**; move it down and widen it slightly.
3. Make one character large in front; shrink the others onto the stage and give them the same 3-D rotation. Add a rounded rectangle card with text.
4. Repeat for each character, alternating sides. Finale: all characters large in a row, stage tilted lower.
5. Select slides 2…end → **Transitions → Morph** (Effect Options: *Objects*). Press F5.

## Ideas for variants

- Product launch: products as transparent PNGs instead of characters.
- Class/teacher intro: student or staff cut-out photos, one per slide.
- Swap the stage picture for any app window, phone frame, or map to tilt.
