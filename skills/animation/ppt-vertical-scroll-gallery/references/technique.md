# Technique: vertical scroll gallery

From a common Chinese PPT tutorial ("动态图文逐个滑入出场 / 元素向上平滑移动图片"): a photo + text showcase where every click scrolls the text upward and moves a queue of photo cards along. Everything is done with Morph; there are no custom animations.

## 1. "Everything on every slide"

Morph can only move an object that exists on both slides under the same name. So **every slide holds every item's text and card**; only their positions differ:

| Object | Earlier item (k < current) | Current item | Later item (k > current) |
|---|---|---|---|
| Text block | above the slide | left, centred on the hero card | below the slide |
| Card | above the hero spot (flown up) | hero: big, right of centre | queue: smaller, in a row to the right, running off the slide |

Moving from slide *i* to *i + 1* therefore scrolls block *i* up and out, block *i + 1* up and in, flies card *i* up, grows card *i + 1* from the queue into the hero spot, and slides the rest of the queue left - all in one Morph.

## 2. Layered (parallax) entry

Morph gives every object the same duration, so "one after another" is faked with distance: while a block waits below the slide, its subtitle sits a little lower than its title, the body lower still, and the tags lowest. They all arrive at the same moment, but the lower layers travel further and so move faster, which reads as the elements sliding in one by one. Blocks leaving upward are spread the same way in the other direction.

## 3. Cards

- Each card is a picture cropped to 3:4 portrait, with a rounded-rectangle shape, a 1.75 pt white border, a soft shadow and a short reflection. Hero and queue cards keep the same 3:4 ratio, so the photo never stretches while Morph resizes it.
- Cards are bottom-aligned (hero and queue share the same bottom line), which keeps the reflections in one row.

## 4. Background and timeline

- The background is the slide background picture: the current photo, blurred and darkened a little. Morph cross-fades slide backgrounds, which gives the soft photo change behind the moving parts. A gradient rectangle on top (dark on the left, almost clear on the right) keeps the text readable.
- The timeline is a thin rail, one marker per item and an accent bar from the top to the current marker. Markers before the current one stay accent-coloured (visited), the current one is larger, the rest are small and white.

## 5. By hand

1. Build slide 1 completely: background, gradient, timeline, all text blocks (later ones dragged below the slide), all cards (hero + queue).
2. Name the objects in the Selection Pane with a `!!` prefix (e.g. `!!card2`, `!!t2_title`) so Morph pairs them reliably.
3. Duplicate the slide, move everything one step (blocks up, cards along the queue), change the background picture, and set the transition to **Morph → Objects**.
4. Repeat for each item.
