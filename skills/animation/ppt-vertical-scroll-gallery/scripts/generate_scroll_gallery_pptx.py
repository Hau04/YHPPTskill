#!/usr/bin/env python3
"""Generate a vertical-scroll photo & text gallery PowerPoint deck (native Morph, no add-ins).

One slide per item (3-8). On each click (Morph 平滑):
  * the text block of the current item scrolls up and out while the next one rises in from below, its title,
    subtitle, body and tags arriving in layers (parallax);
  * the photo cards on the right move one step: the big "hero" card flies up and away, the next card in the queue
    grows into the hero spot, and the rest of the queue slides left;
  * the timeline on the left fills up to the next marker, which grows and lights up in the accent colour;
  * the background cross-fades to a soft, blurred copy of the new photo under a dark left-to-right gradient.
Every part stays an editable PowerPoint object.

Usage:
  python generate_scroll_gallery_pptx.py --output Vertical_Scroll_Gallery.pptx       # built-in demo (4 items)
  python generate_scroll_gallery_pptx.py --config gallery_config.json --output out.pptx
"""

import argparse
import json
import math
import os
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape

import numpy as np
from PIL import Image, ImageEnhance, ImageFilter, ImageOps

W = 12192000  # 13.333 in (16:9)
H = 6858000   # 7.5 in

DEFAULTS = {
    "items": [],                  # 3-8: {"title", "subtitle", "body", "tags": [..], "image_path"}; [] = demo
    "accent_hex": "FACC15",       # timeline progress, active marker, first tag
    "text_hex": "FFFFFF",
    "body_hex": "D1D5DB",
    "marker": "dot",              # dot | heart | diamond
    "bg_blur": 6,                 # background blur radius in px (0 = sharp)
    "bg_brightness": 0.8,         # background brightness (0.3-1.2)
    "scrim": 0.85,                # darkness of the gradient on the left (0-1)
    "card_border_hex": "FFFFFF",
    "reflection": True,
    "counter": True,              # "01 / 04" under the timeline
    "morph_sec": 1.2,
    "auto_advance_sec": None,
}

DEMO_ITEMS = [
    {"title": "Snowline", "subtitle": "Where the trail meets the clouds",
     "body": "A slow climb through pine and rock, then nothing but white ridges and a sky that feels close enough to touch.",
     "tags": ["Day 1", "2,400 m"]},
    {"title": "Turquoise Lake", "subtitle": "Glacier water, perfectly still",
     "body": "Morning light turns the water into glass. We stayed until the first wind arrived and broke the reflection.",
     "tags": ["Day 2", "Sunrise"]},
    {"title": "Golden Valley", "subtitle": "Late light over the farmland",
     "body": "Hay fields, wooden barns and long shadows: the quiet side of the mountains that most travellers drive past.",
     "tags": ["Day 3", "Slow travel"]},
    {"title": "Night Sky", "subtitle": "No city lights for 80 km",
     "body": "Clear air, a warm drink and the Milky Way rising over the peaks - the best way to end the trip.",
     "tags": ["Day 4", "Stargazing"]},
]
DEMO_PALETTES = [((150, 185, 230), (230, 235, 245), (90, 100, 120)),
                 ((120, 190, 215), (40, 140, 150), (60, 90, 70)),
                 ((250, 200, 140), (200, 150, 70), (110, 80, 50)),
                 ((20, 25, 60), (60, 70, 120), (15, 18, 35))]

# layout (EMU)
RAIL_X, RAIL_Y0, RAIL_Y1 = 640000, 1500000, 5350000
TEXT_X, TEXT_W = 1200000, 5000000
HERO_X, HERO_W, HERO_H = 6850000, 3000000, 4000000
QUEUE_W, QUEUE_H, QUEUE_GAP = 2250000, 3000000, 300000
CARD_BOTTOM = 5300000
CARD_ASPECT = HERO_W / HERO_H  # 3:4 portrait, shared by hero and queue cards


# ---------------------------------------------------------------- images

def demo_photo(path, k):
    """Original generated landscapes for the built-in demo."""
    sky, mid, ground = DEMO_PALETTES[k % len(DEMO_PALETTES)]
    w, h = 1600, 1200
    rng = np.random.default_rng(k + 3)
    y = np.linspace(0, 1, h)[:, None, None]
    img = np.array(sky, float) * (1 - y) + np.array(mid, float) * y
    img = np.broadcast_to(img, (h, w, 3)).copy()
    xs = np.linspace(0, 1, w)
    yy = np.linspace(0, 1, h)[:, None]
    if k % len(DEMO_PALETTES) == 3:   # stars
        stars = rng.random((h, w)) > 0.9985
        img[stars] = 255
    for layer in range(3):
        ridge = 0.45 + layer * 0.13 - 0.12 * np.exp(-((xs - 0.35 - 0.2 * layer) ** 2) * 14) \
            + 0.03 * np.sin(xs * (7 + 4 * layer) + k)
        col = np.array(ground, float) * (1.25 - layer * 0.3) + np.array(mid, float) * 0.15 * (2 - layer)
        img = np.where((yy >= ridge[None, :])[..., None], col, img)
    img += rng.normal(0, 3, img.shape)
    Image.fromarray(np.clip(img, 0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1)).save(path, quality=90)


def load(src):
    return ImageOps.exif_transpose(Image.open(src)).convert("RGB")


def make_background(src, dst, blur, brightness):
    im = ImageOps.fit(load(src), (1920, 1080), Image.LANCZOS)
    if blur:
        im = im.filter(ImageFilter.GaussianBlur(blur))
    ImageEnhance.Brightness(im).enhance(brightness).save(dst, "JPEG", quality=85)


def make_card(src, dst):
    ImageOps.fit(load(src), (900, 1200), Image.LANCZOS).save(dst, "JPEG", quality=88)


# ---------------------------------------------------------------- text helpers

def units(text):
    return sum(1.0 if ord(c) > 0x2E80 else (0.3 if c == " " else 0.56) for c in str(text))


def fit_size(text, width_emu, max_sz, min_sz=1200):
    fit = int(width_emu / 12700 / max(units(text), 1) * 100 * 0.94)
    return max(min_sz, min(max_sz, fit // 100 * 100))


def lines_needed(text, width_emu, sz):
    per_line = width_emu / 12700 / (sz / 100) * 0.92
    return max(1, sum(math.ceil(max(units(p), 1) / per_line) for p in str(text).split("\n")))


def alpha(a):
    return f'<a:alpha val="{int(round(a * 100000))}"/>'


def run(text, sz, color, bold=0, spc=0, lang="zh-CN"):
    return (f'<a:r><a:rPr lang="{lang}" sz="{sz}" b="{bold}" spc="{spc}" dirty="0"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>{escape(text)}</a:t></a:r>')


def textbox(sid, name, x, y, cx, cy, paras_xml, wrap="square", anchor="t"):
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
        <p:txBody><a:bodyPr wrap="{wrap}" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras_xml}</p:txBody>
      </p:sp>"""


def para(runs_xml, algn="l", line_pct=100):
    return f'<a:p><a:pPr algn="{algn}"><a:lnSpc><a:spcPct val="{line_pct * 1000}"/></a:lnSpc></a:pPr>{runs_xml}</a:p>'


# ---------------------------------------------------------------- shapes

def rect_xml(sid, name, x, y, cx, cy, fill_xml, prst="rect"):
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_xml}<a:ln><a:noFill/></a:ln></p:spPr>
      </p:sp>"""


def scrim_xml(sid, a):
    return rect_xml(sid, "!!scrim", 0, 0, W, H, f"""<a:gradFill rotWithShape="1"><a:gsLst>
            <a:gs pos="0"><a:srgbClr val="000000">{alpha(a)}</a:srgbClr></a:gs>
            <a:gs pos="50000"><a:srgbClr val="000000">{alpha(a * 0.6)}</a:srgbClr></a:gs>
            <a:gs pos="100000"><a:srgbClr val="000000">{alpha(a * 0.15)}</a:srgbClr></a:gs></a:gsLst>
            <a:lin ang="0" scaled="0"/></a:gradFill>""")


def marker_xml(sid, k, cy, size, color, a, kind):
    prst = {"dot": "ellipse", "heart": "heart", "diamond": "diamond"}[kind]
    glow = ""
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="!!marker{k + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(RAIL_X - size / 2)}" y="{int(cy - size / 2)}"/><a:ext cx="{int(size)}" cy="{int(size)}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="{color}">{alpha(a)}</a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln>{glow}</p:spPr>
      </p:sp>"""


def card_xml(sid, k, x, y, cx, cy, s):
    eff = ['<a:outerShdw blurRad="190500" dist="63500" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw>']
    if s["reflection"]:
        eff.append('<a:reflection blurRad="6350" stA="30000" endPos="35000" dist="38100" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>')
    return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{sid}" name="!!card{k + 1}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId{10 + s['n'] + k}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 8000"/></a:avLst></a:prstGeom>
          <a:ln w="22225"><a:solidFill><a:srgbClr val="{s['card_border_hex']}"/></a:solidFill></a:ln><a:effectLst>{''.join(eff)}</a:effectLst></p:spPr>
      </p:pic>"""


def text_block(k, item, y0, layer_gap, s):
    """Title, subtitle, body, tag pills of one item. Returns shapes; y0 = top of the title, layer_gap = extra
    vertical offset per layer (0 when the block is in place, +/- for parallax while it waits off-slide)."""
    shapes, sid, y = [], 100 + k * 10, y0
    tsz = fit_size(item["title"], TEXT_W, 4400, 2400)
    th = int(tsz / 100 * 12700 * 1.25)
    shapes.append(textbox(sid, f"!!t{k + 1}_title", TEXT_X, y, TEXT_W, th,
                          para(run(item["title"], tsz, s["text_hex"], bold=1)), wrap="none"))
    y += th + 90000
    if item["subtitle"]:
        ssz = fit_size(item["subtitle"], TEXT_W, 1800, 1200)
        sh = int(ssz / 100 * 12700 * 1.3)
        shapes.append(textbox(sid + 1, f"!!t{k + 1}_subtitle", TEXT_X, y + layer_gap, TEXT_W, sh,
                              para(run(item["subtitle"], ssz, s["accent_hex"])), wrap="none"))
        y += sh + 260000
    if item["body"]:
        bsz = 1400
        bh = int(lines_needed(item["body"], TEXT_W, bsz) * bsz / 100 * 12700 * 1.55)
        shapes.append(textbox(sid + 2, f"!!t{k + 1}_body", TEXT_X, y + 2 * layer_gap, TEXT_W, bh,
                              "".join(para(run(p, bsz, s["body_hex"]), line_pct=150) for p in item["body"].split("\n"))))
        y += bh + 300000
    x = TEXT_X
    for j, tag in enumerate(item["tags"]):
        tw = int(units(tag) * 1200 / 100 * 12700 + 380000)
        first = j == 0
        fill = (f'<a:solidFill><a:srgbClr val="{s["accent_hex"]}"/></a:solidFill>' if first else '<a:noFill/>')
        line = ('<a:ln><a:noFill/></a:ln>' if first else
                f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{s["text_hex"]}"><a:alpha val="80000"/></a:srgbClr></a:solidFill></a:ln>')
        shapes.append(f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid + 3 + j}" name="!!t{k + 1}_tag{j + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{x}" y="{int(y + 3 * layer_gap)}"/><a:ext cx="{tw}" cy="330000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom>{fill}{line}</p:spPr>
        <p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>{para(run(tag, 1200, "111827" if first else s["text_hex"], bold=1 if first else 0), algn="ctr")}</p:txBody>
      </p:sp>""")
        x += tw + 160000
    return shapes, y - 300000 - y0


def block_height(item, s):
    return text_block(0, item, 0, 0, s)[1]


def transition_xml(s, morph):
    adv = f' advTm="{int(float(s["auto_advance_sec"]) * 1000)}"' if s["auto_advance_sec"] else ""
    if not morph:
        return f"\n  <p:transition{adv}/>" if adv else ""
    return f"""
  <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
      <p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="{int(float(s["morph_sec"]) * 1000)}"{adv}><p159:morph option="byObject"/></p:transition>
    </mc:Choice>
    <mc:Fallback><p:transition spd="slow"{adv}><p:fade/></p:transition></mc:Fallback>
  </mc:AlternateContent>"""


def slide_xml(s, active):
    n = s["n"]
    shapes = [scrim_xml(2, float(s["scrim"]))]
    # timeline: rail, progress fill up to the active marker, markers
    ys = [RAIL_Y0 + (RAIL_Y1 - RAIL_Y0) * i / (n - 1) for i in range(n)]
    shapes.append(rect_xml(3, "!!rail", RAIL_X - 9525, RAIL_Y0, 19050, RAIL_Y1 - RAIL_Y0,
                           f'<a:solidFill><a:srgbClr val="FFFFFF">{alpha(0.35)}</a:srgbClr></a:solidFill>'))
    shapes.append(rect_xml(4, "!!rail_fill", RAIL_X - 15875, RAIL_Y0, 31750, max(1, ys[active] - RAIL_Y0),
                           f'<a:solidFill><a:srgbClr val="{s["accent_hex"]}"/></a:solidFill>'))
    for i, y in enumerate(ys):
        on = i == active
        done = i < active
        shapes.append(marker_xml(10 + i, i, y, 300000 if on else 140000,
                                 s["accent_hex"] if (on or done) else "FFFFFF", 1.0 if on else (0.9 if done else 0.6),
                                 s["marker"]))
    if s["counter"]:
        shapes.append(textbox(5, "!!counter", RAIL_X - 400000, RAIL_Y1 + 300000, 800000, 300000,
                              para(run(f"{active + 1:02d} / {n:02d}", 1100, s["text_hex"], bold=1, spc=100, lang="en-US"),
                                   algn="ctr"), wrap="none"))
    # text blocks: previous above the slide, active in place, next below (layers spread for parallax)
    mid = CARD_BOTTOM - HERO_H / 2            # text block is centred on the hero card
    for k, item in enumerate(s["items"]):
        top = int(max(400000, mid - block_height(item, s) / 2))
        if k < active:
            shapes += text_block(k, item, top - H - 400000 * (active - k), -350000, s)[0]
        elif k == active:
            shapes += text_block(k, item, top, 0, s)[0]
        else:
            shapes += text_block(k, item, top + H + 400000 * (k - active - 1), 450000, s)[0]
    # cards: previous flew up, active hero, next ones queue to the right
    for k in range(n):
        if k < active:
            shapes.append(card_xml(200 + k, k, HERO_X, -HERO_H - 900000, HERO_W, HERO_H, s))
        elif k == active:
            shapes.append(card_xml(200 + k, k, HERO_X, CARD_BOTTOM - HERO_H, HERO_W, HERO_H, s))
        else:
            q = k - active - 1
            x = HERO_X + HERO_W + QUEUE_GAP + q * (QUEUE_W + QUEUE_GAP)
            shapes.append(card_xml(200 + k, k, x, CARD_BOTTOM - QUEUE_H, QUEUE_W, QUEUE_H, s))
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId{10 + active}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>{''.join(shapes)}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{transition_xml(s, active > 0)}
</p:sld>"""


# ---------------------------------------------------------------- config

def normalize_config(config, base_dir="."):
    s = dict(DEFAULTS)
    s.update({k: v for k, v in config.items() if v is not None})
    raw = s.get("items") or DEMO_ITEMS
    if not isinstance(raw, list) or not 3 <= len(raw) <= 8:
        raise SystemExit("items: need 3-8 items")
    items = []
    for i, it in enumerate(raw, start=1):
        if not isinstance(it, dict) or not str(it.get("title") or "").strip():
            raise SystemExit(f"item {i}: title is required")
        tags = it.get("tags") or []
        if isinstance(tags, str):
            tags = [tags]
        if len(tags) > 3:
            raise SystemExit(f"item {i}: at most 3 tags")
        p = it.get("image_path")
        if p:
            p = os.path.expanduser(str(p))
            p = p if os.path.isabs(p) else os.path.join(base_dir, p)
            if not os.path.exists(p):
                raise SystemExit(f"item {i}: image not found: {p}")
        items.append({"title": str(it["title"]).strip(), "subtitle": str(it.get("subtitle") or "").strip(),
                      "body": str(it.get("body") or "").strip(), "tags": [str(t) for t in tags if str(t).strip()],
                      "image_path": p or None})
    s["items"], s["n"] = items, len(items)
    if s["marker"] not in ("dot", "heart", "diamond"):
        raise SystemExit("marker must be dot, heart or diamond")
    for key, lo, hi in (("bg_blur", 0, 40), ("bg_brightness", 0.3, 1.2), ("scrim", 0.0, 1.0), ("morph_sec", 0.3, 5.0)):
        if not lo <= float(s[key]) <= hi:
            raise SystemExit(f"{key} must be {lo}..{hi}")
    if s["auto_advance_sec"] is not None and not 0.5 <= float(s["auto_advance_sec"]) <= 60:
        raise SystemExit("auto_advance_sec must be 0.5..60 (or null)")
    for k in ("accent_hex", "text_hex", "body_hex", "card_border_hex"):
        s[k] = str(s[k]).lstrip("#").upper()
    return s


# ---------------------------------------------------------------- package

def build_pptx(s, output_path):
    n = s["n"]
    with tempfile.TemporaryDirectory() as tmp:
        bgs, cards = [], []
        for k, it in enumerate(s["items"]):
            src = it["image_path"]
            if src is None:
                src = os.path.join(tmp, f"demo{k}.jpg")
                demo_photo(src, k)
            bg, card = os.path.join(tmp, f"bg{k + 1}.jpg"), os.path.join(tmp, f"card{k + 1}.jpg")
            make_background(src, bg, float(s["bg_blur"]), float(s["bg_brightness"]))
            make_card(src, card)
            bgs.append((f"bg{k + 1}.jpg", bg))
            cards.append((f"card{k + 1}.jpg", card))
        slides = [slide_xml(s, k) for k in range(n)]
        write_package(output_path, slides, bgs + cards)
    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, {n} slides)")


def write_package(output_path, slides, media):
    """media: list of (file name in ppt/media, source path); slide rels rId10.. point to them in order."""
    n = len(slides)
    ct = "application/vnd.openxmlformats-officedocument.presentationml"
    overrides = "\n".join(f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="{ct}.slide+xml"/>'
                          for i in range(1, n + 1))
    parts = {
        "[Content_Types].xml": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="{ct}.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="{ct}.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="{ct}.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
{overrides}
</Types>""",
        "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>""",
        "ppt/presentation.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
""" + "\n".join(f'    <p:sldId id="{256 + i}" r:id="rId{2 + i}"/>' for i in range(n)) + f"""
  </p:sldIdLst>
  <p:sldSz cx="{W}" cy="{H}" type="screen16x9"/>
  <p:notesSz cx="{H}" cy="{W}"/>
</p:presentation>""",
        "ppt/_rels/presentation.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
""" + "\n".join(f'  <Relationship Id="rId{2 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i + 1}.xml"/>'
                for i in range(n)) + """
</Relationships>""",
        "ppt/slideMasters/slideMaster1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>""",
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>""",
        "ppt/slideLayouts/slideLayout1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>""",
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>""",
        "ppt/theme/theme1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="VerticalScrollGallery">
  <a:themeElements>
    <a:clrScheme name="VerticalScrollGallery">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="FACC15"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2>
      <a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="3B82F6"/></a:accent4>
      <a:accent5><a:srgbClr val="EF4444"/></a:accent5><a:accent6><a:srgbClr val="6B7280"/></a:accent6>
      <a:hlink><a:srgbClr val="FACC15"/></a:hlink><a:folHlink><a:srgbClr val="F59E0B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="VerticalScrollGallery">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="VerticalScrollGallery">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>""",
    }
    rel_img = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
    img_rels = "\n".join(f'  <Relationship Id="rId{10 + k}" Type="{rel_img}" Target="../media/{name}"/>'
                         for k, (name, _) in enumerate(media))
    for i, sxml in enumerate(slides, start=1):
        parts[f"ppt/slides/slide{i}.xml"] = sxml
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
{img_rels}
</Relationships>"""

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in parts.items():
            ET.fromstring(content.encode("utf-8"))  # fail fast on invalid XML
            zf.writestr(name, content.encode("utf-8"))
        for name, p in media:
            zf.write(p, f"ppt/media/{name}")


def main():
    ap = argparse.ArgumentParser(description="Generate a vertical-scroll photo & text gallery deck (Morph).")
    ap.add_argument("--config", help="JSON config (optional; built-in 4-item demo when omitted).")
    ap.add_argument("--output", default="Vertical_Scroll_Gallery.pptx", help="Output .pptx path.")
    args = ap.parse_args()
    config, base_dir = {}, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
