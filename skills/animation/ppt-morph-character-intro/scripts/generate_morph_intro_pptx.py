#!/usr/bin/env python3
"""Generate a 2-slide Morph character intro PowerPoint (.pptx).

Slide 1: only a big logo, centred on a paper background. Every other object waits off-canvas.
Slide 2 (Morph): the logo glides to the upper-left, a torn-paper sunburst panel slides in on the
right, badge + highlight strip + body copy enter on the left, and the characters fan up from the
bottom (big tilted figures plus small floating "mini" copies) - all with one click.
"""

import argparse
import json
import math
import os
import random
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

import numpy as np
from PIL import Image, ImageDraw, ImageFilter

MIN_CHARACTERS = 1
MAX_CHARACTERS = 4

W = 12192000  # 13.333 in (16:9)
H = 6858000   # 7.5 in
EMU_PER_PX = 9525

DEFAULT_CONFIG = {
    "logo_text": "mochi pals",
    "logo_image_path": None,
    "logo_hex": "5B3A29",
    "logo_outline_hex": "FFF7E8",
    "brand_tag": "NEW SERIES",
    "badge_hex": "E63946",
    "highlight_text": "Meet the softest crew in town",
    "highlight_hex": "FFD93D",
    "body_text": "Four round little friends, each with a different mood. Open the box, find your favourite, and collect them all.",
    "text_hex": "3D2B22",
    "paper_hex": "F9F4EA",
    "panel_hex": "F6B48A",
    "ray_hex": "FFE3C7",
    "background_path": None,
    "minis": True,
    "characters": [
        {"name": "Puff", "color": "#F4EDE1", "accent": "#E7B9A6", "image_path": None},
        {"name": "Berry", "color": "#F6B9C9", "accent": "#E8707F", "image_path": None},
        {"name": "Matcha", "color": "#B9DDA6", "accent": "#6FAE5B", "image_path": None},
        {"name": "Cocoa", "color": "#B98B6E", "accent": "#F2C14E", "image_path": None},
    ],
}

# Final (slide 2) boxes for the big figures: x, y, cx, cy, rotation in degrees (fan from left to right).
MAIN_SLOTS = [
    (5300000, 2850000, 2500000, 3600000, -14),
    (6850000, 2150000, 2650000, 3800000, -5),
    (8400000, 2350000, 2600000, 3750000, 7),
    (9700000, 3000000, 2400000, 3450000, 16),
]
MINI_SLOTS = [
    (5750000, 700000, 1050000, 1500000, -18),
    (7600000, 350000, 1100000, 1550000, 10),
    (9650000, 520000, 1050000, 1500000, -12),
    (10900000, 1450000, 980000, 1400000, 18),
]
# Which slots to use when there are fewer than 4 characters (keeps the fan centred).
SLOT_PICK = {1: [1], 2: [1, 2], 3: [0, 1, 2], 4: [0, 1, 2, 3]}

MORPH_TRANSITION = """
  <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
      <p:transition spd="slow">
        <p159:morph option="byObject"/>
      </p:transition>
    </mc:Choice>
    <mc:Fallback>
      <p:transition spd="slow">
        <p:fade/>
      </p:transition>
    </mc:Fallback>
  </mc:AlternateContent>"""


# ---------------------------------------------------------------- generated artwork (all original)

def hex_rgb(h):
    h = str(h).lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def make_paper_bg(path, paper_hex, seed=7):
    """Cream paper with fine grain and a torn kraft-paper corner at the top-left."""
    w, h = 1920, 1080
    rng = np.random.default_rng(seed)
    base = np.array(hex_rgb(paper_hex), dtype=float)
    grain = rng.normal(0, 2.0, (h, w, 1))
    img = np.clip(base + grain, 0, 255).astype(np.uint8)
    im = Image.fromarray(img, "RGB")
    d = ImageDraw.Draw(im)
    pts = [(0, 0), (380, 0)]
    for i in range(1, 20):
        t = i / 20
        x = 380 * (1 - t) + rng.uniform(-12, 12)
        y = 220 * t + rng.uniform(-9, 9)
        pts.append((x, y))
    pts.append((0, 220))
    d.polygon([(x + 6, y + 6) for x, y in pts], fill=(232, 222, 204))  # soft shadow
    d.polygon(pts, fill=(201, 160, 110))
    im.save(path, "PNG")


def make_torn_panel(path, panel_hex, ray_hex, seed=11):
    """Transparent PNG: torn-paper panel (jagged left edge, white paper lip) with sunburst rays."""
    w, h = 1200, 1100
    rng = random.Random(seed)
    edge = []
    for i in range(0, 41):
        y = h * i / 40
        x = 300 - 0.22 * y + rng.uniform(-22, 22)
        edge.append((x, y))
    lip = [(x - 22 + rng.uniform(-6, 6), y) for x, y in edge] + [(w, h), (w, 0)]
    body = edge + [(w, h), (w, 0)]

    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    shadow = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(shadow).polygon([(x - 12, y + 10) for x, y in lip[:-2]] + [(w, h), (w, 0)], fill=(80, 50, 30, 70))
    im.alpha_composite(shadow.filter(ImageFilter.GaussianBlur(10)))
    d = ImageDraw.Draw(im)
    d.polygon(lip, fill=(255, 253, 248, 255))
    d.polygon(body, fill=hex_rgb(panel_hex) + (255,))

    rays = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    rd = ImageDraw.Draw(rays)
    cx, cy, r = 760, 620, 2000
    for deg in range(0, 360, 24):
        a0, a1 = math.radians(deg), math.radians(deg + 11)
        rd.polygon([(cx, cy), (cx + r * math.cos(a0), cy + r * math.sin(a0)), (cx + r * math.cos(a1), cy + r * math.sin(a1))],
                   fill=hex_rgb(ray_hex) + (150,))
    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).polygon(body, fill=255)
    im.alpha_composite(Image.composite(rays, Image.new("RGBA", (w, h), (0, 0, 0, 0)), mask))
    im.save(path, "PNG")


def make_mascot(path, color, accent):
    """Simple original round mascot (blob body, small round ears, dot eyes) on transparency."""
    s = 4  # supersample
    w, h = 500 * s, 700 * s
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    c, a = hex_rgb(color), hex_rgb(accent)
    dark = (61, 43, 34)
    out = 6 * s
    d.ellipse([150 * s, 640 * s, 350 * s, 680 * s], fill=(0, 0, 0, 50))           # floor shadow
    for ex in (150, 350):                                                       # ears
        d.ellipse([(ex - 55) * s, 70 * s, (ex + 55) * s, 180 * s], fill=c, outline=dark, width=out)
        d.ellipse([(ex - 28) * s, 100 * s, (ex + 28) * s, 155 * s], fill=a)
    d.ellipse([60 * s, 110 * s, 440 * s, 470 * s], fill=c, outline=dark, width=out)  # head
    d.rounded_rectangle([110 * s, 400 * s, 390 * s, 650 * s], radius=110 * s, fill=c, outline=dark, width=out)  # body
    d.ellipse([60 * s, 110 * s, 440 * s, 470 * s], fill=c)                        # merge head/body seam
    d.ellipse([170 * s, 470 * s, 330 * s, 610 * s], fill=(255, 250, 240))       # belly
    for ex in (185, 315):                                                       # eyes + shine
        d.ellipse([(ex - 22) * s, 270 * s, (ex + 22) * s, 318 * s], fill=dark)
        d.ellipse([(ex - 8) * s, 278 * s, (ex + 4) * s, 290 * s], fill=(255, 255, 255))
    for ex in (140, 360):                                                       # blush
        d.ellipse([(ex - 30) * s, 330 * s, (ex + 30) * s, 360 * s], fill=a + (170,))
    d.arc([220 * s, 310 * s, 280 * s, 360 * s], 20, 160, fill=dark, width=5 * s)  # smile
    d.ellipse([200 * s, 380 * s, 300 * s, 420 * s], fill=a)                     # little scarf knot
    im = im.resize((500, 700), Image.LANCZOS)
    im.save(path, "PNG")


# ---------------------------------------------------------------- OOXML helpers

def to_png(src, dst):
    """Copy any image (PNG/JPG/WebP...) as a real PNG, keeping transparency. Returns aspect w/h."""
    with Image.open(src) as im:
        im = im.convert("RGBA")
        im.save(dst, "PNG")
        return im.width / im.height


def fit_box(x, y, cx, cy, aspect):
    """Fit an image of the given aspect inside a box: centred horizontally, standing on the box bottom."""
    if aspect >= cx / cy:
        ncx, ncy = cx, cx / aspect
    else:
        ncx, ncy = cy * aspect, cy
    return x + (cx - ncx) / 2, y + (cy - ncy), ncx, ncy


def pic_xml(shape_id, name, rid, x, y, cx, cy, rot_deg=0):
    rot = f' rot="{int((rot_deg % 360) * 60000)}"' if rot_deg else ""
    return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{shape_id}" name="{escape(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm{rot}><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>"""


def run_props(sz, bold, color, outline_hex=None, outline_w=0):
    ln = (f'<a:ln w="{outline_w}"><a:solidFill><a:srgbClr val="{outline_hex}"/></a:solidFill></a:ln>'
          if outline_hex and outline_w else "")
    return (f'<a:rPr lang="en-US" altLang="zh-CN" sz="{sz}" b="{bold}" dirty="0">{ln}'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="Arial Rounded MT Bold"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Arial"/></a:rPr>')


def text_xml(shape_id, name, x, y, cx, cy, text, sz, bold, color, fill_hex=None, corner=0,
             align="l", anchor="ctr", outline_hex=None, outline_w=0, shadow=False, rot_deg=0):
    fill = f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    geom = (f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {corner}"/></a:avLst></a:prstGeom>'
            if corner else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>')
    eff = ('<a:effectLst><a:outerShdw blurRad="38100" dist="50800" dir="2700000" algn="tl" rotWithShape="0">'
           '<a:srgbClr val="000000"><a:alpha val="28000"/></a:srgbClr></a:outerShdw></a:effectLst>') if shadow else ""
    rot = f' rot="{int((rot_deg % 360) * 60000)}"' if rot_deg else ""
    paras = "".join(
        f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="115000"/></a:lnSpc></a:pPr>'
        f'<a:r>{run_props(sz, bold, color, outline_hex, outline_w)}<a:t>{escape(line)}</a:t></a:r></a:p>'
        for line in str(text).split("\n")
    )
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{shape_id}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm{rot}><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm>{geom}{fill}<a:ln><a:noFill/></a:ln>{eff}</p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="137160" tIns="45720" rIns="137160" bIns="45720" anchor="{anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody>
      </p:sp>"""


def fit_font(text, width_emu, max_sz):
    """Largest font size (1/100 pt) <= max_sz so the longest line fits on one line (rough width estimate)."""
    units = max((sum(1.0 if ord(ch) > 0x2E80 else (0.35 if ch == " " else 0.62) for ch in line)
                 for line in str(text).split("\n")), default=1)
    fit = int(width_emu / 12700 / max(units, 1) * 100)
    return max(1200, min(max_sz, fit // 100 * 100))


def build_slide(shapes_xml, use_morph):
    trans = MORPH_TRANSITION if use_morph else ""
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      {shapes_xml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{trans}
</p:sld>"""


# ---------------------------------------------------------------- config

CHARACTER_DEFAULTS = {"name": "", "color": "#F4EDE1", "accent": "#E7B9A6", "image_path": None}


def normalize_config(config, base_dir="."):
    cfg = {k: v for k, v in DEFAULT_CONFIG.items() if k != "characters"}
    cfg.update({k: v for k, v in config.items() if k != "characters" and v is not None})
    chars = config.get("characters") or DEFAULT_CONFIG["characters"]
    if not (MIN_CHARACTERS <= len(chars) <= MAX_CHARACTERS):
        raise SystemExit(f"characters: need {MIN_CHARACTERS}-{MAX_CHARACTERS} items, got {len(chars)}")

    def resolve(p):
        if not p:
            return None
        p = os.path.expanduser(p)
        p = p if os.path.isabs(p) else os.path.join(base_dir, p)
        if not os.path.exists(p):
            raise SystemExit(f"image not found: {p}")
        return p

    norm = []
    for ch in chars:
        c = dict(CHARACTER_DEFAULTS)
        c.update({k: v for k, v in ch.items() if v is not None})
        c["image_path"] = resolve(ch.get("image_path"))
        norm.append(c)
    cfg["characters"] = norm
    for k in ("logo_image_path", "background_path"):
        cfg[k] = resolve(cfg.get(k))
    for k in ("logo_hex", "logo_outline_hex", "badge_hex", "highlight_hex", "text_hex"):
        cfg[k] = str(cfg[k]).lstrip("#")
    if not cfg.get("logo_text") and not cfg.get("logo_image_path"):
        raise SystemExit("logo_text or logo_image_path is required")
    return cfg


# ---------------------------------------------------------------- build

def build_pptx(cfg, output_path):
    chars = cfg["characters"]
    n = len(chars)
    slots = SLOT_PICK[n]

    with tempfile.TemporaryDirectory() as tmp:
        media = {}
        bg = os.path.join(tmp, "bg.png")
        if cfg["background_path"]:
            to_png(cfg["background_path"], bg)
        else:
            make_paper_bg(bg, cfg["paper_hex"])
        media["bg.png"] = bg
        panel = os.path.join(tmp, "panel.png")
        make_torn_panel(panel, cfg["panel_hex"], cfg["ray_hex"])
        media["panel.png"] = panel

        aspects = []
        for i, ch in enumerate(chars):
            p = os.path.join(tmp, f"char{i + 1}.png")
            if ch["image_path"]:
                aspects.append(to_png(ch["image_path"], p))
            else:
                make_mascot(p, ch["color"], ch["accent"])
                aspects.append(5 / 7)
            media[f"char{i + 1}.png"] = p

        logo_aspect = None
        if cfg["logo_image_path"]:
            p = os.path.join(tmp, "logo.png")
            logo_aspect = to_png(cfg["logo_image_path"], p)
            media["logo.png"] = p

        rid = {name: f"rId{2 + i}" for i, name in enumerate(media)}  # bg.png -> rId2

        def logo(x, y, cx, cy, sz):
            sz = fit_font(cfg["logo_text"], cx - 400000, sz)
            if logo_aspect:
                fx, fy, fcx, fcy = fit_box(x, y, cx, cy, logo_aspect)
                return pic_xml(3, "!!logo", rid["logo.png"], fx, fy - (cy - fcy) / 2, fcx, fcy)
            return text_xml(3, "!!logo", x, y, cx, cy, cfg["logo_text"], sz, 1, cfg["logo_hex"],
                            align="ctr", outline_hex=cfg["logo_outline_hex"], outline_w=max(12700, int(sz * 3.2)), shadow=True)

        def char_pic(shape_id, name, i, box, rot, dy=0, dx=0):
            x, y, cx, cy = box
            fx, fy, fcx, fcy = fit_box(x, y, cx, cy, aspects[i])
            return pic_xml(shape_id, name, rid[f"char{i + 1}.png"], fx + dx, fy + dy, fcx, fcy, rot)

        def texts(off):
            """Badge, highlight strip and body copy; off=True parks them left of the slide."""
            sx = -5600000 if off else 0
            return [
                text_xml(12, "!!badge", 700000 + sx, 700000, 2000000, 480000, cfg["brand_tag"], 1500, 1,
                         "FFFFFF", fill_hex=cfg["badge_hex"], corner=50000, align="ctr"),
                text_xml(13, "!!highlight", 700000 + sx * 1.15, 3300000, 4450000, 700000, cfg["highlight_text"], 2200, 1,
                         cfg["text_hex"], fill_hex=cfg["highlight_hex"], corner=12000, rot_deg=-1.5),
                text_xml(14, "!!body", 700000 + sx * 1.3, 4200000, 4300000, 1900000, cfg["body_text"], 1500, 0,
                         cfg["text_hex"], anchor="t"),
            ]

        # Slide 1: centred logo; everything else off-canvas (staggered so things arrive at different speeds)
        s1 = [pic_xml(2, "!!panel", rid["panel.png"], W + 700000, 0, 7600000, H)]
        if cfg["minis"]:
            for k, slot in enumerate(slots):
                x, y, cx, cy, rot = MINI_SLOTS[slot]
                s1.append(char_pic(8 + k, f"!!mini{k + 1}", k % n, (x, y, cx, cy), rot * 2, dy=-2600000 - k * 450000, dx=900000))
        for k, slot in enumerate(slots):
            x, y, cx, cy, rot = MAIN_SLOTS[slot]
            s1.append(char_pic(4 + k, f"!!char{k + 1}", k, (x, y, cx, cy), rot * 2, dy=H - y + 400000 + k * 650000, dx=300000))
        s1 += texts(off=True)
        s1.append(logo(2100000, 2350000, 8000000, 2150000, 11500))

        # Slide 2: the reveal (Morph)
        s2 = [pic_xml(2, "!!panel", rid["panel.png"], 4750000, 0, 7600000, H)]
        if cfg["minis"]:
            for k, slot in enumerate(slots):
                x, y, cx, cy, rot = MINI_SLOTS[slot]
                s2.append(char_pic(8 + k, f"!!mini{k + 1}", k % n, (x, y, cx, cy), rot))
        for k, slot in enumerate(slots):
            x, y, cx, cy, rot = MAIN_SLOTS[slot]
            s2.append(char_pic(4 + k, f"!!char{k + 1}", k, (x, y, cx, cy), rot))
        s2 += texts(off=False)
        s2.append(logo(450000, 1350000, 4800000, 1500000, 6600))

        slides_xml = [build_slide("".join(s1), use_morph=False), build_slide("".join(s2), use_morph=True)]
        write_package(output_path, slides_xml, media, rid)
    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, 2 slides)")


def write_package(output_path, slides_xml, media, rid):
    total = len(slides_xml)
    overrides = "\n".join(
        f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, total + 1))
    content_types = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
{overrides}
</Types>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"""
    sld_ids = "\n".join(f'    <p:sldId id="{256 + i}" r:id="rId{2 + i}"/>' for i in range(total))
    presentation = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
{sld_ids}
  </p:sldIdLst>
  <p:sldSz cx="{W}" cy="{H}" type="screen16x9"/>
  <p:notesSz cx="{H}" cy="{W}"/>
</p:presentation>"""
    pres_rels = "\n".join(
        [f'  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
        + [f'  <Relationship Id="rId{2 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i + 1}.xml"/>'
           for i in range(total)])
    pres_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
{pres_rels}
</Relationships>"""
    master = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
</p:sldMaster>"""
    master_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"""
    layout = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
</p:sldLayout>"""
    layout_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""
    theme = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="MorphIntro">
  <a:themeElements>
    <a:clrScheme name="MorphIntro">
      <a:dk1><a:srgbClr val="3D2B22"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="5B3A29"/></a:dk2><a:lt2><a:srgbClr val="F9F4EA"/></a:lt2>
      <a:accent1><a:srgbClr val="E63946"/></a:accent1><a:accent2><a:srgbClr val="FFD93D"/></a:accent2>
      <a:accent3><a:srgbClr val="F6B48A"/></a:accent3><a:accent4><a:srgbClr val="6FAE5B"/></a:accent4>
      <a:accent5><a:srgbClr val="E8707F"/></a:accent5><a:accent6><a:srgbClr val="B98B6E"/></a:accent6>
      <a:hlink><a:srgbClr val="E63946"/></a:hlink><a:folHlink><a:srgbClr val="5B3A29"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="MorphIntro">
      <a:majorFont><a:latin typeface="Arial Rounded MT Bold"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="MorphIntro">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"""
    media_rels = "\n".join(
        f'  <Relationship Id="{rid[name]}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{name}"/>'
        for name in media)
    slide_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
{media_rels}
</Relationships>"""

    parts = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": root_rels,
        "ppt/presentation.xml": presentation,
        "ppt/_rels/presentation.xml.rels": pres_rels,
        "ppt/slideMasters/slideMaster1.xml": master,
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": master_rels,
        "ppt/slideLayouts/slideLayout1.xml": layout,
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": layout_rels,
        "ppt/theme/theme1.xml": theme,
    }
    for i, sxml in enumerate(slides_xml, start=1):
        parts[f"ppt/slides/slide{i}.xml"] = sxml
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = slide_rels

    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in parts.items():
            ET.fromstring(content.encode("utf-8"))  # fail fast on invalid XML
            zf.writestr(name, content.encode("utf-8"))
        for name, path in media.items():
            zf.write(path, f"ppt/media/{name}")


def main():
    ap = argparse.ArgumentParser(description="Generate a 2-slide Morph character intro (logo -> collage reveal).")
    ap.add_argument("--config", help="JSON config (optional; built-in demo when omitted).")
    ap.add_argument("--output", default="Morph_Character_Intro.pptx", help="Output .pptx path.")
    args = ap.parse_args()

    config, base_dir = DEFAULT_CONFIG, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
