#!/usr/bin/env python3
"""Generate "one photo + one paragraph" PowerPoint slides with a frosted diamond-window mask.

Each slide:
- full-bleed photo on the bottom layer with a native Grow/Shrink emphasis animation
  (100% -> 112% over 10 s, starts by itself when the slide appears) - a slow "Ken Burns" zoom;
- one editable freeform shape on top: a white overlay (80% opaque) with 6 diamond windows cut
  out of it, so the sharp photo shows through the windows and the rest of the slide is softened;
- title, small label, subtitle and body text on the soft side.
Several slides alternate the windows right / left.
"""

import argparse
import json
import os
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

import numpy as np
from PIL import Image, ImageFilter

W = 12192000  # 13.333 in (16:9)
H = 6858000   # 7.5 in
SQRT2 = 2 ** 0.5

SLIDE_DEFAULTS = {
    "title": "Misty Highlands",
    "label": "NATURE  ·  01",
    "subtitle": "Where quiet ridges fade into the morning haze",
    "body": "Layer after layer, the hills soften into the mist until only their outlines remain. "
            "One photo and one short paragraph are enough - the windows keep the picture sharp, "
            "the frosted layer keeps the words easy to read.",
    "image_path": None,
    "side": None,                 # "right" (windows right, text left) or "left"; None = alternate
    "mask_hex": "FFFFFF",
    "mask_transparency": 0.20,    # 0 = solid, 1 = invisible
    "accent_hex": "2F6B4F",
    "text_hex": "1F2937",
    "window_border_pt": 1.75,     # white line around each window, 0 = none
    "zoom_percent": 112,
    "zoom_duration_sec": 10,
}

# Diamond windows on a diagonal lattice: (i, j) -> centre (x0 + i*a, y0 + j*a). 6 staggered cells.
PATTERN = [(1, -1), (3, -1), (0, 0), (2, 0), (1, 1), (3, 1)]
R = 1200000          # half-diagonal of one diamond (EMU)
GAP = 120000         # gap between neighbouring windows (EMU)
MARGIN = 450000      # from the slide edge to the outermost window


# ---------------------------------------------------------------- images

def default_photo(path, seed=3):
    """Original generated landscape: layered misty ridges (used when no image_path is given)."""
    w, h = 1920, 1080
    rng = np.random.default_rng(seed)
    y = np.linspace(0, 1, h)[:, None]
    sky_top, sky_bot = np.array([176, 196, 206]), np.array([236, 230, 216])
    img = sky_top * (1 - y[..., None]) + sky_bot * y[..., None]
    img = np.repeat(img, w, axis=1)
    fog = np.array([232, 234, 230])
    xs = np.linspace(0, 1, w)
    layers = [(0.42, 0.10, (110, 140, 140)), (0.52, 0.09, (86, 118, 110)), (0.62, 0.08, (62, 96, 82)),
              (0.73, 0.07, (44, 76, 62)), (0.85, 0.06, (28, 54, 44))]
    for k, (base, amp, col) in enumerate(layers):
        ridge = base + sum(amp / (n + 1) * np.sin(2 * np.pi * (n + 1.3) * xs + rng.uniform(0, 6)) for n in range(4))
        ridge += rng.normal(0, 0.002, w).cumsum() * 0.05
        mask = (np.arange(h)[:, None] / h) >= ridge[None, :]
        depth = 1 - k / len(layers)
        c = np.array(col) * (1 - 0.55 * depth) + fog * 0.55 * depth
        img[mask] = c
        band = np.exp(-((np.arange(h)[:, None] / h - ridge[None, :] - 0.03) ** 2) / 0.0012)
        img = img * (1 - 0.35 * band[..., None]) + fog * 0.35 * band[..., None]
    im = Image.fromarray(np.clip(img, 0, 255).astype(np.uint8), "RGB").filter(ImageFilter.GaussianBlur(1.2))
    im.save(path, "JPEG", quality=90)


def cover_16x9(src, dst):
    """Crop any photo to 16:9 (centre), resize to max 1920 px wide, save as JPEG."""
    with Image.open(src) as im:
        im = im.convert("RGB")
        tw = min(im.width, int(im.height * 16 / 9))
        th = int(tw * 9 / 16)
        left, top = (im.width - tw) // 2, (im.height - th) // 2
        im = im.crop((left, top, left + tw, top + th))
        if im.width > 1920:
            im = im.resize((1920, 1080), Image.LANCZOS)
        im.save(dst, "JPEG", quality=88)


# ---------------------------------------------------------------- geometry

def window_centres(side):
    a = R + GAP / SQRT2
    x0 = W - MARGIN - R - 3 * a
    y0 = H / 2
    pts = [(x0 + i * a, y0 + j * a) for i, j in PATTERN]
    if side == "left":
        pts = [(W - x, y) for x, y in pts]
    return pts


def text_column(side):
    """(x, width) of the text column on the frosted side."""
    a = R + GAP / SQRT2
    cluster_w = 3 * a + 2 * R
    width = W - MARGIN - cluster_w - 450000 - 750000
    x = 750000 if side == "right" else W - 750000 - width
    return x, width


def fit_font(text, width_emu, max_sz, min_sz=2000):
    units = max((sum(1.0 if ord(ch) > 0x2E80 else (0.3 if ch == " " else 0.58) for ch in line)
                 for line in str(text).split("\n")), default=1)
    fit = int(width_emu / 12700 / max(units, 1) * 100)
    return max(min_sz, min(max_sz, fit // 100 * 100))


# ---------------------------------------------------------------- XML pieces

def mask_xml(shape_id, centres, mask_hex, transparency):
    """One freeform: slide rectangle (clockwise) + diamond holes (counter-clockwise) in a single path."""
    alpha = int(round((1 - transparency) * 100000))
    cmds = [f'<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="{W}" y="0"/></a:lnTo>'
            f'<a:lnTo><a:pt x="{W}" y="{H}"/></a:lnTo><a:lnTo><a:pt x="0" y="{H}"/></a:lnTo><a:close/>']
    for cx, cy in centres:
        cx, cy = int(cx), int(cy)
        cmds.append(f'<a:moveTo><a:pt x="{cx}" y="{cy - R}"/></a:moveTo><a:lnTo><a:pt x="{cx - R}" y="{cy}"/></a:lnTo>'
                    f'<a:lnTo><a:pt x="{cx}" y="{cy + R}"/></a:lnTo><a:lnTo><a:pt x="{cx + R}" y="{cy}"/></a:lnTo><a:close/>')
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{shape_id}" name="Frosted Mask"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="{W}" cy="{H}"/></a:xfrm>
          <a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>
            <a:pathLst><a:path w="{W}" h="{H}">{''.join(cmds)}</a:path></a:pathLst>
          </a:custGeom>
          <a:solidFill><a:srgbClr val="{mask_hex}"><a:alpha val="{alpha}"/></a:srgbClr></a:solidFill>
          <a:ln><a:noFill/></a:ln>
        </p:spPr>
      </p:sp>"""


def outline_xml(shape_id, name, cx, cy, r, line_hex, width_emu, alpha=100000):
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="{int(cx - r)}" y="{int(cy - r)}"/><a:ext cx="{int(2 * r)}" cy="{int(2 * r)}"/></a:xfrm>
          <a:prstGeom prst="diamond"><a:avLst/></a:prstGeom><a:noFill/>
          <a:ln w="{int(width_emu)}"><a:solidFill><a:srgbClr val="{line_hex}"><a:alpha val="{alpha}"/></a:srgbClr></a:solidFill></a:ln>
        </p:spPr>
      </p:sp>"""


def pic_xml(shape_id, rid):
    return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{shape_id}" name="Background Photo"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{W}" cy="{H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>"""


def text_xml(shape_id, name, x, y, cx, cy, text, sz, color, bold=0, spc=0, line_pct=100, align="l", anchor="t"):
    spc_attr = f' spc="{spc}"' if spc else ""
    paras = "".join(
        f'<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="{line_pct * 1000}"/></a:lnSpc></a:pPr>'
        f'<a:r><a:rPr lang="en-US" altLang="zh-CN" sz="{sz}" b="{bold}"{spc_attr} dirty="0">'
        f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
        f'<a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface="Segoe UI"/></a:rPr>'
        f'<a:t>{escape(line)}</a:t></a:r></a:p>'
        for line in str(text).split("\n"))
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody>
      </p:sp>"""


def rect_xml(shape_id, name, x, y, cx, cy, fill_hex):
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>
      </p:sp>"""


def zoom_timing_xml(spid, percent, duration_ms):
    """Grow/Shrink emphasis (presetID 6) that starts With Previous when the slide appears."""
    by = int(percent * 1000)
    return f"""
  <p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
    <p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
      <p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>
        <p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
          <p:par><p:cTn id="5" presetID="6" presetClass="emph" presetSubtype="0" fill="hold" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
            <p:animScale><p:cBhvr><p:cTn id="6" dur="{duration_ms}" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr><p:by x="{by}" y="{by}"/></p:animScale>
          </p:childTnLst></p:cTn></p:par>
        </p:childTnLst></p:cTn></p:par>
      </p:childTnLst></p:cTn></p:par>
    </p:childTnLst></p:cTn>
    <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
    <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
  </p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"""


FADE = '\n  <p:transition spd="slow"><p:fade/></p:transition>'


def slide_xml(s, side, rid, first):
    centres = window_centres(side)
    tx, tw = text_column(side)
    acc, txt = s["accent_hex"], s["text_hex"]
    align = "l" if side == "right" else "r"
    title_sz = fit_font(s["title"], tw, 5400)
    shapes = [pic_xml(2, rid), mask_xml(3, centres, s["mask_hex"], s["mask_transparency"])]
    if s["window_border_pt"]:
        for k, (cx, cy) in enumerate(centres):
            shapes.append(outline_xml(10 + k, f"Window Border {k + 1}", cx, cy, R, "FFFFFF", s["window_border_pt"] * 12700))
    # small accent diamond outline at the open corner of the cluster
    ax = centres[0][0] - (R + GAP / SQRT2) * (1 if side == "right" else -1)
    shapes.append(outline_xml(19, "Accent Diamond", ax, centres[0][1], R * 0.32, acc, 19050, 80000))
    rule_x = tx if side == "right" else tx + tw - 640000
    shapes += [
        text_xml(20, "Label", tx, 1450000, tw, 380000, s["label"], 1200, acc, bold=1, spc=300, align=align),
        text_xml(21, "Title", tx, 1850000, tw, 1150000, s["title"], title_sz, txt, bold=1, align=align, anchor="ctr"),
        rect_xml(22, "Accent Rule", rule_x, 3120000, 640000, 45720, acc),
        text_xml(23, "Subtitle", tx, 3330000, tw, 760000, s["subtitle"], 1600, "4B5563", align=align, line_pct=120),
        text_xml(24, "Body", tx, 4180000, tw, 2100000, s["body"], 1300, "374151", align=align, line_pct=160),
    ]
    timing = zoom_timing_xml(2, s["zoom_percent"], int(s["zoom_duration_sec"] * 1000)) if s["zoom_percent"] != 100 else ""
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      {''.join(shapes)}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{'' if first else FADE}{timing}
</p:sld>"""


# ---------------------------------------------------------------- config

def normalize_config(config, base_dir="."):
    """Accept one slide (flat keys) or {"slides": [...]} with shared keys at the top level."""
    shared = {k: v for k, v in config.items() if k != "slides" and v is not None}
    raw = config.get("slides") or [{}]
    if not isinstance(raw, list) or not raw:
        raise SystemExit("slides: must be a non-empty list")

    def resolve(p):
        if not p:
            return None
        p = os.path.expanduser(p)
        p = p if os.path.isabs(p) else os.path.join(base_dir, p)
        if not os.path.exists(p):
            raise SystemExit(f"image not found: {p}")
        return p

    slides = []
    for i, item in enumerate(raw, start=1):
        s = dict(SLIDE_DEFAULTS)
        s.update(shared)
        s.update({k: v for k, v in item.items() if v is not None})
        if not str(s.get("title", "")).strip() and not str(s.get("body", "")).strip():
            raise SystemExit(f"slide {i}: title or body is required")
        if not 0 <= float(s["mask_transparency"]) < 1:
            raise SystemExit(f"slide {i}: mask_transparency must be 0..0.99")
        if not 100 <= float(s["zoom_percent"]) <= 200:
            raise SystemExit(f"slide {i}: zoom_percent must be 100..200 (100 = no zoom)")
        if not 0.5 <= float(s["zoom_duration_sec"]) <= 60:
            raise SystemExit(f"slide {i}: zoom_duration_sec must be 0.5..60")
        s["side"] = s["side"] or ("right" if i % 2 else "left")
        if s["side"] not in ("right", "left"):
            raise SystemExit(f"slide {i}: side must be 'right' or 'left'")
        for k in ("mask_hex", "accent_hex", "text_hex"):
            s[k] = str(s[k]).lstrip("#").upper()
        s["image_path"] = resolve(s.get("image_path"))
        slides.append(s)
    return slides


# ---------------------------------------------------------------- package

def build_pptx(slides, output_path):
    with tempfile.TemporaryDirectory() as tmp:
        photos = []
        for i, s in enumerate(slides, start=1):
            p = os.path.join(tmp, f"photo{i}.jpg")
            if s["image_path"]:
                cover_16x9(s["image_path"], p)
            else:
                default_photo(p)
            photos.append(p)
        xmls = [slide_xml(s, s["side"], "rId2", i == 0) for i, s in enumerate(slides)]
        write_package(output_path, xmls, photos)
    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, {len(slides)} slides)")


def write_package(output_path, slides_xml, photos):
    n = len(slides_xml)
    rel_slide = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
    overrides = "\n".join(
        f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, n + 1))
    parts = {
        "[Content_Types].xml": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="jpg" ContentType="image/jpeg"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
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
""" + "\n".join(f'  <Relationship Id="rId{2 + i}" Type="{rel_slide}" Target="slides/slide{i + 1}.xml"/>' for i in range(n)) + """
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
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="DiamondMask">
  <a:themeElements>
    <a:clrScheme name="DiamondMask">
      <a:dk1><a:srgbClr val="1F2937"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="374151"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="2F6B4F"/></a:accent1><a:accent2><a:srgbClr val="8AA399"/></a:accent2>
      <a:accent3><a:srgbClr val="C9A66B"/></a:accent3><a:accent4><a:srgbClr val="4B6A88"/></a:accent4>
      <a:accent5><a:srgbClr val="A3B18A"/></a:accent5><a:accent6><a:srgbClr val="6B7280"/></a:accent6>
      <a:hlink><a:srgbClr val="2F6B4F"/></a:hlink><a:folHlink><a:srgbClr val="4B6A88"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="DiamondMask">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="DiamondMask">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>""",
    }
    for i, sxml in enumerate(slides_xml, start=1):
        parts[f"ppt/slides/slide{i}.xml"] = sxml
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/photo{i}.jpg"/>
</Relationships>"""

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in parts.items():
            ET.fromstring(content.encode("utf-8"))  # fail fast on invalid XML
            zf.writestr(name, content.encode("utf-8"))
        for i, p in enumerate(photos, start=1):
            zf.write(p, f"ppt/media/photo{i}.jpg")


def main():
    ap = argparse.ArgumentParser(description="Generate frosted diamond-window photo slides with a slow zoom.")
    ap.add_argument("--config", help="JSON config (optional; built-in demo slide when omitted).")
    ap.add_argument("--output", default="Diamond_Mask_Zoom.pptx", help="Output .pptx path.")
    args = ap.parse_args()
    config, base_dir = {}, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
