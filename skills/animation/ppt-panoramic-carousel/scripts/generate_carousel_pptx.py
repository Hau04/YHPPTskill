#!/usr/bin/env python3
"""Generate a curved panoramic photo carousel PowerPoint deck (native Morph, no add-ins).

One slide per photo. All photos sit side by side as separate picture "cards" in one long row; on slide k the
row is shifted so photo k is centred, and Morph (平滑) glides the whole row to the next photo on each click.
Black top and bottom frames with a concave curve and a soft white glow (30 pt by default) turn the slide into
a curved cinema screen; the neighbouring photos peek in at the sides behind a dark fade. Title and subtitles
sit in the top band, a per-photo caption and a page counter in the bottom band. Every part stays editable.

Usage:
  python generate_carousel_pptx.py --output Panoramic_Carousel.pptx            # built-in demo (4 photos)
  python generate_carousel_pptx.py --config carousel_config.json --output out.pptx
"""

import argparse
import json
import os
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape

import numpy as np
from PIL import Image, ImageFilter, ImageOps

W = 12192000  # 13.333 in (16:9)
H = 6858000   # 7.5 in

DEFAULTS = {
    "title": "Around the World",
    "en_subtitle": "ONE THEME  ·  MANY PHOTOS",
    "subtitle": "Many photos on one theme, one smooth glide",
    "caption": "Click to glide to the next photo.",
    "photos": [],                 # 3-12 items: "path.jpg" or {"image_path": ..., "caption": ...}; [] = demo
    "title_hex": "FACC15",
    "text_hex": "F8FAFC",         # subtitle + caption
    "sub_hex": "CBD5E1",          # English subtitle + counter
    "card_width": 0.70,           # photo card width, fraction of slide width (1 = one photo per screen)
    "gap": 0.015,                 # gap between cards, fraction of slide width
    "band_center": 0.24,          # black band depth at the centre, fraction of slide height
    "band_edge": 0.13,            # black band depth at the left/right edge (smaller = stronger curve)
    "glow_pt": 30,                # white glow size on the curved edges, 0 = none
    "glow_hex": "FFFFFF",
    "glow_alpha": 0.6,
    "vignette": True,             # dark fade over the neighbouring photos at the sides
    "counter": True,              # "01 / 04" in the bottom band
    "morph_sec": 1.2,
    "auto_advance_sec": None,     # e.g. 3 = advance automatically (kiosk / loop playback)
}

DEMO = [("Misty Highlands", ((250, 214, 160), (120, 160, 110), (70, 120, 80))),
        ("Turquoise Bay", ((150, 205, 235), (40, 170, 180), (240, 225, 190))),
        ("Above the Clouds", ((255, 170, 120), (110, 90, 120), (240, 235, 245))),
        ("City at Dusk", ((40, 60, 120), (25, 30, 60), (255, 200, 90)))]


# ---------------------------------------------------------------- images

def demo_photo(path, k):
    """Original generated landscapes for the built-in demo (sky gradient, sun, layered hills)."""
    _, (sky, hill, accent) = DEMO[k % len(DEMO)]
    w, h = 1600, 1200
    rng = np.random.default_rng(k + 11)
    y = np.linspace(0, 1, h)[:, None, None]
    img = np.array(sky, float) * (1 - y * 0.5) + np.array(accent, float) * (y * 0.25)
    img = np.broadcast_to(img, (h, w, 3)).copy()
    xs = np.linspace(0, 1, w)
    yy = np.linspace(0, 1, h)[:, None]
    sun = np.exp(-(((xs[None, :] - 0.5) ** 2) * 6 + ((yy - 0.38) ** 2) * 10) * 30)[..., None]
    img = img * (1 - sun) + np.array((255, 244, 214), float) * sun
    for layer in range(3):
        base = 0.52 + layer * 0.1
        ridge = base + 0.06 * np.sin(xs * (4 + layer * 3) + k + layer) + 0.02 * np.sin(xs * 21 + layer)
        col = np.array(hill, float) * (1 - layer * 0.25)
        img = np.where((yy >= ridge[None, :])[..., None], col, img)
    img += rng.normal(0, 3, img.shape)
    Image.fromarray(np.clip(img, 0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1)).save(path, quality=90)


def crop_to(src, dst, aspect, height_px=1080):
    im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
    w, h = im.size
    if w / h > aspect:
        nw = int(h * aspect)
        im = im.crop(((w - nw) // 2, 0, (w - nw) // 2 + nw, h))
    else:
        nh = int(w / aspect)
        im = im.crop((0, (h - nh) // 2, w, (h - nh) // 2 + nh))
    im.resize((int(height_px * aspect), height_px), Image.LANCZOS).save(dst, "JPEG", quality=88)


# ---------------------------------------------------------------- shapes

def units(text):
    return max((sum(1.0 if ord(c) > 0x2E80 else (0.3 if c == " " else 0.56) for c in line)
                for line in str(text).split("\n")), default=0)


def fit_font(text, width_emu, max_sz, min_sz=1800):
    fit = int(width_emu / 12700 / max(units(text), 1) * 100 * 0.95)
    return max(min_sz, min(max_sz, fit // 100 * 100))


def pic_xml(sid, name, rid, x, cx):
    return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="0"/><a:ext cx="{int(cx)}" cy="{H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>"""


def vignette_xml(sid, name, x, cx, ang):
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="0"/><a:ext cx="{int(cx)}" cy="{H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:gradFill rotWithShape="1"><a:gsLst>
            <a:gs pos="0"><a:srgbClr val="000000"><a:alpha val="78000"/></a:srgbClr></a:gs>
            <a:gs pos="100000"><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst>
            <a:lin ang="{ang}" scaled="0"/></a:gradFill><a:ln><a:noFill/></a:ln></p:spPr>
      </p:sp>"""


def curved_band_xml(sid, name, top, dc, de, s):
    """Black band, concave edge: depth dc at the centre, de at the slide edges (quadratic Bézier)."""
    yc = int(2 * dc - de)                 # control point so the curve passes through dc at the centre
    box_h = max(yc, int(dc), 1)
    if top:
        path = (f'<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="{W}" y="0"/></a:lnTo>'
                f'<a:lnTo><a:pt x="{W}" y="{int(de)}"/></a:lnTo>'
                f'<a:quadBezTo><a:pt x="{W // 2}" y="{yc}"/><a:pt x="0" y="{int(de)}"/></a:quadBezTo><a:close/>')
        y = 0
    else:
        path = (f'<a:moveTo><a:pt x="0" y="{box_h}"/></a:moveTo><a:lnTo><a:pt x="{W}" y="{box_h}"/></a:lnTo>'
                f'<a:lnTo><a:pt x="{W}" y="{box_h - int(de)}"/></a:lnTo>'
                f'<a:quadBezTo><a:pt x="{W // 2}" y="{box_h - yc}"/><a:pt x="0" y="{box_h - int(de)}"/></a:quadBezTo><a:close/>')
        y = H - box_h
    glow = ""
    if float(s["glow_pt"]) > 0:
        glow = (f'<a:effectLst><a:glow rad="{int(float(s["glow_pt"]) * 12700)}"><a:srgbClr val="{s["glow_hex"]}">'
                f'<a:alpha val="{int(float(s["glow_alpha"]) * 100000)}"/></a:srgbClr></a:glow></a:effectLst>')
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="{y}"/><a:ext cx="{W}" cy="{box_h}"/></a:xfrm>
          <a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>
            <a:pathLst><a:path w="{W}" h="{box_h}">{path}</a:path></a:pathLst></a:custGeom>
          <a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:ln><a:noFill/></a:ln>{glow}</p:spPr>
      </p:sp>"""


def text_xml(sid, name, x, y, cx, cy, text, sz, color, bold=0, spc=0, align="ctr", anchor="ctr", line_pct=100):
    paras = "".join(
        f"""<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="{line_pct * 1000}"/></a:lnSpc></a:pPr>
            <a:r><a:rPr lang="zh-CN" sz="{sz}" b="{bold}" spc="{spc}" dirty="0"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>
              <a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>{escape(line)}</a:t></a:r></a:p>"""
        for line in str(text).split("\n"))
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
        <p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:normAutofit/></a:bodyPr><a:lstStyle/>{paras}</p:txBody>
      </p:sp>"""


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


def slide_xml(s, k, n):
    cw, gap = W * float(s["card_width"]), W * float(s["gap"])
    dc, de = H * float(s["band_center"]), H * float(s["band_edge"])
    shapes = []
    for i in range(n):  # photo cards: card k centred
        x = W / 2 - cw / 2 + (i - k) * (cw + gap)
        shapes.append(pic_xml(10 + i, f"!!photo{i + 1}", f"rId{10 + i}", x, cw))
    if s["vignette"] and float(s["card_width"]) < 1:
        vw = int((W - cw) / 2 + 350000)
        shapes += [vignette_xml(3, "!!fade_left", 0, vw, 0), vignette_xml(4, "!!fade_right", W - vw, vw, 10800000)]
    shapes += [curved_band_xml(5, "!!band_top", True, dc, de, s), curved_band_xml(6, "!!band_bottom", False, dc, de, s)]

    # top band: title, English subtitle, subtitle (centred, inside the band's deepest part)
    tw = int(W * 0.62)
    tx = (W - tw) // 2
    title_sz = fit_font(s["title"], tw, 3600)
    th = int(title_sz / 100 * 12700 * 1.3)
    y = int(dc * 0.10)
    shapes.append(text_xml(30, "!!title", tx, y, tw, th, s["title"], title_sz, s["title_hex"], bold=1))
    y += th + 30000
    if s["en_subtitle"]:
        shapes.append(text_xml(31, "!!en_subtitle", tx, y, tw, 230000, s["en_subtitle"], 1050, s["sub_hex"], spc=200))
        y += 230000 + 40000
    if s["subtitle"]:
        shapes.append(text_xml(32, "!!subtitle", tx, y, tw, 300000, s["subtitle"], 1400, s["text_hex"]))

    # bottom band: caption for this photo + counter
    cap = s["captions"][k]
    if cap:
        cwid = int(W * 0.56)
        shapes.append(text_xml(33, "!!caption", (W - cwid) // 2, int(H - dc + dc * 0.2), cwid, int(dc * 0.62), cap,
                               1250, s["text_hex"], line_pct=140))
    if s["counter"]:
        shapes.append(text_xml(34, "!!counter", W - 1750000, H - int(de * 0.72), 1200000, 300000,
                               f"{k + 1:02d} / {n:02d}", 1200, s["sub_hex"], bold=1, spc=150, align="r"))
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>{''.join(shapes)}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{transition_xml(s, k > 0)}
</p:sld>"""


# ---------------------------------------------------------------- config

def normalize_config(config, base_dir="."):
    s = dict(DEFAULTS)
    s.update({k: v for k, v in config.items() if v is not None})
    if not str(s.get("title", "")).strip():
        raise SystemExit("title is required")
    for k in ("en_subtitle", "subtitle", "caption"):
        s[k] = str(s.get(k) or "")
    raw = s.get("photos") or []
    if not isinstance(raw, list):
        raise SystemExit("photos: must be a list")
    if raw and not 3 <= len(raw) <= 12:
        raise SystemExit("photos: need 3-12 photos")
    checks = [("card_width", 0.5, 1.0), ("gap", 0.0, 0.1), ("band_center", 0.1, 0.35), ("glow_pt", 0, 60),
              ("glow_alpha", 0.0, 1.0), ("morph_sec", 0.3, 5.0)]
    for key, lo, hi in checks:
        if not lo <= float(s[key]) <= hi:
            raise SystemExit(f"{key} must be {lo}..{hi}")
    if not 0 <= float(s["band_edge"]) <= float(s["band_center"]):
        raise SystemExit("band_edge must be 0..band_center")
    if s["auto_advance_sec"] is not None and not 0.5 <= float(s["auto_advance_sec"]) <= 60:
        raise SystemExit("auto_advance_sec must be 0.5..60 (or null)")
    for k in ("title_hex", "text_hex", "sub_hex", "glow_hex"):
        s[k] = str(s[k]).lstrip("#").upper()
    paths, captions = [], []
    for i, item in enumerate(raw, start=1):
        if isinstance(item, str):
            item = {"image_path": item}
        if not isinstance(item, dict):
            raise SystemExit(f"photo {i}: must be a path or an object")
        p = item.get("image_path")
        if p:  # null / missing = generated placeholder landscape (handy for drafts and tests)
            p = os.path.expanduser(str(p))
            p = p if os.path.isabs(p) else os.path.join(base_dir, p)
            if not os.path.exists(p):
                raise SystemExit(f"photo {i}: image not found: {p}")
        paths.append(p or None)
        captions.append(str(item["caption"]) if item.get("caption") is not None else s["caption"])
    if not raw:  # built-in demo
        paths = [None] * len(DEMO)
        captions = [f"{name} - an original generated demo photo. Replace it with your own." for name, _ in DEMO]
    s["paths"], s["captions"] = paths, captions
    return s


# ---------------------------------------------------------------- package

def build_pptx(s, output_path):
    n = len(s["paths"])
    aspect = float(s["card_width"]) * W / H
    with tempfile.TemporaryDirectory() as tmp:
        photos = []
        for k, p in enumerate(s["paths"]):
            out = os.path.join(tmp, f"photo{k + 1}.jpg")
            if p is None:
                raw = os.path.join(tmp, f"demo{k}.jpg")
                demo_photo(raw, k)
                p = raw
            crop_to(p, out, aspect)
            photos.append(out)
        slides = [slide_xml(s, k, n) for k in range(n)]
        write_package(output_path, slides, photos)
    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, {n} slides)")


def write_package(output_path, slides, photos):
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
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PanoramicCarousel">
  <a:themeElements>
    <a:clrScheme name="PanoramicCarousel">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="FACC15"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2>
      <a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="3B82F6"/></a:accent4>
      <a:accent5><a:srgbClr val="EF4444"/></a:accent5><a:accent6><a:srgbClr val="6B7280"/></a:accent6>
      <a:hlink><a:srgbClr val="FACC15"/></a:hlink><a:folHlink><a:srgbClr val="F59E0B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="PanoramicCarousel">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="PanoramicCarousel">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>""",
    }
    rel_img = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
    img_rels = "\n".join(f'  <Relationship Id="rId{10 + k}" Type="{rel_img}" Target="../media/photo{k + 1}.jpg"/>'
                         for k in range(len(photos)))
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
        for k, p in enumerate(photos, start=1):
            zf.write(p, f"ppt/media/photo{k}.jpg")


def main():
    ap = argparse.ArgumentParser(description="Generate a curved panoramic photo carousel deck (Morph).")
    ap.add_argument("--config", help="JSON config (optional; built-in 4-photo demo when omitted).")
    ap.add_argument("--output", default="Panoramic_Carousel.pptx", help="Output .pptx path.")
    args = ap.parse_args()
    config, base_dir = {}, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
