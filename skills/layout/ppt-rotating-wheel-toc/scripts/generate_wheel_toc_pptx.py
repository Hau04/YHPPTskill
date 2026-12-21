#!/usr/bin/env python3
"""Generate a rotating wheel table-of-contents PowerPoint deck (native Morph, no add-ins).

A half wheel rises from the bottom centre of a dimmed photo backdrop: a frosted hub with the "Contents" title,
two photo rings and a fan of translucent sectors, one per section (3-6). On the first click the rings
counter-rotate into place, the fan blooms out of the hub and the section labels fly out into their sectors.
Optional "focus" slides then turn the dial so each section in turn sits at the top, highlighted - use them as
section dividers before each part of the talk. Every part stays an editable PowerPoint shape.

Usage:
  python generate_wheel_toc_pptx.py --output Rotating_Wheel_TOC.pptx              # built-in demo
  python generate_wheel_toc_pptx.py --config toc_config.json --output out.pptx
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
from PIL import Image, ImageDraw, ImageFilter, ImageOps

W = 12192000  # 13.333 in (16:9)
H = 6858000   # 7.5 in

DEFAULTS = {
    "hub_title": "Contents",
    "hub_subtitle": "AGENDA",
    "sections": [],               # 3-6 items: {"title": ..., "desc": ...}; [] = demo sections
    "image_path": None,           # backdrop photo; null = generated mountain landscape
    "accent_hex": "FACC15",       # section numbers + highlighted sector
    "text_hex": "FFFFFF",
    "desc_hex": "E5E7EB",
    "shade": 0.45,                # darkness of the overlay on the backdrop (0-0.9)
    "sector_alpha": 0.16,         # white fill opacity of the fan sectors
    "focus_slides": True,         # add one slide per section: the dial turns that section to the top
    "spin_deg": 90,               # how far the rings counter-rotate on the first click
    "morph_sec": 1.6,
    "auto_advance_sec": None,
}

DEMO_SECTIONS = [
    {"title": "Where We Are", "desc": "Results and key numbers"},
    {"title": "What Changed", "desc": "Market and customer shifts"},
    {"title": "Our Plan", "desc": "Three priorities for next year"},
    {"title": "Team & Budget", "desc": "People, time and money"},
    {"title": "Next Steps", "desc": "Decisions we need today"},
]

# geometry (EMU), wheel centre near the bottom edge
CX, CY = W // 2, int(H * 0.94)
R_HUB = 1250000
R_IN1, R_OUT1 = 1420000, 1760000      # inner photo ring
R_IN2, R_OUT2 = 1900000, 2300000      # outer photo ring
R_FAN_IN, R_FAN_OUT = 2440000, 5750000
R_ITEM = 4080000
R_FAN_COLLAPSED = 1300000


# ---------------------------------------------------------------- images

def demo_backdrop(path):
    """Original generated mountain landscape at dusk (gradient sky, layered ridges, lake)."""
    w, h = 1920, 1080
    rng = np.random.default_rng(7)
    y = np.linspace(0, 1, h)[:, None, None]
    sky = np.array((255, 196, 160), float) * (1 - y) + np.array((60, 80, 140), float) * y
    img = np.broadcast_to(sky[::-1], (h, w, 3)).copy()
    xs = np.linspace(0, 1, w)
    yy = np.linspace(0, 1, h)[:, None]
    cols = [(120, 120, 160), (80, 90, 130), (45, 60, 90)]
    for k, col in enumerate(cols):
        ridge = 0.38 + k * 0.1 - 0.16 * np.exp(-((xs - 0.5 + 0.12 * k) ** 2) * (18 - 4 * k)) \
            + 0.025 * np.sin(xs * (13 + 5 * k) + k) + 0.01 * np.sin(xs * 57 + k)
        img = np.where((yy >= ridge[None, :])[..., None], np.array(col, float), img)
    lake = yy > 0.78
    img = np.where(lake[..., None], img[::-1] * 0.55 + np.array((30, 50, 80)) * 0.45, img)
    img += rng.normal(0, 2.5, img.shape)
    Image.fromarray(np.clip(img, 0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1.2)).save(path, quality=90)


def cover_crop(src, size):
    im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
    return ImageOps.fit(im, size, Image.LANCZOS, centering=(0.5, 0.5))


def ring_png(backdrop, dst, r_in, r_out, zoom):
    """Annulus cut from the backdrop (slightly zoomed, so it reads as its own layer), transparent elsewhere."""
    px = 1920 / W
    size = int(2 * r_out * px)
    src = backdrop.resize((int(1920 * zoom), int(1080 * zoom)), Image.LANCZOS)
    cx, cy = CX * px * zoom, min(CY * px * zoom, src.size[1] - size / 2)
    box = (int(cx - size / 2), int(cy - size / 2))
    crop = src.crop((box[0], box[1], box[0] + size, box[1] + size))
    ss = 3  # supersampled mask for smooth edges
    mask = Image.new("L", (size * ss, size * ss), 0)
    d = ImageDraw.Draw(mask)
    d.ellipse((0, 0, size * ss - 1, size * ss - 1), fill=255)
    hole = (r_out - r_in) * px * ss
    d.ellipse((hole, hole, size * ss - 1 - hole, size * ss - 1 - hole), fill=0)
    crop.putalpha(mask.resize((size, size), Image.LANCZOS))
    crop.save(dst)


# ---------------------------------------------------------------- shapes

def units(text):
    return sum(1.0 if ord(c) > 0x2E80 else (0.3 if c == " " else 0.58) for c in str(text))


def fit_size(text, width_emu, max_sz, min_sz=900):
    fit = int(width_emu / 12700 / max(units(text), 1) * 100 * 0.95)
    return max(min_sz, min(max_sz, fit // 50 * 50))


def alpha(a):
    return f'<a:alpha val="{int(round(a * 100000))}"/>'


def pic_xml(sid, name, rid, x, y, cx, cy, rot=0, shadow=False):
    rot_attr = f' rot="{int(rot * 60000) % 21600000}"' if rot else ""
    eff = ('<a:effectLst><a:outerShdw blurRad="254000" dist="0" algn="ctr" rotWithShape="0">'
           '<a:srgbClr val="000000"><a:alpha val="55000"/></a:srgbClr></a:outerShdw></a:effectLst>') if shadow else ""
    return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm{rot_attr}><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>{eff}</p:spPr>
      </p:pic>"""


def shade_xml(sid, a):
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="!!shade"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{W}" cy="{H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:gradFill rotWithShape="1"><a:gsLst>
            <a:gs pos="0"><a:srgbClr val="000000">{alpha(min(0.95, a * 0.75))}</a:srgbClr></a:gs>
            <a:gs pos="100000"><a:srgbClr val="000000">{alpha(min(0.95, a * 1.25))}</a:srgbClr></a:gs></a:gsLst>
            <a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln><a:noFill/></a:ln></p:spPr>
      </p:sp>"""


def sector_xml(sid, name, r_box, a1, a2, rot, fill_hex, fill_a, line_a):
    """Annular sector between math angles a1<a2 (deg, CCW from 3 o'clock), drawn in a square box the size of the
    whole wheel and centred on the wheel centre - so resizing / rotating the box keeps it on the wheel."""
    d = 2 * r_box
    f_in = R_FAN_IN / R_FAN_OUT
    steps = max(8, int((a2 - a1) / 3))
    pts_out = [(math.cos(math.radians(a1 + (a2 - a1) * t / steps)), math.sin(math.radians(a1 + (a2 - a1) * t / steps)))
               for t in range(steps + 1)]
    pts = [(c, s) for c, s in pts_out] + [(c * f_in, s * f_in) for c, s in reversed(pts_out)]
    P = 100000
    coords = [(int(P / 2 + c * P / 2), int(P / 2 - s * P / 2)) for c, s in pts]
    path = f'<a:moveTo><a:pt x="{coords[0][0]}" y="{coords[0][1]}"/></a:moveTo>' + "".join(
        f'<a:lnTo><a:pt x="{x}" y="{y}"/></a:lnTo>' for x, y in coords[1:]) + "<a:close/>"
    rot_attr = f' rot="{int(rot * 60000) % 21600000}"' if rot else ""
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm{rot_attr}><a:off x="{CX - r_box}" y="{CY - r_box}"/><a:ext cx="{d}" cy="{d}"/></a:xfrm>
          <a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>
            <a:pathLst><a:path w="{P}" h="{P}">{path}</a:path></a:pathLst></a:custGeom>
          <a:solidFill><a:srgbClr val="{fill_hex}">{alpha(fill_a)}</a:srgbClr></a:solidFill>
          <a:ln w="15875"><a:solidFill><a:srgbClr val="FFFFFF">{alpha(line_a)}</a:srgbClr></a:solidFill></a:ln></p:spPr>
      </p:sp>"""


def hub_xml(sid, s):
    d = 2 * R_HUB
    tsz = fit_size(s["hub_title"], int(R_HUB * 1.5), 3200, 1600)
    sub = ""
    if s["hub_subtitle"]:
        sub = f"""<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1100" spc="400" dirty="0"><a:solidFill><a:srgbClr val="{s["desc_hex"]}"/></a:solidFill>
              <a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>{escape(s["hub_subtitle"])}</a:t></a:r></a:p>"""
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="!!hub"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{CX - R_HUB}" y="{CY - R_HUB}"/><a:ext cx="{d}" cy="{d}"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
          <a:gradFill rotWithShape="1"><a:gsLst>
            <a:gs pos="0"><a:srgbClr val="FFFFFF"><a:alpha val="42000"/></a:srgbClr></a:gs>
            <a:gs pos="100000"><a:srgbClr val="FFFFFF"><a:alpha val="14000"/></a:srgbClr></a:gs></a:gsLst>
            <a:lin ang="5400000" scaled="0"/></a:gradFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="80000"/></a:srgbClr></a:solidFill></a:ln>
          <a:effectLst><a:outerShdw blurRad="304800" dist="0" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="45000"/></a:srgbClr></a:outerShdw></a:effectLst></p:spPr>
        <p:txBody><a:bodyPr wrap="none" lIns="0" tIns="{int(R_HUB * 0.28)}" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>
          <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="zh-CN" sz="{tsz}" b="1" spc="300" dirty="0"><a:solidFill><a:srgbClr val="{s["text_hex"]}"/></a:solidFill>
              <a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>{escape(s["hub_title"])}</a:t></a:r></a:p>{sub}
        </p:txBody>
      </p:sp>"""


ITEM_W, ITEM_H = 2150000, 1150000


def item_xml(sid, k, sec, x_c, y_c, s, focus):
    num_hex = s["accent_hex"]
    tsz = fit_size(sec["title"], ITEM_W, 1800, 1100)
    dsz = fit_size(sec["desc"], ITEM_W, 1100, 800) if sec["desc"] else 1100
    bold_title = "1"
    paras = [(f"{k + 1:02d}", 2600 if not focus else 3000, "1", num_hex, "en-US"),
             (sec["title"], tsz, bold_title, s["text_hex"], "zh-CN")]
    if sec["desc"]:
        paras.append((sec["desc"], dsz, "0", s["desc_hex"], "zh-CN"))
    body = "".join(
        f"""<a:p><a:pPr algn="ctr"><a:spcBef><a:spcPts val="{0 if i == 0 else 200}"/></a:spcBef></a:pPr><a:r><a:rPr lang="{lang}" sz="{sz}" b="{b}" dirty="0"><a:solidFill><a:srgbClr val="{col}"/></a:solidFill>
              <a:effectLst><a:outerShdw blurRad="76200" dist="12700" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst>
              <a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>{escape(t)}</a:t></a:r></a:p>"""
        for i, (t, sz, b, col, lang) in enumerate(paras))
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="!!item{k + 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x_c - ITEM_W / 2)}" y="{int(y_c - ITEM_H / 2)}"/><a:ext cx="{ITEM_W}" cy="{ITEM_H}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
        <p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>{body}</p:txBody>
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


def slide_xml(s, state):
    """state: "closed" (before the click), "open" (all sections) or an int k (dial turned to section k)."""
    n = len(s["sections"])
    step = 180.0 / n
    focus = state if isinstance(state, int) else None
    turn = 0.0 if focus is None else 90.0 - (180.0 - (focus + 0.5) * step)   # CCW degrees
    shapes = [pic_xml(2, "!!backdrop", "rId10", 0, 0, W, H).replace('prst="ellipse"', 'prst="rect"'),
              shade_xml(3, float(s["shade"]))]
    r_box = R_FAN_COLLAPSED if state == "closed" else R_FAN_OUT
    for i in range(n):
        a1 = 180.0 - (i + 1) * step
        rot = -turn + (-60 if state == "closed" else 0)       # PowerPoint rot is clockwise
        hi = focus == i
        shapes.append(sector_xml(10 + i, f"!!sector{i + 1}", r_box, a1, a1 + step, rot,
                                 s["accent_hex"] if hi else "FFFFFF",
                                 0.0 if state == "closed" else (0.5 if hi else float(s["sector_alpha"])),
                                 0.0 if state == "closed" else (0.9 if hi else 0.55)))
    spin = float(s["spin_deg"])
    if state == "closed":
        r_out_rot, r_in_rot = -spin, spin
    else:
        r_out_rot, r_in_rot = (-turn * 0.5, turn * 0.5)
    shapes.append(pic_xml(4, "!!ring_outer", "rId11", CX - R_OUT2, CY - R_OUT2, 2 * R_OUT2, 2 * R_OUT2, r_out_rot, True))
    shapes.append(pic_xml(5, "!!ring_inner", "rId12", CX - R_OUT1, CY - R_OUT1, 2 * R_OUT1, 2 * R_OUT1, r_in_rot, True))
    for i, sec in enumerate(s["sections"]):
        if state == "closed":
            x_c, y_c = CX, H + ITEM_H          # waiting below the hub, off-slide
        else:
            a = math.radians(180.0 - (i + 0.5) * step + turn)
            x_c, y_c = CX + R_ITEM * math.cos(a), CY - R_ITEM * math.sin(a)
            if y_c > H - ITEM_H * 0.25:        # turned below the horizon: tuck it away under the hub
                x_c, y_c = CX + (R_ITEM * 0.6) * math.cos(a), H + ITEM_H
        shapes.append(item_xml(20 + i, i, sec, x_c, y_c, s, focus == i))
    shapes.append(hub_xml(6, s))
    morph = state != "closed"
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
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{transition_xml(s, morph)}
</p:sld>"""


# ---------------------------------------------------------------- config

def normalize_config(config, base_dir="."):
    s = dict(DEFAULTS)
    s.update({k: v for k, v in config.items() if v is not None})
    s["hub_title"] = str(s.get("hub_title") or "").strip()
    if not s["hub_title"]:
        raise SystemExit("hub_title is required")
    s["hub_subtitle"] = str(s.get("hub_subtitle") or "")
    secs = s.get("sections") or DEMO_SECTIONS
    if not isinstance(secs, list) or not 3 <= len(secs) <= 6:
        raise SystemExit("sections: need 3-6 sections")
    out = []
    for i, sec in enumerate(secs, start=1):
        if isinstance(sec, str):
            sec = {"title": sec}
        if not isinstance(sec, dict) or not str(sec.get("title") or "").strip():
            raise SystemExit(f"section {i}: title is required")
        out.append({"title": str(sec["title"]).strip(), "desc": str(sec.get("desc") or "").strip()})
    s["sections"] = out
    for key, lo, hi in (("shade", 0.0, 0.9), ("sector_alpha", 0.0, 0.8), ("spin_deg", 0, 360), ("morph_sec", 0.3, 5.0)):
        if not lo <= float(s[key]) <= hi:
            raise SystemExit(f"{key} must be {lo}..{hi}")
    if s["auto_advance_sec"] is not None and not 0.5 <= float(s["auto_advance_sec"]) <= 60:
        raise SystemExit("auto_advance_sec must be 0.5..60 (or null)")
    for k in ("accent_hex", "text_hex", "desc_hex"):
        s[k] = str(s[k]).lstrip("#").upper()
    p = s.get("image_path")
    if p:
        p = os.path.expanduser(str(p))
        p = p if os.path.isabs(p) else os.path.join(base_dir, p)
        if not os.path.exists(p):
            raise SystemExit(f"image not found: {p}")
    s["image_path"] = p or None
    return s


# ---------------------------------------------------------------- package

def build_pptx(s, output_path):
    with tempfile.TemporaryDirectory() as tmp:
        src = s["image_path"]
        if src is None:
            src = os.path.join(tmp, "demo.jpg")
            demo_backdrop(src)
        back = cover_crop(src, (1920, 1080))
        bpath = os.path.join(tmp, "backdrop.jpg")
        back.save(bpath, "JPEG", quality=88)
        ring_out, ring_in = os.path.join(tmp, "ring_outer.png"), os.path.join(tmp, "ring_inner.png")
        ring_png(back, ring_out, R_IN2, R_OUT2, 1.18)
        ring_png(back, ring_in, R_IN1, R_OUT1, 1.32)
        states = ["closed", "open"] + (list(range(len(s["sections"]))) if s["focus_slides"] else [])
        slides = [slide_xml(s, st) for st in states]
        write_package(output_path, slides, [("backdrop.jpg", bpath), ("ring_outer.png", ring_out),
                                            ("ring_inner.png", ring_in)])
    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, {len(slides)} slides, "
          f"{len(s['sections'])} sections)")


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
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="RotatingWheelTOC">
  <a:themeElements>
    <a:clrScheme name="RotatingWheelTOC">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="FACC15"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2>
      <a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="3B82F6"/></a:accent4>
      <a:accent5><a:srgbClr val="EF4444"/></a:accent5><a:accent6><a:srgbClr val="6B7280"/></a:accent6>
      <a:hlink><a:srgbClr val="FACC15"/></a:hlink><a:folHlink><a:srgbClr val="F59E0B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="RotatingWheelTOC">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="RotatingWheelTOC">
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
    ap = argparse.ArgumentParser(description="Generate a rotating wheel table-of-contents deck (Morph).")
    ap.add_argument("--config", help="JSON config (optional; built-in demo when omitted).")
    ap.add_argument("--output", default="Rotating_Wheel_TOC.pptx", help="Output .pptx path.")
    args = ap.parse_args()
    config, base_dir = {}, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
