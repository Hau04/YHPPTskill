#!/usr/bin/env python3
"""Generate a "glass slide" colour-reveal PowerPoint deck (native Morph, no add-ins).

Each scene is 2 slides:
  slide A - the photo in blurred black & white behind cinema bars; the glass lens and text wait off-canvas.
  slide B - Morph (平滑): a slanted parallelogram "glass lens" filled with the sharp colour photo glides
            in over the subject while the title, subtitle pill, body and tags slide in from the side.

The lens is a picture object (cropped to a parallelogram) whose crop is computed from its position, so it
shows exactly the colour area of the photo under it. Morph animates picture crops, so the colour photo stays
still while the window slides over it.

Usage:
  python generate_glass_slide_pptx.py --output Glass_Slide_Reveal.pptx            # built-in demo
  python generate_glass_slide_pptx.py --config glass_config.json --output out.pptx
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
PX_W, PX_H = 1920, 1080

SCENE_DEFAULTS = {
    "title": "Golden Fields",
    "subtitle": "Where the harvest meets the hills",
    "body": "Late light rolls across the terraces and turns every stalk to gold. "
            "One slow glide of glass brings the colour back to the place that matters.",
    "tags": ["Presenter: Your Name", "2026.12"],
    "image_path": None,
    "accent_hex": "FACC15",       # title, subtitle pill, tag outlines
    "text_hex": "F3F4F6",         # body text
    "pill_text_hex": "111827",    # text inside the subtitle pill
    "lens_center": 0.70,          # final lens centre, fraction of slide width (text goes on the other side)
    "lens_width": 0.34,           # lens width, fraction of slide width
    "slant": 0.18,                # parallelogram slant, 0 = rectangle
    "enter_from": "right",        # lens glides in from "right" or "left"
    "blur": 8,                    # backdrop blur radius (px at 1920 wide)
    "darken": 0.62,               # backdrop brightness (1 = unchanged)
    "letterbox": True,            # black cinema bars top and bottom
    "bar_height": 0.08,           # bar height, fraction of slide height
    "morph_sec": 1.6,             # Morph duration
}


# ---------------------------------------------------------------- images

def default_photo(path):
    """Original generated landscape: sunset sky, layered hills, golden field, small house (demo only)."""
    rng = np.random.default_rng(7)
    y = np.linspace(0, 1, PX_H)[:, None]
    x = np.linspace(0, 1, PX_W)[None, :]
    sky = (np.array([255, 196, 120]) * (1 - y[..., None]) + np.array([250, 230, 190]) * y[..., None])
    img = np.broadcast_to(sky, (PX_H, PX_W, 3)).copy()
    sun = np.exp(-(((x - 0.18) ** 2) * 4 + ((y - 0.22) ** 2) * 9) * 18)[..., None]
    img = img * (1 - sun) + np.array([255, 245, 220]) * sun
    xs = np.linspace(0, 1, PX_W)
    for k, (base, amp, col) in enumerate([(0.36, 0.05, (150, 120, 120)), (0.44, 0.06, (95, 105, 80)),
                                           (0.52, 0.05, (70, 95, 55))]):
        ridge = base + amp * np.sin(xs * (5 + k * 2) + k) + 0.02 * np.sin(xs * 23 + k * 3)
        mask = (y >= ridge[None, :])[..., None]
        img = np.where(mask, np.array(col, float), img)
    field_top = 0.60 + 0.03 * np.sin(xs * 4)
    field = (y >= field_top[None, :])
    stripes = 0.5 + 0.5 * np.sin((y * 120 + x * 8) * np.pi)
    gold = np.stack([215 + 35 * stripes, 165 + 40 * stripes, 40 + 30 * stripes], -1)
    img = np.where(field[..., None], gold, img)
    # small white house with dark roof on the right third
    hx0, hx1, hy0, hy1 = int(PX_W * 0.70), int(PX_W * 0.80), int(PX_H * 0.50), int(PX_H * 0.62)
    img[hy0:hy1, hx0:hx1] = (236, 232, 222)
    for r in range(int(PX_H * 0.06)):
        a, b = hx0 - 20 + r, hx1 + 20 - r
        img[hy0 - r, max(a, 0):b] = (60, 55, 60)
    img += rng.normal(0, 3, img.shape)
    Image.fromarray(np.clip(img, 0, 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1.2)).save(path, quality=90)


def cover_16x9(src, dst):
    """Centre-crop any photo to 16:9 and resize to 1920x1080."""
    im = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
    w, h = im.size
    if w / h > 16 / 9:
        nw = int(h * 16 / 9)
        im = im.crop(((w - nw) // 2, 0, (w - nw) // 2 + nw, h))
    else:
        nh = int(w * 9 / 16)
        im = im.crop((0, (h - nh) // 2, w, (h - nh) // 2 + nh))
    im.resize((PX_W, PX_H), Image.LANCZOS).save(dst, "JPEG", quality=90)


def make_backdrop(colour_path, dst, blur, darken):
    im = Image.open(colour_path).convert("L")
    if blur > 0:
        im = im.filter(ImageFilter.GaussianBlur(blur))
    im = im.point(lambda v: int(v * darken))
    im.convert("RGB").save(dst, "JPEG", quality=88)



# ---------------------------------------------------------------- geometry

def lens_box(s):
    bar = int(H * s["bar_height"]) if s["letterbox"] else 0
    lw = int(W * s["lens_width"])
    x_final = int(W * s["lens_center"] - lw / 2)
    x_start = W + 250000 if s["enter_from"] == "right" else -lw - 250000
    return bar, lw, x_final, x_start



def text_column(s):
    bar, lw, xf, _ = lens_box(s)
    if s["lens_center"] >= 0.5:
        x = 750000
        width = xf - x - 450000
    else:
        x = xf + lw + 450000
        width = W - 750000 - x
    return x, max(min(width, 6000000), 2400000), s["lens_center"] >= 0.5


def units(text):
    return max((sum(1.0 if ord(c) > 0x2E80 else (0.3 if c == " " else 0.56) for c in line)
                for line in str(text).split("\n")), default=0)


def fit_font(text, width_emu, max_sz, min_sz=2400):
    fit = int(width_emu / 12700 / max(units(text), 1) * 100 * 0.95)
    return max(min_sz, min(max_sz, fit // 100 * 100))


# ---------------------------------------------------------------- shapes

def pic_xml(sid, name, rid, x, y, cx, cy):
    return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>"""


def rect_xml(sid, name, x, y, cx, cy, fill_hex):
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>
      </p:sp>"""


def lens_xml(sid, rid, x, y, cx, cy, slant, pad):
    """Picture of the padded colour photo, cropped to exactly the slide area it covers, shaped as a parallelogram."""
    total = W + 2 * pad
    l = (x + pad) / total * 100000
    r = (W + pad - x - cx) / total * 100000
    t = y / H * 100000
    b = (H - y - cy) / H * 100000
    return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{sid}" name="!!glass_lens"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="{rid}"/>
          <a:srcRect l="{int(round(l))}" t="{int(round(t))}" r="{int(round(r))}" b="{int(round(b))}"/>
          <a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm>
          <a:prstGeom prst="parallelogram"><a:avLst><a:gd name="adj" fmla="val {int(slant * 100000)}"/></a:avLst></a:prstGeom>
          <a:ln w="15875"><a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="55000"/></a:srgbClr></a:solidFill></a:ln>
          <a:effectLst><a:outerShdw blurRad="190500" dist="63500" dir="2700000" algn="ctr" rotWithShape="0">
            <a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst>
        </p:spPr>
      </p:pic>"""


def make_padded_lens(colour_path, dst, pad_px):
    """Colour photo with black padding left and right, so the lens crop never leaves the picture."""
    im = Image.open(colour_path).convert("RGB")
    out = Image.new("RGB", (PX_W + 2 * pad_px, PX_H), (0, 0, 0))
    out.paste(im, (pad_px, 0))
    out.save(dst, "JPEG", quality=92)


def pad_emu(lw):
    pad_px = int(np.ceil((lw + 400000) / W * PX_W))
    return pad_px, pad_px * W / PX_W


def text_xml(sid, name, x, y, cx, cy, text, sz, color, bold=0, fill_hex=None, line_hex=None,
             corner=0, anchor="t", align="l", line_pct=100, spc=0, ins=(0, 0), one_line=False):
    geom = (f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {corner}"/></a:avLst></a:prstGeom>'
            if corner else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>')
    fill = f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>' if fill_hex else "<a:noFill/>"
    ln = (f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{line_hex}"/></a:solidFill></a:ln>'
          if line_hex else "<a:ln><a:noFill/></a:ln>")
    paras = []
    for line in str(text).split("\n"):
        paras.append(f"""<a:p><a:pPr algn="{align}"><a:lnSpc><a:spcPct val="{line_pct * 1000}"/></a:lnSpc></a:pPr>
            <a:r><a:rPr lang="zh-CN" sz="{sz}" b="{bold}" spc="{spc}" dirty="0"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>
              <a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>{escape(line)}</a:t></a:r></a:p>""")
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm>{geom}{fill}{ln}</p:spPr>
        <p:txBody><a:bodyPr wrap="{'none' if one_line else 'square'}" lIns="{ins[0]}" tIns="{ins[1]}" rIns="{ins[0]}" bIns="{ins[1]}" anchor="{anchor}">{'<a:noAutofit/>' if one_line else '<a:normAutofit/>'}</a:bodyPr><a:lstStyle/>
          {''.join(paras)}</p:txBody>
      </p:sp>"""


def morph_transition(sec):
    return f"""
  <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
      <p:transition xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="slow" p14:dur="{int(sec * 1000)}"><p159:morph option="byObject"/></p:transition>
    </mc:Choice>
    <mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>
  </mc:AlternateContent>"""


FADE = '\n  <p:transition spd="slow"><p:fade/></p:transition>'


def scene_shapes(s, revealed):
    bar, lw, xf, xs = lens_box(s)
    _, pad = pad_emu(lw)
    tx, tw, text_left = text_column(s)
    acc = s["accent_hex"]
    shapes = [pic_xml(2, "!!backdrop", "rId2", 0, 0, W, H)]
    if bar:
        shapes += [rect_xml(3, "!!bar_top", 0, 0, W, bar, "000000"),
                   rect_xml(4, "!!bar_bottom", 0, H - bar, W, bar, "000000")]
    shapes.append(lens_xml(5, "rId3", xf if revealed else xs, bar, lw, H - 2 * bar, s["slant"], pad))

    # text: final positions, then pushed off-canvas (staggered) on the "before" slide
    away = -(tx + tw + 300000) if text_left else (W - tx + 300000)

    def pos(x, k):
        return x if revealed else x + away * k

    title_sz = fit_font(s["title"], tw, 6000)
    title_h = int(title_sz / 100 * 12700 * 1.45)
    y = int(H * 0.22)
    shapes.append(text_xml(6, "!!title", pos(tx, 1.0), y, tw, title_h, s["title"], title_sz, acc, bold=1, anchor="b"))
    y += title_h + 180000
    if s["subtitle"]:
        sub_sz = 1600
        sw = int(units(s["subtitle"]) * sub_sz / 100 * 12700 * 1.12) + 2 * 180000
        shapes.append(text_xml(7, "!!subtitle", pos(tx, 1.12), y, sw, 470000, s["subtitle"], sub_sz, s["pill_text_hex"],
                               bold=1, fill_hex=acc, corner=12000, anchor="ctr", align="ctr", ins=(180000, 30000), one_line=True))
        y += 470000 + 260000
    if s["body"]:
        shapes.append(text_xml(8, "!!body", pos(tx, 1.26), y, tw, 1500000, s["body"], 1400, s["text_hex"], line_pct=150))
    tag_x, tag_y = tx, H - (int(H * s["bar_height"]) if s["letterbox"] else 0) - 820000
    for k, tag in enumerate(s["tags"][:3]):
        tsz = 1100
        twd = int(units(tag) * tsz / 100 * 12700 * 1.25) + 2 * 170000
        shapes.append(text_xml(9 + k, f"!!tag{k + 1}", pos(tag_x, 1.4 + 0.1 * k), tag_y, twd, 360000, tag, tsz, acc,
                               bold=1, line_hex=acc, corner=50000, anchor="ctr", align="ctr", ins=(170000, 20000), one_line=True))
        tag_x += twd + 160000
    return shapes


def slide_xml(shapes, transition=""):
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
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{transition}
</p:sld>"""


# ---------------------------------------------------------------- config

def normalize_config(config, base_dir="."):
    """One scene (flat keys) or {"scenes": [...]} with shared keys at the top level."""
    shared = {k: v for k, v in config.items() if k != "scenes" and v is not None}
    raw = config.get("scenes") or [{}]
    if not isinstance(raw, list) or not 1 <= len(raw) <= 6:
        raise SystemExit("scenes: must be a list of 1-6 scenes")
    scenes = []
    for i, item in enumerate(raw, start=1):
        s = dict(SCENE_DEFAULTS)
        s.update(shared)
        s.update({k: v for k, v in item.items() if v is not None})
        if not str(s.get("title", "")).strip():
            raise SystemExit(f"scene {i}: title is required")
        s["subtitle"], s["body"] = str(s.get("subtitle") or ""), str(s.get("body") or "")
        tags = s.get("tags") or []
        if isinstance(tags, str):
            tags = [tags]
        if len(tags) > 3:
            raise SystemExit(f"scene {i}: at most 3 tags")
        s["tags"] = [str(t) for t in tags if str(t).strip()]
        checks = [("lens_center", 0.2, 0.8), ("lens_width", 0.15, 0.6), ("slant", 0.0, 0.5), ("blur", 0, 40),
                  ("darken", 0.2, 1.0), ("bar_height", 0.0, 0.2), ("morph_sec", 0.5, 5.0)]
        for key, lo, hi in checks:
            if not lo <= float(s[key]) <= hi:
                raise SystemExit(f"scene {i}: {key} must be {lo}..{hi}")
        if s["enter_from"] not in ("right", "left"):
            raise SystemExit(f"scene {i}: enter_from must be 'right' or 'left'")
        for k in ("accent_hex", "text_hex", "pill_text_hex"):
            s[k] = str(s[k]).lstrip("#").upper()
        p = s.get("image_path")
        if p:
            p = os.path.expanduser(p)
            p = p if os.path.isabs(p) else os.path.join(base_dir, p)
            if not os.path.exists(p):
                raise SystemExit(f"scene {i}: image not found: {p}")
        s["image_path"] = p or None
        scenes.append(s)
    return scenes


# ---------------------------------------------------------------- package

def build_pptx(scenes, output_path):
    with tempfile.TemporaryDirectory() as tmp:
        slides, media = [], []
        for i, s in enumerate(scenes, start=1):
            colour = os.path.join(tmp, f"colour{i}.jpg")
            if s["image_path"]:
                cover_16x9(s["image_path"], colour)
            else:
                default_photo(colour)
            back, lens = os.path.join(tmp, f"backdrop{i}.jpg"), os.path.join(tmp, f"lens{i}.jpg")
            make_backdrop(colour, back, float(s["blur"]), float(s["darken"]))
            make_padded_lens(colour, lens, pad_emu(lens_box(s)[1])[0])
            trans = morph_transition(float(s["morph_sec"]))
            # next scene starts with a fade (a Morph here would drag the old text across the new photo)
            slides.append((slide_xml(scene_shapes(s, False), FADE if i > 1 else ""), back, lens))
            slides.append((slide_xml(scene_shapes(s, True), trans), back, lens))
        write_package(output_path, slides)
    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, {len(slides)} slides, {len(scenes)} scene(s))")


def write_package(output_path, slides):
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
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="GlassSlide">
  <a:themeElements>
    <a:clrScheme name="GlassSlide">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="FACC15"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2>
      <a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="3B82F6"/></a:accent4>
      <a:accent5><a:srgbClr val="EF4444"/></a:accent5><a:accent6><a:srgbClr val="6B7280"/></a:accent6>
      <a:hlink><a:srgbClr val="FACC15"/></a:hlink><a:folHlink><a:srgbClr val="F59E0B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="GlassSlide">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="GlassSlide">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>""",
    }
    for i, (sxml, back, lens) in enumerate(slides, start=1):
        scene = (i + 1) // 2
        parts[f"ppt/slides/slide{i}.xml"] = sxml
        parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/backdrop{scene}.jpg"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/lens{scene}.jpg"/>
</Relationships>"""

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in parts.items():
            ET.fromstring(content.encode("utf-8"))  # fail fast on invalid XML
            zf.writestr(name, content.encode("utf-8"))
        for i in range(0, n, 2):
            scene = i // 2 + 1
            zf.write(slides[i][1], f"ppt/media/backdrop{scene}.jpg")
            zf.write(slides[i][2], f"ppt/media/lens{scene}.jpg")


def main():
    ap = argparse.ArgumentParser(description="Generate a glass-slide colour reveal deck (Morph).")
    ap.add_argument("--config", help="JSON config (optional; built-in demo scene when omitted).")
    ap.add_argument("--output", default="Glass_Slide_Reveal.pptx", help="Output .pptx path.")
    args = ap.parse_args()
    config, base_dir = {}, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
