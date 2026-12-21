#!/usr/bin/env python3
"""Generate an accordion card showcase PowerPoint deck (native Morph, no add-ins).

A row of 3-6 tall rounded cards. Slide 1 shows them side by side at equal width (number, title running down the
card, small rotated subtitle). On each click (Morph 平滑) the next card widens into a detail panel - its title
turns horizontal and its bullet points fade in - while all other cards shrink to slim strips. Cards are
colour steps of one base colour (monochrome) or photos that are revealed as the card opens. Optionally the
deck ends on the overview again. Every part stays an editable PowerPoint shape.

Usage:
  python generate_accordion_pptx.py --output Accordion_Cards.pptx               # built-in demo (5 cards)
  python generate_accordion_pptx.py --config accordion_config.json --output out.pptx
"""

import argparse
import json
import os
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape

from PIL import Image, ImageOps

W = 12192000  # 13.333 in (16:9)
H = 6858000   # 7.5 in

DEFAULTS = {
    "header": "",                 # small spaced line at the top left ("" = none)
    "title": "",                  # larger heading next to it ("" = none)
    "cards": [],                  # 3-6: {"title", "subtitle", "bullets": [..], "image_path"}; [] = demo
    "bg_hex": "DDE3E0",           # slide background
    "base_hex": "3F5B52",         # darkest card colour; lighter steps are mixed towards white
    "card_hexes": None,           # optional explicit colour per card (overrides base_hex)
    "header_hex": None,           # header / title colour (auto from bg when null)
    "accent_hex": None,           # thin line under the expanded title (auto when null)
    "strip_width": 0.075,         # width of a collapsed card, fraction of slide width
    "corner": 0.16,               # corner radius in inches
    "end_with_overview": False,   # add a last slide that folds back to the overview
    "title_motion": "fade",       # fade: strip title cross-fades into the panel title (clean, any language)
                                  # rotate: Latin titles turn from vertical to horizontal (CJK always fades)
    "morph_sec": 1.0,
    "auto_advance_sec": None,
}

DEMO_CARDS = [
    {"title": "Listen", "subtitle": "UNDERSTAND THE NEED",
     "bullets": ["Talk to real users before writing a single line.",
                 "Write the problem down in one sentence everyone agrees on."]},
    {"title": "Sketch", "subtitle": "MANY IDEAS, FAST",
     "bullets": ["Ten rough options beat one polished guess.",
                 "Keep sketches cheap so nobody is afraid to throw them away."]},
    {"title": "Build", "subtitle": "THE SMALLEST USEFUL THING",
     "bullets": ["Ship a first version in days, not months.",
                 "Cut every feature that does not test the main idea."]},
    {"title": "Test", "subtitle": "LEARN FROM REAL USE",
     "bullets": ["Watch people use it without helping them.",
                 "Measure one number that tells you if it works."]},
    {"title": "Grow", "subtitle": "REPEAT WHAT WORKS",
     "bullets": ["Double down on what users love, drop the rest.",
                 "Share the lessons so the next project starts faster."]},
]

MARGIN_X = 600000
GAP = 170000
CARD_Y = 1250000
CARD_H = H - CARD_Y - 520000
PAD = 380000


# ---------------------------------------------------------------- colour + text helpers

def hex_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def rgb_hex(c):
    return "".join(f"{max(0, min(255, int(round(v)))):02X}" for v in c)


def mix(a, b, t):
    return tuple(x + (y - x) * t for x, y in zip(a, b))


def luminance(h):
    r, g, b = (v / 255 for v in hex_rgb(h))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def has_cjk(text):
    return any(ord(c) > 0x2E80 for c in str(text))


def units(text):
    return sum(1.0 if ord(c) > 0x2E80 else (0.3 if c == " " else 0.58) for c in str(text))


def fit_size(text, width_emu, max_sz, min_sz=1000):
    fit = int(width_emu / 12700 / max(units(text), 1) * 100 * 0.94)
    return max(min_sz, min(max_sz, fit // 100 * 100))


def run(text, sz, color, bold=0, spc=0, a=None):
    lang = "zh-CN" if has_cjk(text) else "en-US"
    al = f'<a:alpha val="{int(a * 100000)}"/>' if a is not None else ""
    return (f'<a:r><a:rPr lang="{lang}" sz="{sz}" b="{bold}" spc="{spc}" dirty="0"><a:solidFill><a:srgbClr val="{color}">{al}</a:srgbClr></a:solidFill>'
            f'<a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>{escape(text)}</a:t></a:r>')


def textbox(sid, name, x, y, cx, cy, paras, algn="l", anchor="t", rot=0, vert="horz", wrap="none", line_pct=100):
    rot_attr = f' rot="{int(rot * 60000) % 21600000}"' if rot else ""
    body = "".join(f'<a:p><a:pPr algn="{algn}"><a:lnSpc><a:spcPct val="{line_pct * 1000}"/></a:lnSpc>'
                   f'<a:spcBef><a:spcPts val="{0 if i == 0 else 900}"/></a:spcBef></a:pPr>{p}</a:p>'
                   for i, p in enumerate(paras))
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm{rot_attr}><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
        <p:txBody><a:bodyPr vert="{vert}" wrap="{wrap}" lIns="0" tIns="0" rIns="0" bIns="0" anchor="{anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>{body}</p:txBody>
      </p:sp>"""


def rotated_box(cx_c, cy_c, vis_w, vis_h):
    """off/ext for a box rotated 270 degrees whose visible footprint is vis_w x vis_h centred at (cx_c, cy_c)."""
    return cx_c - vis_h / 2, cy_c - vis_w / 2, vis_h, vis_w


# ---------------------------------------------------------------- shapes

def round_adj(cx, cy, s):
    r = float(s["corner"]) * 914400
    return int(min(50000, r / max(1, min(cx, cy)) * 100000))


def card_shape(sid, k, x, cw, s):
    adj = round_adj(cw, CARD_H, s)
    geom = f'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val {adj}"/></a:avLst></a:prstGeom>'
    shadow = ('<a:effectLst><a:outerShdw blurRad="228600" dist="76200" dir="5400000" algn="ctr" rotWithShape="0">'
              '<a:srgbClr val="000000"><a:alpha val="22000"/></a:srgbClr></a:outerShdw></a:effectLst>')
    card = s["cards"][k]
    if card["image"] is not None:
        # photo prepared at the expanded size: crop the middle so the picture never stretches or slides
        cut = max(0.0, (1 - cw / s["max_w"]) / 2 * 100000)
        return f"""
      <p:pic>
        <p:nvPicPr><p:cNvPr id="{sid}" name="!!card{k + 1}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId{10 + card['image']}"/><a:srcRect l="{int(cut)}" r="{int(cut)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{CARD_Y}"/><a:ext cx="{int(cw)}" cy="{CARD_H}"/></a:xfrm>{geom}{shadow}</p:spPr>
      </p:pic>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid + 50}" name="!!veil{k + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{CARD_Y}"/><a:ext cx="{int(cw)}" cy="{CARD_H}"/></a:xfrm>{geom}
          <a:gradFill rotWithShape="1"><a:gsLst>
            <a:gs pos="0"><a:srgbClr val="000000"><a:alpha val="62000"/></a:srgbClr></a:gs>
            <a:gs pos="55000"><a:srgbClr val="000000"><a:alpha val="30000"/></a:srgbClr></a:gs>
            <a:gs pos="100000"><a:srgbClr val="000000"><a:alpha val="55000"/></a:srgbClr></a:gs></a:gsLst>
            <a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln><a:noFill/></a:ln></p:spPr>
      </p:sp>"""
    return f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid}" name="!!card{k + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x)}" y="{CARD_Y}"/><a:ext cx="{int(cw)}" cy="{CARD_H}"/></a:xfrm>{geom}
          <a:solidFill><a:srgbClr val="{card['fill']}"/></a:solidFill><a:ln><a:noFill/></a:ln>{shadow}</p:spPr>
      </p:sp>"""


def card_texts(k, x, cw, mode, s):
    """mode: "overview" (equal width), "strip" (collapsed) or "open" (expanded panel)."""
    card, sid = s["cards"][k], 100 + k * 10
    fg, sub = card["fg"], card["sub"]
    num = f"{k + 1:02d}"
    out = []
    if mode == "open":
        inner = cw - 2 * PAD
        out.append(textbox(sid, f"!!num{k + 1}", x + PAD, CARD_Y + PAD, inner, 1000000,
                           [run(num, 6000, fg, bold=1, a=0.9)]))
        tsz = fit_size(card["title"], inner, 3600, 1800)
        th = int(tsz / 100 * 12700 * 1.3)
        n_b = len(card["bullets"])
        bsz = 1700 if n_b <= 3 else 1400
        b_lines = sum(max(1, -(-int(units(b) * bsz / 100 * 12700) // int(inner * 0.92))) for b in card["bullets"])
        b_h = int(b_lines * bsz / 100 * 12700 * 1.45 + max(0, n_b - 1) * 114300)
        block = th + 60000 + (300000 if card["subtitle"] else 0) + 220000 + 330000 + b_h
        # title block sits low in the panel (under the big number), bottom-weighted like a poster
        y = max(CARD_Y + PAD + 1100000, CARD_Y + CARD_H - PAD - block - int(CARD_H * 0.08))
        out.append(textbox(sid + 1, f"!!title{k + 1}", x + PAD, y, inner, th, [run(card["title"], tsz, fg, bold=1)]))
        y += th + 60000
        if card["subtitle"]:
            out.append(textbox(sid + 2, f"!!sub{k + 1}", x + PAD, y, inner, 300000,
                               [run(card["subtitle"], fit_size(card["subtitle"], inner, 1300, 900), sub, spc=150)]))
            y += 300000
        y += 220000
        out.append(f"""
      <p:sp>
        <p:nvSpPr><p:cNvPr id="{sid + 3}" name="line{k + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="{int(x + PAD)}" y="{int(y)}"/><a:ext cx="700000" cy="38100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:solidFill><a:srgbClr val="{card['accent']}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>
      </p:sp>""")
        y += 330000
        if card["bullets"]:
            paras = [run("●  ", bsz - 600, card["accent"]) + run(b, bsz, fg) for b in card["bullets"]]
            out.append(textbox(sid + 4, f"bullets{k + 1}", x + PAD, y, inner, max(b_h, CARD_Y + CARD_H - PAD - y), paras,
                               wrap="square", line_pct=135))
        return out
    big = mode == "overview"
    out.append(textbox(sid, f"!!num{k + 1}", x, CARD_Y + 300000, cw, 600000,
                       [run(num, 3000 if big else 2000, fg, bold=1, a=0.9)], algn="ctr"))
    cx_c = x + cw / 2
    top, bottom = CARD_Y + 1050000, CARD_Y + CARD_H - 300000
    sub_len = 0
    if card["subtitle"]:
        ssz = 1100 if big else 1000
        sub_len = int(units(card["subtitle"]) * ssz / 100 * 12700 * 1.1) + 100000
    title_room = bottom - top - (sub_len + 250000 if sub_len else 0)
    tsz = 2400 if big else 2000
    rotate = s["title_motion"] == "rotate" and not has_cjk(card["title"])
    tname = f"!!title{k + 1}" if rotate else f"!!vtitle{k + 1}"   # different name = Morph cross-fades
    if has_cjk(card["title"]):   # CJK: characters stacked top to bottom
        tsz = min(tsz, max(1200, int(title_room / 12700 / max(len(card["title"]), 1) * 100 * 0.85) // 100 * 100))
        w = int(tsz / 100 * 12700 * 1.5)
        out.append(textbox(sid + 1, tname, cx_c - w / 2, top, w, title_room, [run(card["title"], tsz, fg, bold=1)],
                           algn="l", vert="eaVert", anchor="ctr"))
    else:                        # Latin: rotated to read bottom to top
        tsz = fit_size(card["title"], title_room, tsz, 1100)
        vis_w = int(tsz / 100 * 12700 * 1.4)
        bx, by, bw, bh = rotated_box(cx_c, top + title_room / 2, vis_w, title_room)
        out.append(textbox(sid + 1, tname, bx, by, bw, bh, [run(card["title"], tsz, fg, bold=1)],
                           algn="ctr", anchor="ctr", rot=270))
    if card["subtitle"]:
        bx, by, bw, bh = rotated_box(cx_c, bottom - sub_len / 2, 260000, sub_len)
        out.append(textbox(sid + 2, f"!!sub{k + 1}", bx, by, bw, bh, [run(card["subtitle"], ssz, sub, spc=150)],
                           algn="ctr", anchor="ctr", rot=270))
    return out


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


def widths(s, active):
    n = len(s["cards"])
    total = W - 2 * MARGIN_X - (n - 1) * GAP
    if active is None:
        return [total / n] * n
    strip = W * float(s["strip_width"])
    return [total - strip * (n - 1) if i == active else strip for i in range(n)]


def slide_xml(s, active, index):
    shapes = []
    if s["header"] or s["title"]:
        paras = []
        if s["header"]:
            paras.append(run(s["header"], 1100, s["header_hex"], bold=1, spc=400, a=0.75))
        if s["title"]:
            paras.append(run(s["title"], 2400, s["header_hex"], bold=1))
        shapes.append(textbox(2, "!!heading", MARGIN_X, 330000, W - 2 * MARGIN_X, CARD_Y - 450000,
                              paras, anchor="b"))
    x = MARGIN_X
    for k, cw in enumerate(widths(s, active)):
        mode = "overview" if active is None else ("open" if k == active else "strip")
        shapes.append(card_shape(10 + k, k, x, cw, s))
        shapes += card_texts(k, x, cw, mode, s)
        x += cw + GAP
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="{s['bg_hex']}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>{''.join(shapes)}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{transition_xml(s, index > 0)}
</p:sld>"""


# ---------------------------------------------------------------- config

def normalize_config(config, base_dir="."):
    s = dict(DEFAULTS)
    s.update({k: v for k, v in config.items() if v is not None})
    raw = s.get("cards") or DEMO_CARDS
    if not isinstance(raw, list) or not 3 <= len(raw) <= 6:
        raise SystemExit("cards: need 3-6 cards")
    for key, lo, hi in (("strip_width", 0.04, 0.12), ("corner", 0.0, 0.5), ("morph_sec", 0.3, 5.0)):
        if not lo <= float(s[key]) <= hi:
            raise SystemExit(f"{key} must be {lo}..{hi}")
    if s["auto_advance_sec"] is not None and not 0.5 <= float(s["auto_advance_sec"]) <= 60:
        raise SystemExit("auto_advance_sec must be 0.5..60 (or null)")
    if s["title_motion"] not in ("fade", "rotate"):
        raise SystemExit("title_motion must be fade or rotate")
    s["bg_hex"] = s["bg_hex"].lstrip("#").upper()
    n = len(raw)
    if s["card_hexes"]:
        if len(s["card_hexes"]) != n:
            raise SystemExit("card_hexes: need one colour per card")
        fills = [c.lstrip("#").upper() for c in s["card_hexes"]]
    else:
        base = hex_rgb(s["base_hex"])
        fills = [rgb_hex(mix(base, (255, 255, 255), 0.78 * (1 - i / (n - 1)))) for i in range(n)]
    s["header_hex"] = (s["header_hex"] or ("1F2937" if luminance(s["bg_hex"]) > 0.5 else "FFFFFF")).lstrip("#").upper()
    cards = []
    for i, c in enumerate(raw, start=1):
        if isinstance(c, str):
            c = {"title": c}
        if not isinstance(c, dict) or not str(c.get("title") or "").strip():
            raise SystemExit(f"card {i}: title is required")
        bullets = c.get("bullets") or []
        if isinstance(bullets, str):
            bullets = [bullets]
        if len(bullets) > 5:
            raise SystemExit(f"card {i}: at most 5 bullets")
        p = c.get("image_path")
        if p:
            p = os.path.expanduser(str(p))
            p = p if os.path.isabs(p) else os.path.join(base_dir, p)
            if not os.path.exists(p):
                raise SystemExit(f"card {i}: image not found: {p}")
        fill = fills[i - 1]
        dark = bool(p) or luminance(fill) < 0.55
        fg = "FFFFFF" if dark else "1F2937"
        cards.append({"title": str(c["title"]).strip(), "subtitle": str(c.get("subtitle") or "").strip(),
                      "bullets": [str(b) for b in bullets if str(b).strip()], "path": p or None,
                      "image": None, "fill": fill, "fg": fg,
                      "sub": "E5E7EB" if dark else "4B5563",
                      "accent": (s["accent_hex"] or ("FACC15" if dark else rgb_hex(hex_rgb(s["base_hex"])))).lstrip("#").upper()})
    k = 0  # photo cards use rId10 + their index in the media list
    for c in cards:
        if c["path"]:
            c["image"] = k
            k += 1
        else:
            c["image"] = None
    s["cards"] = cards
    s["max_w"] = widths(s, 0)[0]
    return s


# ---------------------------------------------------------------- package

def build_pptx(s, output_path):
    n = len(s["cards"])
    with tempfile.TemporaryDirectory() as tmp:
        media = []
        target = (int(1600 * s["max_w"] / CARD_H), 1600)
        for c in s["cards"]:
            if c["path"]:
                dst = os.path.join(tmp, f"card{len(media) + 1}.jpg")
                im = ImageOps.exif_transpose(Image.open(c["path"])).convert("RGB")
                ImageOps.fit(im, target, Image.LANCZOS).save(dst, "JPEG", quality=86)
                media.append((f"card{len(media) + 1}.jpg", dst))
        states = [None] + list(range(n)) + ([None] if s["end_with_overview"] else [])
        slides = [slide_xml(s, st, i) for i, st in enumerate(states)]
        write_package(output_path, slides, media)
    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, {len(slides)} slides, {n} cards)")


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
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AccordionCards">
  <a:themeElements>
    <a:clrScheme name="AccordionCards">
      <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="FACC15"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2>
      <a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="3B82F6"/></a:accent4>
      <a:accent5><a:srgbClr val="EF4444"/></a:accent5><a:accent6><a:srgbClr val="6B7280"/></a:accent6>
      <a:hlink><a:srgbClr val="FACC15"/></a:hlink><a:folHlink><a:srgbClr val="F59E0B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="AccordionCards">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="AccordionCards">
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
    ap = argparse.ArgumentParser(description="Generate an accordion card showcase deck (Morph).")
    ap.add_argument("--config", help="JSON config (optional; built-in 5-card demo when omitted).")
    ap.add_argument("--output", default="Accordion_Cards.pptx", help="Output .pptx path.")
    args = ap.parse_args()
    config, base_dir = {}, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
