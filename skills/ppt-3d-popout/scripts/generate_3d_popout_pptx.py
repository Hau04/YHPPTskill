#!/usr/bin/env python3
"""Generate a 3D Perspective Pop-Out PowerPoint (.pptx) with native Morph transitions."""

import argparse
import json
import os
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

import matplotlib

matplotlib.use("Agg")  # headless: works in CI, servers and agent sandboxes
import matplotlib.pyplot as plt
import numpy as np
from PIL import Image  # installed together with matplotlib
from matplotlib.patches import Circle, Ellipse, FancyBboxPatch, Polygon, Rectangle

# Font fallback so non-Latin names (e.g. Chinese) render on the generated character badges.
plt.rcParams["font.sans-serif"] = [
    "DejaVu Sans", "Microsoft YaHei", "SimHei", "PingFang SC", "Noto Sans CJK SC", "Arial Unicode MS",
]
plt.rcParams["axes.unicode_minus"] = False

MIN_CHARACTERS = 2
MAX_CHARACTERS = 4

W = 12192000  # 13.333 in (16:9)
H = 6858000   # 7.5 in

DEFAULT_CONFIG = {
    "deck_title": "NEXUS SQUAD",
    "finale_subtitle": "3D PERSPECTIVE MORPH SHOWCASE",
    "finale_note": "Right-click any character -> Change Picture to swap in your own transparent PNGs!",
    "background_path": None,
    "characters": [
        {
            "name": "NOVA",
            "role": "TECH LEAD",
            "tagline": "SYSTEM ARCHITECT & CORE ENGINEER",
            "bio": "Master of distributed systems and real-time 3D interfaces. Calm under pressure, Nova turns complex architecture into seamless experiences.",
            "primary_hex": "#2563EB",
            "accent_hex": "38BDF8",
            "image_path": None,
        },
        {
            "name": "KAI",
            "role": "STRATEGIST",
            "tagline": "TACTICAL PLANNING & ANALYTICS",
            "bio": "Always three steps ahead. Kai reads data patterns like an open book and orchestrates high-impact product launches with precision.",
            "primary_hex": "#7C3AED",
            "accent_hex": "E879F9",
            "image_path": None,
        },
        {
            "name": "ARIA",
            "role": "CREATIVE DIRECTOR",
            "tagline": "VISUAL DESIGN & MOTION CRAFT",
            "bio": "Blends bold typography, 3D depth, and fluid motion into unforgettable visual stories that captivate every audience.",
            "primary_hex": "#059669",
            "accent_hex": "34D399",
            "image_path": None,
        },
    ],
}

SCENE_3D_TILT = """
        <a:scene3d>
          <a:camera prst="perspectiveRelaxedModerately" fov="3600000">
            <a:rot lat="17400000" lon="0" rev="0"/>
          </a:camera>
          <a:lightRig rig="threePt" dir="t"/>
        </a:scene3d>"""

MORPH_TRANSITION = """
  <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">
      <p:transition spd="med">
        <p159:morph option="byObject"/>
      </p:transition>
    </mc:Choice>
    <mc:Fallback>
      <p:transition spd="med">
        <p:fade/>
      </p:transition>
    </mc:Fallback>
  </mc:AlternateContent>"""


def make_cityscape(path):
    fig, ax = plt.subplots(figsize=(16, 9), dpi=120)
    fig.subplots_adjust(0, 0, 1, 1)
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 9)
    ax.axis("off")

    sky = np.zeros((256, 256, 3))
    sky[:, :, 0] = np.linspace(0.08, 0.25, 256)[:, None]
    sky[:, :, 1] = np.linspace(0.14, 0.55, 256)[:, None]
    sky[:, :, 2] = np.linspace(0.32, 0.85, 256)[:, None]
    ax.imshow(sky, extent=[0, 16, 0, 9], aspect="auto", origin="upper")

    for r, a in [(2.4, 0.08), (1.7, 0.14), (1.1, 0.25), (0.65, 0.85)]:
        ax.add_patch(Circle((8.0, 5.2), r, color="#FFE8B6", alpha=a, zorder=1))

    ax.add_patch(
        Polygon(
            [(0, 2.2), (2.5, 4.3), (5.5, 2.8), (8.5, 4.6), (12.0, 3.0), (14.5, 4.2), (16, 2.6), (16, 0), (0, 0)],
            color="#263859",
            alpha=0.75,
            zorder=2,
        )
    )

    rng = np.random.default_rng(42)
    towers = [
        (1.2, 1.8, 0.55, 2.8, "#1B2A4A"), (1.85, 1.8, 0.7, 3.5, "#23395B"), (2.7, 1.8, 0.5, 2.4, "#1E3150"),
        (5.2, 1.8, 0.65, 3.8, "#1A2C4E"), (6.0, 1.8, 0.8, 4.9, "#243B61"), (6.95, 1.8, 0.9, 5.8, "#2C4975"),
        (8.0, 1.8, 0.75, 5.3, "#21375B"), (8.9, 1.8, 0.65, 4.2, "#1A2C4E"), (9.7, 1.8, 0.8, 3.4, "#23395B"),
        (12.2, 1.8, 0.6, 3.1, "#1B2A4A"), (13.0, 1.8, 0.75, 3.7, "#243B61"), (13.9, 1.8, 0.55, 2.5, "#1E3150"),
    ]
    for x, y, w, h, col in towers:
        ax.add_patch(Rectangle((x, y), w, h, color=col, zorder=3))
        ax.add_patch(Polygon([(x + w * 0.35, y + h), (x + w * 0.5, y + h + 0.6), (x + w * 0.65, y + h)], color=col, zorder=3))
        for wy in np.arange(y + 0.3, y + h - 0.2, 0.28):
            for wx in np.arange(x + 0.1, x + w - 0.1, 0.18):
                if rng.random() > 0.35:
                    ax.add_patch(Rectangle((wx, wy), 0.08, 0.12, color="#7CE8FF", alpha=rng.uniform(0.3, 0.9), zorder=4))

    ax.add_patch(Rectangle((0, 0), 16, 1.85, color="#14223D", zorder=5))
    for i in range(18):
        ry = 0.15 + i * 0.09
        ax.add_patch(Rectangle((5.0 + (i % 3) * 0.4, ry), 6.0 - (i % 4) * 0.6, 0.025, color="#7CE8FF", alpha=0.18, zorder=6))

    fig.savefig(path, dpi=120)
    plt.close(fig)


def make_ui_frame(bg_path, out_path, deck_title, total_slides):
    bg_img = plt.imread(bg_path)
    fig, ax = plt.subplots(figsize=(16, 9), dpi=120)
    fig.subplots_adjust(0, 0, 1, 1)
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 9)
    ax.axis("off")

    ax.add_patch(Rectangle((0, 0), 16, 9, color="#F3F4F6"))
    ax.add_patch(Rectangle((0, 8.45), 16, 0.55, color="#FFFFFF"))
    ax.add_patch(Rectangle((0, 8.43), 16, 0.02, color="#E5E7EB"))
    for idx, c in enumerate(["#FF5F56", "#FFBD2E", "#27C93F"]):
        ax.add_patch(Circle((0.45 + idx * 0.32, 8.72), 0.09, color=c))
    ax.text(1.6, 8.72, f"{deck_title}.pptx  -  PowerPoint", fontsize=11, color="#374151", va="center", fontweight="bold")

    ax.add_patch(Rectangle((0, 7.35), 16, 1.08, color="#FFFFFF"))
    ax.add_patch(Rectangle((0, 7.33), 16, 0.02, color="#D1D5DB"))
    tabs = ["File", "Home", "Insert", "Design", "Transitions", "Animations", "Slide Show", "View"]
    for i, t in enumerate(tabs):
        col = "#D24726" if t == "Transitions" else "#4B5563"
        fw = "bold" if t == "Transitions" else "normal"
        ax.text(0.5 + i * 1.25, 8.15, t, fontsize=10, color=col, fontweight=fw, va="center")
    for i in range(12):
        ax.add_patch(FancyBboxPatch((0.45 + i * 1.2, 7.5), 0.85, 0.42, boxstyle="round,pad=0.04", fc="#F3F4F6", ec="#D1D5DB", lw=0.8))

    ax.add_patch(Rectangle((0, 0.4), 2.35, 6.93, color="#E5E7EB"))
    ax.add_patch(Rectangle((2.35, 0.4), 0.02, 6.93, color="#D1D5DB"))
    ax.add_patch(Rectangle((0.32, 5.75), 1.75, 1.0, color="#FFFFFF", ec="#D24726", lw=2))
    ax.imshow(bg_img, extent=[0.35, 2.04, 5.78, 6.72], aspect="auto", zorder=5)
    ax.text(0.15, 6.65, "1", fontsize=9, color="#4B5563", fontweight="bold")

    ax.add_patch(Rectangle((2.85, 0.85), 12.6, 6.1, color="#FFFFFF", ec="#CBD5E1", lw=1.5))
    ax.imshow(bg_img, extent=[2.9, 15.4, 0.9, 6.9], aspect="auto", zorder=5)

    ax.add_patch(Rectangle((0, 0), 16, 0.4, color="#FFFFFF"))
    ax.add_patch(Rectangle((0, 0.4), 16, 0.02, color="#D1D5DB"))
    ax.text(0.3, 0.2, f"Slide 1 of {total_slides}   |   Morph Ready", fontsize=9, color="#6B7280", va="center")
    ax.text(14.5, 0.2, "100%", fontsize=9, color="#6B7280", va="center")

    fig.savefig(out_path, dpi=120)
    plt.close(fig)


def make_character(path, primary, accent, badge_text):
    accent_col = f"#{accent.lstrip('#')}"
    fig, ax = plt.subplots(figsize=(5, 7), dpi=150)
    fig.patch.set_alpha(0.0)
    ax.set_facecolor("none")
    ax.set_xlim(0, 5)
    ax.set_ylim(0, 7)
    ax.axis("off")

    ax.add_patch(Ellipse((2.5, 0.45), 2.2, 0.35, color="#000000", alpha=0.25))
    ax.add_patch(FancyBboxPatch((1.75, 0.55), 0.58, 2.1, boxstyle="round,pad=0.08", fc="#1E293B", ec=accent_col, lw=2))
    ax.add_patch(FancyBboxPatch((2.67, 0.55), 0.58, 2.1, boxstyle="round,pad=0.08", fc="#1E293B", ec=accent_col, lw=2))
    ax.add_patch(FancyBboxPatch((1.65, 0.45), 0.72, 0.45, boxstyle="round,pad=0.06", fc=primary, ec="#FFFFFF", lw=1.5))
    ax.add_patch(FancyBboxPatch((2.63, 0.45), 0.72, 0.45, boxstyle="round,pad=0.06", fc=primary, ec="#FFFFFF", lw=1.5))
    ax.add_patch(FancyBboxPatch((1.45, 2.55), 2.1, 2.25, boxstyle="round,pad=0.18", fc=primary, ec="#FFFFFF", lw=2.5))
    ax.add_patch(FancyBboxPatch((1.9, 3.35), 1.2, 0.85, boxstyle="round,pad=0.08", fc="#0F172A", ec=accent_col, lw=2))
    ax.text(2.5, 3.77, badge_text[:8], color=accent_col, fontsize=15, fontweight="bold", ha="center", va="center")
    ax.add_patch(FancyBboxPatch((0.85, 2.75), 0.5, 1.8, boxstyle="round,pad=0.08", fc="#1E293B", ec=accent_col, lw=2))
    ax.add_patch(FancyBboxPatch((3.65, 2.75), 0.5, 1.8, boxstyle="round,pad=0.08", fc="#1E293B", ec=accent_col, lw=2))
    ax.add_patch(Circle((2.5, 5.65), 0.88, fc=primary, ec="#FFFFFF", lw=2.5))
    ax.add_patch(FancyBboxPatch((1.82, 5.42), 1.36, 0.48, boxstyle="round,pad=0.1", fc=accent_col, ec="#FFFFFF", lw=1.5))
    ax.add_patch(Rectangle((1.95, 5.72), 0.55, 0.08, color="#FFFFFF", alpha=0.7))

    fig.savefig(path, dpi=150, transparent=True)
    plt.close(fig)


def pic_xml(shape_id, name, rid, x, y, cx, cy, tilt=False):
    scene = SCENE_3D_TILT if tilt else ""
    return f"""
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="{shape_id}" name="{escape(name)}"/>
          <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="{rid}"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{scene}
        </p:spPr>
      </p:pic>"""


def text_card_xml(shape_id, name, x, y, cx, cy, title, subtitle, body, accent_hex="38BDF8"):
    acc = accent_hex.lstrip("#")
    return f"""
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="{shape_id}" name="{escape(name)}"/>
          <p:cNvSpPr/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="{int(x)}" y="{int(y)}"/><a:ext cx="{int(cx)}" cy="{int(cy)}"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst></a:prstGeom>
          <a:solidFill><a:srgbClr val="0F172A"><a:alpha val="78000"/></a:srgbClr></a:solidFill>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="{acc}"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square" lIns="228600" tIns="182880" rIns="228600" bIns="182880" anchor="t"/>
          <a:lstStyle/>
          <a:p>
            <a:r>
              <a:rPr lang="en-US" sz="2800" b="1"><a:solidFill><a:srgbClr val="{acc}"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr>
              <a:t>{escape(title)}</a:t>
            </a:r>
          </a:p>
          <a:p>
            <a:pPr><a:spcBef><a:spcPts val="400"/></a:spcBef></a:pPr>
            <a:r>
              <a:rPr lang="en-US" sz="1400" b="1"><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr>
              <a:t>{escape(subtitle)}</a:t>
            </a:r>
          </a:p>
          <a:p>
            <a:pPr><a:spcBef><a:spcPts val="1000"/></a:spcBef></a:pPr>
            <a:r>
              <a:rPr lang="en-US" sz="1500"><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr>
              <a:t>{escape(body)}</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>"""


def build_slide(shapes_xml, use_morph=True):
    trans = MORPH_TRANSITION if use_morph else ""
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:blipFill dpi="0" rotWithShape="1">
          <a:blip r:embed="rId2"/>
          <a:stretch><a:fillRect/></a:stretch>
        </a:blipFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      {shapes_xml}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{trans}
</p:sld>"""


CHARACTER_DEFAULTS = {
    "role": "",
    "tagline": "",
    "bio": "",
    "primary_hex": "#2563EB",
    "accent_hex": "38BDF8",
    "image_path": None,
}


def normalize_config(config, base_dir="."):
    """Fill missing keys with defaults, validate, and resolve image paths relative to base_dir."""
    cfg = {k: v for k, v in DEFAULT_CONFIG.items() if k != "characters"}
    cfg.update({k: v for k, v in config.items() if k != "characters"})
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
    for i, ch in enumerate(chars, start=1):
        if not ch.get("name"):
            raise SystemExit(f"characters[{i}]: 'name' is required")
        c = dict(CHARACTER_DEFAULTS)
        c.update({k: v for k, v in ch.items() if v is not None})
        c["accent_hex"] = str(c["accent_hex"]).lstrip("#")
        c["primary_hex"] = "#" + str(c["primary_hex"]).lstrip("#")
        c["image_path"] = resolve(ch.get("image_path"))
        norm.append(c)
    cfg["characters"] = norm
    cfg["background_path"] = resolve(cfg.get("background_path"))
    return cfg


def to_png(src, dst):
    """Copy any image (PNG/JPG/WebP...) as a real PNG, keeping transparency. Returns width/height."""
    with Image.open(src) as im:
        im = im.convert("RGBA")
        im.save(dst, "PNG")
        return im.width / im.height


def fit_box(x, y, cx, cy, aspect):
    """Fit an image of the given aspect (w/h) inside a box: centred horizontally, standing on the box bottom."""
    if aspect >= cx / cy:
        new_cx, new_cy = cx, cx / aspect
    else:
        new_cx, new_cy = cy * aspect, cy
    return x + (cx - new_cx) / 2, y + (cy - new_cy), new_cx, new_cy


def build_pptx(config, output_path):
    chars = config["characters"]
    n = len(chars)
    total_slides = n + 2

    with tempfile.TemporaryDirectory() as tmp:
        bg_file = os.path.join(tmp, "bg.png")
        if config.get("background_path"):
            to_png(config["background_path"], bg_file)
        else:
            make_cityscape(bg_file)

        ui_file = os.path.join(tmp, "ui_frame.png")
        make_ui_frame(bg_file, ui_file, config["deck_title"], total_slides)

        char_files = []
        aspects = []
        for idx, ch in enumerate(chars):
            cpath = os.path.join(tmp, f"char{idx + 1}.png")
            if ch.get("image_path"):
                aspects.append(to_png(ch["image_path"], cpath))
            else:
                make_character(cpath, ch["primary_hex"], ch["accent_hex"], ch["name"])
                aspects.append(5 / 7)
            char_files.append(cpath)

        def char_pic(i, x, y, cx, cy, tilt):
            fx, fy, fcx, fcy = fit_box(x, y, cx, cy, aspects[i])
            return pic_xml(3 + i, f"!!char{i + 1}", f"rId{4 + i}", fx, fy, fcx, fcy, tilt=tilt)
        plt.close("all")

        # Horizontal stage positions for flat & tilted views
        stage_xs = np.linspace(2600000, 8600000, n) if n > 1 else [5600000]
        slides_xml = []

        # Slide 1: Flat PowerPoint UI Overview
        s1 = [pic_xml(2, "!!ui_frame", "rId3", 0, 0, W, H, tilt=False)]
        for i in range(n):
            s1.append(char_pic(i, stage_xs[i] - 200000, 2100000, 2200000, 3080000, tilt=False))
        slides_xml.append(build_slide("".join(s1), use_morph=False))

        # Slides 2..N+1: Individual Character Pop-Outs
        for active in range(n):
            parts = [pic_xml(2, "!!ui_frame", "rId3", -400000, 2750000, W + 800000, H - 1500000, tilt=True)]
            for i in range(n):
                if i != active:
                    parts.append(char_pic(i, stage_xs[i], 3750000, 1450000, 2030000, tilt=True))
            # Alternate left/right pop-out
            pop_left = (active % 2 == 0)
            char_x = 1100000 if pop_left else 7200000
            card_x = 5400000 if pop_left else 950000
            ch = chars[active]
            parts.append(char_pic(active, char_x, 950000, 3600000, 5040000, tilt=False))
            parts.append(
                text_card_xml(
                    10, "bio_card", card_x, 900000, 5800000, 2500000,
                    f"{ch['name']}  |  {ch['role']}",
                    ch["tagline"],
                    ch["bio"],
                    ch["accent_hex"],
                )
            )
            slides_xml.append(build_slide("".join(parts), use_morph=True))

        # Final Slide: All Characters Pop Out Together
        fin = [pic_xml(2, "!!ui_frame", "rId3", -400000, 3150000, W + 800000, H - 1500000, tilt=True)]
        fin_xs = np.linspace(1400000, 7892000, n) if n > 1 else [4646000]
        for i in range(n):
            y_off = 1850000 if (n == 3 and i == 1) else 2100000
            fin.append(char_pic(i, fin_xs[i], y_off, 2900000, 4060000, tilt=False))
        fin.append(
            text_card_xml(
                10, "bio_card", 2100000, 450000, 7992000, 1300000,
                f"{config['deck_title']}  —  READY FOR LAUNCH",
                config.get("finale_subtitle", "3D PERSPECTIVE MORPH SHOWCASE"),
                config.get("finale_note", ""),
                chars[0]["accent_hex"],
            )
        )
        slides_xml.append(build_slide("".join(fin), use_morph=True))

        # Dynamic OOXML package manifests
        slide_overrides = "\n".join(
            f'  <Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            for i in range(1, total_slides + 1)
        )
        content_types = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
{slide_overrides}
</Types>"""

        root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"""

        sld_ids = "\n".join(f'    <p:sldId id="{256 + i}" r:id="rId{2 + i}"/>' for i in range(total_slides))
        presentation_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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

        pres_slide_rels = "\n".join(
            f'  <Relationship Id="rId{2 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i + 1}.xml"/>'
            for i in range(total_slides)
        )
        pres_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
{pres_slide_rels}
</Relationships>"""

        slide_master = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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

        slide_master_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"""

        slide_layout = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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

        slide_layout_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""

        theme1 = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PopOutTheme">
  <a:themeElements>
    <a:clrScheme name="PopOut">
      <a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E293B"/></a:dk2><a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>
      <a:accent1><a:srgbClr val="38BDF8"/></a:accent1><a:accent2><a:srgbClr val="E879F9"/></a:accent2>
      <a:accent3><a:srgbClr val="34D399"/></a:accent3><a:accent4><a:srgbClr val="FBBF24"/></a:accent4>
      <a:accent5><a:srgbClr val="F87171"/></a:accent5><a:accent6><a:srgbClr val="818CF8"/></a:accent6>
      <a:hlink><a:srgbClr val="38BDF8"/></a:hlink><a:folHlink><a:srgbClr val="C084FC"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="PopOut">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="PopOut">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"""

        char_rels = "\n".join(
            f'  <Relationship Id="rId{4 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/char{i + 1}.png"/>'
            for i in range(n)
        )
        slide_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/bg.png"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/ui_frame.png"/>
{char_rels}
</Relationships>"""

        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
            xml_parts = {
                "[Content_Types].xml": content_types,
                "_rels/.rels": root_rels,
                "ppt/presentation.xml": presentation_xml,
                "ppt/_rels/presentation.xml.rels": pres_rels,
                "ppt/slideMasters/slideMaster1.xml": slide_master,
                "ppt/slideMasters/_rels/slideMaster1.xml.rels": slide_master_rels,
                "ppt/slideLayouts/slideLayout1.xml": slide_layout,
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels": slide_layout_rels,
                "ppt/theme/theme1.xml": theme1,
            }
            for i, sxml in enumerate(slides_xml, start=1):
                xml_parts[f"ppt/slides/slide{i}.xml"] = sxml
                xml_parts[f"ppt/slides/_rels/slide{i}.xml.rels"] = slide_rels

            for name, content in xml_parts.items():
                ET.fromstring(content.encode("utf-8"))
                zf.writestr(name, content.encode("utf-8"))

            zf.write(bg_file, "ppt/media/bg.png")
            zf.write(ui_file, "ppt/media/ui_frame.png")
            for idx, cpath in enumerate(char_files):
                zf.write(cpath, f"ppt/media/char{idx + 1}.png")

    print(f"Created {output_path} ({os.path.getsize(output_path):,} bytes, {total_slides} slides)")


def main():
    parser = argparse.ArgumentParser(description="Generate a 3D Pop-Out Morph PowerPoint deck.")
    parser.add_argument("--config", help="Path to JSON config file (optional; uses freestyle defaults if omitted).")
    parser.add_argument("--output", default="3D_PopOut_Showcase.pptx", help="Output .pptx file path.")
    args = parser.parse_args()

    config, base_dir = DEFAULT_CONFIG, "."
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(args.config))

    out_dir = os.path.dirname(os.path.abspath(args.output))
    os.makedirs(out_dir, exist_ok=True)
    build_pptx(normalize_config(config, base_dir), args.output)


if __name__ == "__main__":
    main()
