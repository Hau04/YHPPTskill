#!/usr/bin/env python3
"""Smoke test for ppt-glass-slide-reveal: build decks and check they are valid OOXML with an aligned lens.

Run from the skill folder (scripts/run_skill_tests.py does this):  python tests/smoke_test.py
"""

import io
import json
import pathlib
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

HERE = pathlib.Path(__file__).resolve().parent.parent
GEN = HERE / "scripts" / "generate_glass_slide_pptx.py"
JPG_MAGIC = b"\xff\xd8\xff"
W, H = 12192000, 6858000
NAME_RE = re.compile(rb'name="(!![^"]+)"')


def build(args, out):
    r = subprocess.run([sys.executable, str(GEN), *args, "--output", str(out)], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    return out


def lens_offset_error(z, slide_xml, scene):
    """|lens x from its crop - lens x on the slide| in EMU (0 = colour exactly over the backdrop)."""
    from PIL import Image
    pic = re.search(rb'<p:pic>\s*<p:nvPicPr><p:cNvPr id="\d+" name="!!glass_lens"/>.*?</p:pic>', slide_xml, re.S)
    assert pic, "lens must be a p:pic"
    pic = pic.group(0)
    assert b'prst="parallelogram"' in pic, "lens must be cropped to a parallelogram"
    l = int(re.search(rb'<a:srcRect l="(-?\d+)"', pic).group(1))
    x = int(re.search(rb'<a:off x="(-?\d+)"', pic).group(1))
    wpx = Image.open(io.BytesIO(z.read(f"ppt/media/lens{scene}.jpg"))).size[0]
    pad = (wpx - 1920) / 2 * W / 1920
    return abs(l / 100000 * (W + 2 * pad) - pad - x)


def check_deck(path, n_scenes):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for n in z.namelist():
        if n.endswith((".xml", ".rels")):
            ET.fromstring(z.read(n))
        if n.endswith(".jpg"):
            assert z.read(n)[:3] == JPG_MAGIC, f"{path}: {n} is not a real JPEG"
    slides = sorted((n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                    key=lambda n: int(re.findall(r"\d+", n)[0]))
    assert len(slides) == 2 * n_scenes, f"{path}: {len(slides)} slides, expected {2 * n_scenes}"
    for k in range(n_scenes):
        a, b = z.read(slides[2 * k]), z.read(slides[2 * k + 1])
        if k == 0:
            assert b"<p:transition" not in a, "first slide must not have a transition"
        else:
            assert b"<p:fade/>" in a and b"p159:morph" not in a, "a new scene must start with a fade"
        assert b'p159:morph option="byObject"' in b, f"scene {k + 1}: Morph missing on the reveal slide"
        na, nb = sorted(NAME_RE.findall(a)), sorted(NAME_RE.findall(b))
        assert na == nb, f"scene {k + 1}: Morph names differ {na} vs {nb}"
        assert len(set(na)) == len(na), "duplicate !! names"
        for sx in (a, b):
            err = lens_offset_error(z, sx, k + 1)
            assert err < 5000, f"scene {k + 1}: lens crop off by {err:.0f} EMU"
        assert b"lnSpc" not in a.replace(b"<a:lnSpc>", b"").replace(b"</a:lnSpc>", b""), "invalid lnSpc"
    print(f"  ok {path.name}: {2 * n_scenes} slides, lens aligned on every slide")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 1)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 2)

        from PIL import Image
        Image.new("RGB", (500, 900), (90, 140, 70)).save(tmp / "tall.png")
        Image.new("RGB", (3000, 1000), (200, 150, 90)).save(tmp / "wide.jpg")
        cfg = {"letterbox": False, "slant": 0, "tags": "One tag & <more>",
               "scenes": [{"title": "A & <B>", "body": "Line one\nLine <two>", "image_path": "tall.png",
                           "lens_center": 0.2, "lens_width": 0.6, "enter_from": "left"},
                          {"title": "很长很长的中文标题测试很长很长很长", "subtitle": "", "body": "", "image_path": "wide.jpg",
                           "lens_center": 0.8, "lens_width": 0.15, "tags": []},
                          {"title": "Third", "morph_sec": 5, "blur": 0, "darken": 1}]}
        (tmp / "cfg.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        check_deck(build(["--config", str(tmp / "cfg.json")], tmp / "three.pptx"), 3)

        bad_cases = [({"lens_center": 0.9}, "lens_center"), ({"enter_from": "up"}, "enter_from"),
                     ({"tags": ["a", "b", "c", "d"]}, "3 tags"), ({"image_path": "missing.jpg"}, "not found"),
                     ({"title": " "}, "title"), ({"scenes": [{}] * 7}, "1-6")]
        for bad, msg in bad_cases:
            (tmp / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
            r = subprocess.run([sys.executable, str(GEN), "--config", str(tmp / "bad.json"), "--output", str(tmp / "bad.pptx")],
                               capture_output=True, text=True)
            assert r.returncode != 0 and msg in (r.stdout + r.stderr), f"bad config {bad} should fail with '{msg}'"
        print("  ok invalid configs rejected")
    print("ppt-glass-slide-reveal smoke test passed")


if __name__ == "__main__":
    main()
