#!/usr/bin/env python3
"""Smoke test for ppt-panoramic-carousel: build decks and check they are valid OOXML with a gliding photo row.

Run from the skill folder (scripts/run_skill_tests.py does this):  python tests/smoke_test.py
"""

import json
import pathlib
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

HERE = pathlib.Path(__file__).resolve().parent.parent
GEN = HERE / "scripts" / "generate_carousel_pptx.py"
JPG_MAGIC = b"\xff\xd8\xff"
W = 12192000
NAME_RE = re.compile(rb'name="(!![^"]+)"')


def build(args, out, expect_ok=True):
    r = subprocess.run([sys.executable, str(GEN), *args, "--output", str(out)], capture_output=True, text=True)
    if expect_ok:
        assert r.returncode == 0, r.stdout + r.stderr
        assert f"{out.stat().st_size:,} bytes" in r.stdout, r.stdout
    else:
        assert r.returncode != 0, "expected the generator to reject this config"
    return out


def photo_x(slide_xml, i):
    m = re.search(rb'name="!!photo%d"/>.*?<a:off x="(-?\d+)"' % i, slide_xml, re.S)
    assert m, f"!!photo{i} missing"
    return int(m.group(1))


def check_deck(path, n):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for name in z.namelist():
        if name.endswith((".xml", ".rels")):
            ET.fromstring(z.read(name))
        if name.endswith(".jpg"):
            assert z.read(name)[:3] == JPG_MAGIC, f"{path}: {name} is not a real JPEG"
    media = [m for m in z.namelist() if m.startswith("ppt/media/")]
    assert len(media) == n, f"{path}: {len(media)} media files, expected {n} (photos must be shared, not copied)"
    slides = sorted((s for s in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", s)),
                    key=lambda s: int(re.findall(r"\d+", s)[0]))
    assert len(slides) == n, f"{path}: {len(slides)} slides, expected {n}"
    pres = z.read("ppt/presentation.xml")
    assert pres.count(b"<p:sldId ") == n, "presentation.xml slide list mismatch"
    names0 = None
    for k, s in enumerate(slides):
        x = z.read(s)
        names = sorted(NAME_RE.findall(x))
        assert len(set(names)) == len(names), "duplicate !! names"
        names0 = names0 or names
        assert names == names0, f"slide {k + 1}: Morph names differ"
        for need in (b"!!band_top", b"!!band_bottom", b"!!title"):
            assert need in names, f"slide {k + 1}: {need.decode()} missing"
        assert b"<a:glow " in x and b"<a:quadBezTo>" in x, "curved glowing bands missing"
        if k == 0:
            assert b"p159:morph" not in x, "first slide must not use Morph"
        else:
            assert b'p159:morph option="byObject"' in x, f"slide {k + 1}: Morph missing"
        # photo k is centred on slide k, and cards keep a constant step
        xs = [photo_x(x, i + 1) for i in range(n)]
        cx = re.search(rb'name="!!photo1"/>.*?<a:ext cx="(\d+)"', x, re.S)
        card = int(cx.group(1))
        assert abs(xs[k] + card / 2 - W / 2) < 2, f"slide {k + 1}: photo {k + 1} not centred"
        steps = {xs[i + 1] - xs[i] for i in range(n - 1)}
        assert max(steps) - min(steps) <= 2, "uneven card spacing"
    print(f"  ok {path.name}: {n} slides, photo row glides one card per slide")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 4)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 5)

        from PIL import Image
        Image.new("RGB", (500, 900), (90, 140, 70)).save(tmp / "tall.png")
        Image.new("RGB", (3000, 1000), (200, 150, 90)).save(tmp / "wide.jpg")
        cfg = {"title": "测试标题 · 弧形轮播", "photos": ["tall.png", {"image_path": "wide.jpg", "caption": "宽图"},
                                                       {"image_path": None}], "card_width": 1, "glow_pt": 0,
               "auto_advance_sec": 3}
        (tmp / "c.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        out = build(["--config", str(tmp / "c.json")], tmp / "custom.pptx")
        check_deck_no_glow = zipfile.ZipFile(out).read("ppt/slides/slide2.xml")
        assert b"!!fade_left" not in check_deck_no_glow, "full-width cards must not get side fades"
        assert b'advTm="3000"' in check_deck_no_glow, "auto advance missing"

        for bad in ({"title": "x", "photos": ["tall.png"]}, {"title": ""},
                    {"title": "x", "photos": ["missing.jpg", "tall.png", "wide.jpg"]},
                    {"title": "x", "band_edge": 0.3, "band_center": 0.2}):
            (tmp / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
            build(["--config", str(tmp / "bad.json")], tmp / "bad.pptx", expect_ok=False)
        print("  ok invalid configs rejected")
    print("smoke test passed")


if __name__ == "__main__":
    main()
