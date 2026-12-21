#!/usr/bin/env python3
"""Smoke test for ppt-vertical-scroll-gallery: build decks and check valid OOXML with a scrolling layout.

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
GEN = HERE / "scripts" / "generate_scroll_gallery_pptx.py"
JPG_MAGIC = b"\xff\xd8\xff"
W, H = 12192000, 6858000
NAME_RE = re.compile(rb'name="(!![^"]+)"')


def build(args, out, expect_ok=True):
    r = subprocess.run([sys.executable, str(GEN), *args, "--output", str(out)], capture_output=True, text=True)
    if expect_ok:
        assert r.returncode == 0, r.stdout + r.stderr
        assert f"{out.stat().st_size:,} bytes" in r.stdout, r.stdout
    else:
        assert r.returncode != 0, "expected the generator to reject this config"
    return out


def box(xml, name):
    m = re.search(rb'name="' + name.encode() + rb'"/>.*?<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"',
                  xml, re.S)
    assert m, f"{name} missing"
    return tuple(int(v) for v in m.groups())


def check_deck(path, n):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for name in z.namelist():
        if name.endswith((".xml", ".rels")):
            ET.fromstring(z.read(name))
        if name.endswith(".jpg"):
            assert z.read(name)[:3] == JPG_MAGIC, f"{name} is not a real JPEG"
    assert len([m for m in z.namelist() if m.startswith("ppt/media/")]) == 2 * n, "need one background + one card per item"
    slides = sorted((s for s in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", s)),
                    key=lambda s: int(re.findall(r"\d+", s)[0]))
    assert len(slides) == n, f"{path}: {len(slides)} slides, expected {n}"
    xs = [z.read(s) for s in slides]
    names0 = sorted(NAME_RE.findall(xs[0]))
    assert len(set(names0)) == len(names0), "duplicate !! names"
    hero = None
    for a, x in enumerate(xs):
        assert sorted(NAME_RE.findall(x)) == names0, f"slide {a + 1}: Morph names differ"
        assert re.search(rb'<p:bg><p:bgPr><a:blipFill', x), "photo background missing"
        assert (b"p159:morph" in x) == (a > 0), f"slide {a + 1}: Morph must be on slides 2..N only"
        for k in range(n):
            _, ty, _, th = box(x, f"!!t{k + 1}_title")
            cx_, cy_, cw, ch = box(x, f"!!card{k + 1}")
            assert abs(cw / ch - 0.75) < 0.01, "cards must keep 3:4"
            if k < a:
                assert ty + th <= 0 and cy_ + ch <= 0, f"slide {a + 1}: item {k + 1} must be above the slide"
            elif k == a:
                assert 0 <= ty and ty + th <= H, f"slide {a + 1}: current title off-slide"
                hero = hero or (cx_, cy_, cw, ch)
                assert (cx_, cy_, cw, ch) == hero, f"slide {a + 1}: hero card moved"
            else:
                assert ty >= H, f"slide {a + 1}: item {k + 1} text must wait below the slide"
                assert cw < hero[2] and cx_ > hero[0], f"slide {a + 1}: card {k + 1} must queue right of the hero"
        _, fy, _, fh = box(x, "!!rail_fill")
        _, my, _, mh = box(x, f"!!marker{a + 1}")
        assert abs(fy + fh - (my + mh / 2)) < 5, f"slide {a + 1}: progress bar must reach the current marker"
    print(f"  ok {path.name}: {n} slides, text scrolls and cards queue as expected")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 4)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 3)

        from PIL import Image
        Image.new("RGB", (500, 1200), (90, 140, 70)).save(tmp / "tall.png")
        Image.new("RGB", (3000, 900), (200, 150, 90)).save(tmp / "wide.jpg")
        items = [{"title": f"第{i + 1}项", "body": "正文" * 30, "tags": "单个标签",
                  "image_path": ["tall.png", "wide.jpg", None][i % 3]} for i in range(8)]
        cfg = {"items": items, "marker": "heart", "bg_blur": 0, "reflection": False, "counter": False,
               "auto_advance_sec": 2}
        (tmp / "c.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        out = build(["--config", str(tmp / "c.json")], tmp / "eight.pptx")
        check_deck(out, 8)
        s2 = zipfile.ZipFile(out).read("ppt/slides/slide2.xml")
        assert b'prst="heart"' in s2 and b"<a:reflection" not in s2 and b'advTm="2000"' in s2

        for bad in ({"items": [{"title": "a"}, {"title": "b"}]}, {"items": [{"title": ""}] * 3},
                    {"items": [{"title": "a", "image_path": "missing.jpg"}, {"title": "b"}, {"title": "c"}]},
                    {"marker": "star"}, {"items": [{"title": "a", "tags": ["1", "2", "3", "4"]}] * 3}):
            (tmp / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
            build(["--config", str(tmp / "bad.json")], tmp / "bad.pptx", expect_ok=False)
        print("  ok invalid configs rejected")
    print("smoke test passed")


if __name__ == "__main__":
    main()
