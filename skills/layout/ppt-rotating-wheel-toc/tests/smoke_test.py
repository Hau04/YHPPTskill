#!/usr/bin/env python3
"""Smoke test for ppt-rotating-wheel-toc: build decks and check they are valid OOXML with a turning dial.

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
GEN = HERE / "scripts" / "generate_wheel_toc_pptx.py"
JPG_MAGIC, PNG_MAGIC = b"\xff\xd8\xff", b"\x89PNG"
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


def shape(xml, name):
    m = re.search(rb'name="' + name.encode() + rb'"/>.*?</p:(?:sp|pic)>', xml, re.S)
    assert m, f"{name} missing"
    return m.group(0)


def xfrm(block):
    rot = re.search(rb'<a:xfrm(?: rot="(\d+)")?>', block).group(1)
    x, y = map(int, re.search(rb'<a:off x="(-?\d+)" y="(-?\d+)"', block).groups())
    cx, cy = map(int, re.search(rb'<a:ext cx="(\d+)" cy="(\d+)"', block).groups())
    return (int(rot) / 60000 if rot else 0.0), x, y, cx, cy


def check_deck(path, n_sec, focus=True):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for name in z.namelist():
        if name.endswith((".xml", ".rels")):
            ET.fromstring(z.read(name))
        if name.endswith(".jpg"):
            assert z.read(name)[:3] == JPG_MAGIC, f"{name} is not a real JPEG"
        if name.endswith(".png"):
            assert z.read(name)[:4] == PNG_MAGIC, f"{name} is not a real PNG"
    slides = sorted((s for s in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", s)),
                    key=lambda s: int(re.findall(r"\d+", s)[0]))
    n_slides = 2 + (n_sec if focus else 0)
    assert len(slides) == n_slides, f"{path}: {len(slides)} slides, expected {n_slides}"
    xs = [z.read(s) for s in slides]
    names0 = sorted(NAME_RE.findall(xs[0]))
    assert len(set(names0)) == len(names0), "duplicate !! names"
    assert sum(1 for n in names0 if n.startswith(b"!!sector")) == n_sec
    assert sum(1 for n in names0 if n.startswith(b"!!item")) == n_sec
    for k, x in enumerate(xs):
        assert sorted(NAME_RE.findall(x)) == names0, f"slide {k + 1}: Morph names differ"
        if k == 0:
            assert b"p159:morph" not in x, "first slide must not use Morph"
        else:
            assert b'p159:morph option="byObject"' in x, f"slide {k + 1}: Morph missing"
        # every sector box is centred on the same wheel centre
        centres = set()
        for i in range(n_sec):
            _, sx, sy, cx, cy = xfrm(shape(x, f"!!sector{i + 1}"))
            assert cx == cy, "sector box must be square"
            centres.add((sx + cx // 2, sy + cy // 2))
        assert len(centres) == 1, f"slide {k + 1}: sectors not on one wheel centre"
    # closed -> open: fan grows, rings turn back to 0, labels come up onto the slide
    s0, s1 = xfrm(shape(xs[0], "!!sector1")), xfrm(shape(xs[1], "!!sector1"))
    assert s1[3] > 3 * s0[3], "fan must bloom out of the hub"
    assert xfrm(shape(xs[0], "!!ring_outer"))[0] != 0 and xfrm(shape(xs[1], "!!ring_outer"))[0] == 0
    for i in range(n_sec):
        y0, y1 = xfrm(shape(xs[0], f"!!item{i + 1}"))[2], xfrm(shape(xs[1], f"!!item{i + 1}"))[2]
        assert y0 >= H and 0 <= y1 < H, f"item {i + 1} must fly from below the slide into the wheel"
    # focus slides: section k highlighted and its label centred at the top
    for k in range(n_sec if focus else 0):
        x = xs[2 + k]
        _, ix, iy, icx, _ = xfrm(shape(x, f"!!item{k + 1}"))
        assert abs(ix + icx // 2 - W // 2) < 5, f"focus {k + 1}: section not turned to the top"
        hi = [i for i in range(n_sec) if b'<a:alpha val="50000"/>' in shape(x, f"!!sector{i + 1}")]
        assert hi == [k], f"focus {k + 1}: highlighted sectors {hi}"
    print(f"  ok {path.name}: {n_slides} slides, {n_sec} sections, dial turns as expected")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 5)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 4)

        from PIL import Image
        Image.new("RGB", (600, 1000), (60, 90, 120)).save(tmp / "tall.png")
        cfg = {"hub_title": "目录", "hub_subtitle": "", "image_path": "tall.png", "focus_slides": False,
               "sections": ["一", "二", {"title": "第三部分", "desc": "说明"}, "四", "五", "六"]}
        (tmp / "c.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        check_deck(build(["--config", str(tmp / "c.json")], tmp / "six.pptx"), 6, focus=False)

        for bad in ({"sections": ["a", "b"]}, {"hub_title": ""}, {"image_path": "missing.jpg"},
                    {"shade": 2}, {"sections": [{"desc": "no title"}, "b", "c"]}):
            (tmp / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
            build(["--config", str(tmp / "bad.json")], tmp / "bad.pptx", expect_ok=False)
        print("  ok invalid configs rejected")
    print("smoke test passed")


if __name__ == "__main__":
    main()
