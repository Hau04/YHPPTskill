#!/usr/bin/env python3
"""Smoke test for ppt-accordion-cards: build decks and check valid OOXML with a working accordion layout.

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
GEN = HERE / "scripts" / "generate_accordion_pptx.py"
JPG_MAGIC = b"\xff\xd8\xff"
W = 12192000


def build(args, out, expect_ok=True):
    r = subprocess.run([sys.executable, str(GEN), *args, "--output", str(out)], capture_output=True, text=True)
    if expect_ok:
        assert r.returncode == 0, r.stdout + r.stderr
        assert f"{out.stat().st_size:,} bytes" in r.stdout, r.stdout
    else:
        assert r.returncode != 0, "expected the generator to reject this config"
    return out


def card(xml, k):
    m = re.search(rb'name="!!card%d"/>.*?(?:<a:srcRect l="(\d+)" r="(\d+)"/>.*?)?<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>.*?fmla="val (\d+)"'
                  % k, xml, re.S)
    assert m, f"!!card{k} missing"
    l_, r_, x, y, cx, cy, adj = m.groups()
    return int(l_ or 0), int(x), int(cx), int(cy), int(adj)


def check_deck(path, n, overview_end=False, no_bullets=()):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for name in z.namelist():
        if name.endswith((".xml", ".rels")):
            ET.fromstring(z.read(name))
        if name.endswith(".jpg"):
            assert z.read(name)[:3] == JPG_MAGIC, f"{name} is not a real JPEG"
    slides = sorted((s for s in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", s)),
                    key=lambda s: int(re.findall(r"\d+", s)[0]))
    expect = n + 1 + (1 if overview_end else 0)
    assert len(slides) == expect, f"{path}: {len(slides)} slides, expected {expect}"
    xs = [z.read(s) for s in slides]
    right_edges, radii = set(), set()
    for a, x in enumerate(xs):
        assert (b"p159:morph" in x) == (a > 0), f"slide {a + 1}: Morph must be on slides 2..N only"
        cards = [card(x, k + 1) for k in range(n)]
        ws = [c[2] for c in cards]
        right_edges.add(cards[-1][1] + cards[-1][2])
        for c in cards:
            radii.add(round(c[4] / 100000 * min(c[2], c[3]) / 1000))
        for k in range(n - 1):
            assert cards[k][1] + cards[k][2] < cards[k + 1][1], f"slide {a + 1}: cards overlap"
        is_overview = a == 0 or (overview_end and a == len(xs) - 1)
        if is_overview:
            assert max(ws) - min(ws) <= 2, f"slide {a + 1}: overview cards must be equal"
            assert b"bullets" not in x
        else:
            k = a - 1
            assert ws[k] == max(ws) and ws[k] > 3 * min(ws), f"slide {a + 1}: card {k + 1} must be the open one"
            has = f'name="bullets{k + 1}"'.encode() in x
            assert has != (k in no_bullets), f"slide {a + 1}: bullets wrong on the open card"
            assert f'name="!!title{k + 1}"'.encode() in x
    assert len(right_edges) <= 1 or max(right_edges) - min(right_edges) <= n * 2, "row width changes between slides"
    assert max(radii) - min(radii) <= 2, f"corner radius must stay constant, got {sorted(radii)}"
    print(f"  ok {path.name}: {expect} slides, {n} cards, accordion layout as expected")
    return xs


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 5)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 4, True)

        from PIL import Image
        Image.new("RGB", (600, 1000), (60, 90, 120)).save(tmp / "tall.png")
        Image.new("RGB", (3000, 800), (200, 150, 90)).save(tmp / "wide.jpg")
        cfg = {"title": "照片卡片", "title_motion": "rotate", "cards": [
            {"title": "第一", "bullets": ["一"], "image_path": "tall.png"},
            {"title": "Second", "bullets": ["two"], "image_path": "wide.jpg"},
            "Third"]}
        (tmp / "c.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        xs = check_deck(build(["--config", str(tmp / "c.json")], tmp / "photo.pptx"), 3, no_bullets=(2,))
        assert all(b'name="!!veil1"' in x and b'name="!!veil2"' in x for x in xs), "photo cards need a veil"
        assert b'name="!!vtitle1"' in xs[0] and b'name="!!title2"' in xs[0], "CJK fades, Latin rotates"
        # the photo keeps its scale: wider card = smaller crop
        crops = [card(x, 1)[0] for x in xs]
        assert crops[1] == min(crops) and crops[1] < crops[0], "open photo card must show more of the photo"
        media = [m for m in zipfile.ZipFile(tmp / "photo.pptx").namelist() if m.startswith("ppt/media/")]
        assert len(media) == 2, f"one photo per photo card, got {media}"

        for bad in ({"cards": ["a", "b"]}, {"cards": [{"subtitle": "x"}, "b", "c"]},
                    {"cards": ["a", "b", {"title": "c", "image_path": "missing.jpg"}]},
                    {"title_motion": "spin"}, {"card_hexes": ["FFFFFF"]},
                    {"cards": ["a", "b", {"title": "c", "bullets": ["1", "2", "3", "4", "5", "6"]}]}):
            (tmp / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
            build(["--config", str(tmp / "bad.json")], tmp / "bad.pptx", expect_ok=False)
        print("  ok invalid configs rejected")
    print("smoke test passed")


if __name__ == "__main__":
    main()
