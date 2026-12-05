#!/usr/bin/env python3
"""Smoke test for ppt-morph-character-intro: build decks and check they are valid OOXML.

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
GEN = HERE / "scripts" / "generate_morph_intro_pptx.py"
PNG_MAGIC = b"\x89PNG\r\n\x1a\n"
NAME_RE = re.compile(rb'name="(!![^"]+)"')


def build(args, out):
    r = subprocess.run([sys.executable, str(GEN), *args, "--output", str(out)], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    return out


def check_deck(path, n_chars, minis=True):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for n in z.namelist():
        if n.endswith((".xml", ".rels")):
            ET.fromstring(z.read(n))
        if n.endswith(".png"):
            assert z.read(n)[:8] == PNG_MAGIC, f"{path}: {n} is not a real PNG"
    slides = sorted(n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n))
    assert len(slides) == 2, f"{path}: {len(slides)} slides, expected 2"
    s1, s2 = z.read(slides[0]), z.read(slides[1])
    assert b"p159:morph" not in s1, "slide 1 must not have a transition"
    assert b'p159:morph option="byObject"' in s2, "slide 2 Morph missing"
    names1, names2 = sorted(NAME_RE.findall(s1)), sorted(NAME_RE.findall(s2))
    assert names1 == names2, f"Morph names differ: {names1} vs {names2}"
    expected = 5 + n_chars * (2 if minis else 1)  # logo, panel, badge, highlight, body + chars (+ minis)
    assert len(names1) == expected, f"{len(names1)} !! objects, expected {expected}"
    assert len(set(names1)) == len(names1), "duplicate !! names"
    assert b'spcBef="' not in s1 + s2, "invalid spcBef attribute"
    print(f"  ok {path.name}: 2 slides, {len(names1)} Morph objects")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 4)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 4)

        from PIL import Image
        Image.new("RGB", (320, 180), (240, 230, 210)).save(tmp / "bg.jpg")
        Image.new("RGBA", (400, 200), (220, 40, 90, 255)).save(tmp / "wide.png")
        Image.new("RGBA", (300, 120), (20, 20, 20, 255)).save(tmp / "logo.png")
        cfg = {
            "logo_image_path": "logo.png",
            "brand_tag": "A & <B>",
            "highlight_text": "潮玩新品 & more",
            "body_text": "Line one\nLine <two>",
            "background_path": "bg.jpg",
            "minis": False,
            "characters": [{"name": "W", "image_path": "wide.png"}, {"name": "X", "color": "#88CCEE"}],
        }
        (tmp / "cfg2.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        check_deck(build(["--config", str(tmp / "cfg2.json")], tmp / "two.pptx"), 2, minis=False)

        (tmp / "one.json").write_text(json.dumps({"logo_text": "Solo", "characters": [{"name": "A"}]}), encoding="utf-8")
        check_deck(build(["--config", str(tmp / "one.json")], tmp / "one.pptx"), 1)

        (tmp / "bad.json").write_text(json.dumps({"characters": [{"name": c} for c in "ABCDE"]}), encoding="utf-8")
        r = subprocess.run([sys.executable, str(GEN), "--config", str(tmp / "bad.json"), "--output", str(tmp / "bad.pptx")],
                           capture_output=True, text=True)
        assert r.returncode != 0 and "1-4" in (r.stdout + r.stderr), "5-character config should fail"
        print("  ok invalid config rejected")
    print("ppt-morph-character-intro smoke test passed")


if __name__ == "__main__":
    main()
