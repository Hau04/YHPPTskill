#!/usr/bin/env python3
"""Smoke test for ppt-3d-popout: build decks and check they are valid OOXML.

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
GEN = HERE / "scripts" / "generate_3d_popout_pptx.py"
PNG_MAGIC = b"\x89PNG\r\n\x1a\n"


def build(args, out):
    r = subprocess.run([sys.executable, str(GEN), *args, "--output", str(out)], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    return out


def check_deck(path, slides_expected):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for n in z.namelist():
        if n.endswith((".xml", ".rels")):
            ET.fromstring(z.read(n))
        if n.endswith(".png"):
            assert z.read(n)[:8] == PNG_MAGIC, f"{path}: {n} is not a real PNG"
    slides = sorted(n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n))
    assert len(slides) == slides_expected, f"{path}: {len(slides)} slides, expected {slides_expected}"
    for s in slides:
        xml = z.read(s)
        assert b'spcBef="' not in xml, f"{path}: invalid spcBef attribute in {s}"
    # slide 1 has no transition, all others use Morph
    assert b"p159:morph" not in z.read(slides[0])
    for s in slides[1:]:
        assert b'p159:morph option="byObject"' in z.read(s), f"{s}: Morph transition missing"
    print(f"  ok {path.name}: {len(slides)} slides")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 5)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 5)

        # custom JPG background + wide PNG character + XML-special characters, 2 characters
        from PIL import Image
        Image.new("RGB", (320, 180), (30, 60, 90)).save(tmp / "bg.jpg")
        Image.new("RGBA", (400, 200), (220, 40, 90, 255)).save(tmp / "wide.png")
        cfg = {
            "deck_title": "Team & <Co>",
            "background_path": "bg.jpg",
            "characters": [
                {"name": "Ming", "role": "Lead", "bio": "Uses <tags> & ampersands", "image_path": "wide.png"},
                {"name": "Li", "accent_hex": "#FBBF24"},
            ],
        }
        (tmp / "cfg2.json").write_text(json.dumps(cfg), encoding="utf-8")
        check_deck(build(["--config", str(tmp / "cfg2.json")], tmp / "two.pptx"), 4)

        # 4 characters -> 6 slides
        cfg4 = {"deck_title": "FOUR", "characters": [{"name": n} for n in ("A", "B", "C", "D")]}
        (tmp / "cfg4.json").write_text(json.dumps(cfg4), encoding="utf-8")
        check_deck(build(["--config", str(tmp / "cfg4.json")], tmp / "four.pptx"), 6)

        # 1 character must be rejected
        (tmp / "bad.json").write_text(json.dumps({"characters": [{"name": "x"}]}), encoding="utf-8")
        r = subprocess.run([sys.executable, str(GEN), "--config", str(tmp / "bad.json"), "--output", str(tmp / "bad.pptx")],
                           capture_output=True, text=True)
        assert r.returncode != 0 and "2-4" in (r.stdout + r.stderr), "1-character config should fail"
        print("  ok invalid config rejected")
    print("ppt-3d-popout smoke test passed")


if __name__ == "__main__":
    main()
