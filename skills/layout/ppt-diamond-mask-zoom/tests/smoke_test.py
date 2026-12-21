#!/usr/bin/env python3
"""Smoke test for ppt-diamond-mask-zoom: build decks and check they are valid OOXML.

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
GEN = HERE / "scripts" / "generate_diamond_mask_pptx.py"
JPG_MAGIC = b"\xff\xd8\xff"


def build(args, out):
    r = subprocess.run([sys.executable, str(GEN), *args, "--output", str(out)], capture_output=True, text=True)
    assert r.returncode == 0, r.stdout + r.stderr
    return out


def check_deck(path, n_slides, zoom_by="112000", dur="10000"):
    z = zipfile.ZipFile(path)
    assert z.testzip() is None, f"{path}: corrupt zip"
    for n in z.namelist():
        if n.endswith((".xml", ".rels")):
            ET.fromstring(z.read(n))
        if n.endswith((".jpg", ".jpeg")):
            assert z.read(n)[:3] == JPG_MAGIC, f"{path}: {n} is not a real JPEG"
    slides = sorted((n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                    key=lambda n: int(re.findall(r"\d+", n)[0]))
    assert len(slides) == n_slides, f"{path}: {len(slides)} slides, expected {n_slides}"
    for i, name in enumerate(slides):
        x = z.read(name)
        assert x.count(b"<a:custGeom") >= 1, f"{name}: mask custGeom missing"
        assert x.count(b"<a:moveTo>") >= 7, f"{name}: mask needs outer rect + 6 diamond sub-paths"
        assert b"<p:animScale>" in x, f"{name}: zoom animScale missing"
        assert f'x="{zoom_by}"'.encode() in x, f"{name}: zoom amount {zoom_by} missing"
        assert f'dur="{dur}"'.encode() in x, f"{name}: zoom duration {dur} missing"
        assert b'presetClass="emph"' in x and b'nodeType="withEffect"' in x, f"{name}: zoom must auto-start"
        assert b"<p:pic>" in x, f"{name}: photo missing"
        assert b'spcBef="' not in x, f"{name}: invalid spcBef attribute"
        assert (b"<p:transition" in x) == (i > 0), f"{name}: only slides after the first get a transition"
    print(f"  ok {path.name}: {n_slides} slides with mask + zoom")


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = pathlib.Path(tmp)
        check_deck(build([], tmp / "demo.pptx"), 1)
        check_deck(build(["--config", str(HERE / "assets" / "example_config.json")], tmp / "example.pptx"), 2)

        from PIL import Image
        Image.new("RGB", (400, 600), (90, 120, 80)).save(tmp / "tall.png")   # portrait PNG -> cropped JPEG
        Image.new("RGB", (2400, 900), (200, 150, 90)).save(tmp / "wide.jpg")
        cfg = {
            "zoom_percent": 105, "zoom_duration_sec": 4, "mask_hex": "#111827", "text_hex": "#F9FAFB",
            "slides": [
                {"title": "A & <B>", "body": "Line one\nLine <two> & more", "image_path": "tall.png"},
                {"title": "雾隐深林测试标题很长很长很长很长", "label": "", "image_path": "wide.jpg", "side": "right"},
                {"body": "Body only", "window_border_pt": 0},
            ],
        }
        (tmp / "cfg.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
        check_deck(build(["--config", str(tmp / "cfg.json")], tmp / "three.pptx"), 3, zoom_by="105000", dur="4000")

        for bad, msg in (({"zoom_percent": 300}, "100..200"), ({"title": "", "body": ""}, "required"),
                         ({"image_path": "missing.jpg"}, "not found"), ({"side": "up"}, "side")):
            (tmp / "bad.json").write_text(json.dumps(bad), encoding="utf-8")
            r = subprocess.run([sys.executable, str(GEN), "--config", str(tmp / "bad.json"), "--output", str(tmp / "bad.pptx")],
                               capture_output=True, text=True)
            assert r.returncode != 0 and msg in (r.stdout + r.stderr), f"bad config {bad} should fail with '{msg}'"
        print("  ok invalid configs rejected")
    print("ppt-diamond-mask-zoom smoke test passed")


if __name__ == "__main__":
    main()
