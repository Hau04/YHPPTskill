"""Shared helpers for the repo scripts: find skills, read frontmatter and categories."""

import json
import pathlib
import re

ROOT = pathlib.Path(__file__).resolve().parent.parent
SKILLS_DIR = ROOT / "skills"
CATEGORIES_FILE = SKILLS_DIR / "categories.json"
MARKETPLACE_FILE = ROOT / ".claude-plugin" / "marketplace.json"

NAME_RE = re.compile(r"^[a-z0-9]+(-[a-z0-9]+)*$")


def load_categories():
    return json.loads(CATEGORIES_FILE.read_text(encoding="utf-8"))


def frontmatter(text):
    """Return the simple `key: value` pairs of a SKILL.md frontmatter, or None if missing."""
    text = text.replace("\r\n", "\n")
    if not text.startswith("---\n"):
        return None
    end = text.find("\n---", 4)
    if end < 0:
        return None
    fields = {}
    for line in text[4:end].splitlines():
        if ":" in line and not line.startswith((" ", "\t")):
            key, value = line.split(":", 1)
            fields[key.strip()] = value.strip().strip('"').strip("'")
    return fields


def find_skills():
    """Yield dicts for every skills/<category>/<skill>/ folder (SKILL.md may be missing - the validator reports it)."""
    skills = []
    if not SKILLS_DIR.exists():
        return skills
    for cat_dir in sorted(p for p in SKILLS_DIR.iterdir() if p.is_dir()):
        for skill_dir in sorted(p for p in cat_dir.iterdir() if p.is_dir()):
            md = skill_dir / "SKILL.md"
            fm = frontmatter(md.read_text(encoding="utf-8")) if md.exists() else None
            skills.append(
                {
                    "category": cat_dir.name,
                    "dir": skill_dir,
                    "rel": skill_dir.relative_to(ROOT).as_posix(),
                    "name": (fm or {}).get("name", ""),
                    "description": (fm or {}).get("description", ""),
                    "frontmatter": fm,
                    "has_skill_md": md.exists(),
                }
            )
    return skills
