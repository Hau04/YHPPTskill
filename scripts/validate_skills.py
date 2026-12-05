#!/usr/bin/env python3
"""Check every skill in skills/ follows the Agent Skills layout.

- skills/<name>/SKILL.md exists with YAML frontmatter
- frontmatter `name` equals the folder name (lowercase, digits, hyphens, max 64)
- `description` is present and at most 1024 characters
- relative links in SKILL.md point to existing files
- every skill is listed in .claude-plugin/marketplace.json (and every listed path exists)
- Python scripts compile
"""

import json
import pathlib
import py_compile
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
NAME_RE = re.compile(r"^[a-z0-9]+(-[a-z0-9]+)*$")
LINK_RE = re.compile(r"\]\(([^)#\s]+)(?:#[^)]*)?\)")


def frontmatter(text):
    if not text.startswith("---\n"):
        return None
    end = text.find("\n---", 4)
    if end < 0:
        return None
    fields = {}
    for line in text[4:end].splitlines():
        if ":" in line and not line.startswith(" "):
            k, v = line.split(":", 1)
            fields[k.strip()] = v.strip().strip('"').strip("'")
    return fields


def main():
    errors = []
    skills_dir = ROOT / "skills"
    skills = sorted(p for p in skills_dir.iterdir() if p.is_dir()) if skills_dir.exists() else []
    if not skills:
        errors.append("no skills found in skills/")

    for skill in skills:
        rel = skill.relative_to(ROOT)
        md = skill / "SKILL.md"
        if not md.exists():
            errors.append(f"{rel}: missing SKILL.md")
            continue
        text = md.read_text(encoding="utf-8")
        fm = frontmatter(text)
        if fm is None:
            errors.append(f"{rel}/SKILL.md: missing YAML frontmatter (--- ... ---)")
            continue
        name, desc = fm.get("name", ""), fm.get("description", "")
        if name != skill.name:
            errors.append(f"{rel}/SKILL.md: name '{name}' must equal folder name '{skill.name}'")
        if not NAME_RE.match(name) or len(name) > 64:
            errors.append(f"{rel}/SKILL.md: name must be lowercase letters/digits/hyphens, max 64")
        if not desc:
            errors.append(f"{rel}/SKILL.md: description is required")
        elif len(desc) > 1024:
            errors.append(f"{rel}/SKILL.md: description is {len(desc)} chars (max 1024)")
        for target in LINK_RE.findall(text):
            if "://" in target or target.startswith("mailto:"):
                continue
            if not (skill / target).exists():
                errors.append(f"{rel}/SKILL.md: broken link -> {target}")
        for py in skill.rglob("*.py"):
            try:
                py_compile.compile(str(py), doraise=True, cfile=None)
            except py_compile.PyCompileError as e:
                errors.append(f"{py.relative_to(ROOT)}: {e.msg}")

    mp = ROOT / ".claude-plugin" / "marketplace.json"
    if mp.exists():
        data = json.loads(mp.read_text(encoding="utf-8"))
        listed = set()
        for plugin in data.get("plugins", []):
            for s in plugin.get("skills", []):
                p = (ROOT / s).resolve()
                listed.add(p)
                if not (p / "SKILL.md").exists():
                    errors.append(f"marketplace.json: {s} has no SKILL.md")
        for skill in skills:
            if skill.resolve() not in listed:
                errors.append(f"marketplace.json: skills/{skill.name} is not listed in any plugin")
    else:
        errors.append(".claude-plugin/marketplace.json missing")

    if errors:
        print("Skill validation FAILED:")
        for e in errors:
            print("  -", e)
        return 1
    print(f"OK: {len(skills)} skill(s) valid: " + ", ".join(s.name for s in skills))
    return 0


if __name__ == "__main__":
    sys.exit(main())
