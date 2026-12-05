#!/usr/bin/env python3
"""Check that every skill follows the repo layout and the Agent Skills format.

Layout: skills/<category>/<skill-name>/SKILL.md, categories listed in skills/categories.json.

Checks:
- category folders are listed in skills/categories.json
- SKILL.md exists with YAML frontmatter; `name` equals the folder name
  (lowercase letters, digits, hyphens, max 64) and is unique in the repo
- `description` present, max 1024 characters
- relative links in SKILL.md point to existing files
- Python files compile
- README catalog, category READMEs and marketplace.json are up to date (build_catalog.py --check)
"""

import py_compile
import re
import subprocess
import sys

from skilllib import NAME_RE, ROOT, SKILLS_DIR, find_skills, load_categories

LINK_RE = re.compile(r"\]\(([^)#\s]+)(?:#[^)]*)?\)")


def main():
    errors = []
    category_ids = {c["id"] for c in load_categories()}

    for p in SKILLS_DIR.iterdir():
        if p.is_dir() and p.name not in category_ids:
            errors.append(f"skills/{p.name}: unknown category (add it to skills/categories.json)")

    skills = find_skills()
    if not skills:
        errors.append("no skills found under skills/<category>/")

    seen = {}
    for s in skills:
        rel, d = s["rel"], s["dir"]
        if not s["has_skill_md"]:
            errors.append(f"{rel}: missing SKILL.md")
            continue
        fm = s["frontmatter"]
        if fm is None:
            errors.append(f"{rel}/SKILL.md: missing YAML frontmatter (--- ... ---)")
            continue
        name, desc = s["name"], s["description"]
        if name != d.name:
            errors.append(f"{rel}/SKILL.md: name '{name}' must equal the folder name '{d.name}'")
        if not NAME_RE.match(name) or len(name) > 64:
            errors.append(f"{rel}/SKILL.md: name must be lowercase letters/digits/hyphens, max 64 chars")
        if name in seen:
            errors.append(f"{rel}: duplicate skill name '{name}' (also in {seen[name]})")
        seen[name] = rel
        if not desc:
            errors.append(f"{rel}/SKILL.md: description is required")
        elif len(desc) > 1024:
            errors.append(f"{rel}/SKILL.md: description is {len(desc)} chars (max 1024)")
        text = (d / "SKILL.md").read_text(encoding="utf-8")
        for target in LINK_RE.findall(text):
            if "://" in target or target.startswith("mailto:"):
                continue
            if not (d / target).exists():
                errors.append(f"{rel}/SKILL.md: broken link -> {target}")
        for py in d.rglob("*.py"):
            try:
                py_compile.compile(str(py), doraise=True)
            except py_compile.PyCompileError as e:
                errors.append(f"{py.relative_to(ROOT).as_posix()}: {e.msg}")

    check = subprocess.run(
        [sys.executable, str(ROOT / "scripts" / "build_catalog.py"), "--check"],
        capture_output=True, text=True,
    )
    if check.returncode != 0:
        errors.append((check.stdout + check.stderr).strip())

    if errors:
        print("Skill validation FAILED:")
        for e in errors:
            print("  -", e)
        return 1
    print(f"OK: {len(skills)} skill(s) valid: " + ", ".join(f"{s['category']}/{s['name']}" for s in skills))
    return 0


if __name__ == "__main__":
    sys.exit(main())
