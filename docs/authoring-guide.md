# Authoring guide for PPT skills

Conventions for every skill in this repository, whatever its category.

## Where it goes

| Category | Put a skill here when it mainly... |
|---|---|
| `animation` | moves things: Morph, transitions, entrance/exit/motion-path animations, 3D effects |
| `design` | changes the look: themes, colours, fonts, slide masters, brand kits, templates |
| `layout` | arranges content: grids, timelines, process/cycle diagrams, comparisons, infographics |
| `charts-data` | turns data into slides: native charts, tables, dashboards, CSV/Excel to deck |
| `content` | decides what the slides say: outlines, document to deck, speaker notes, lesson/pitch structures |
| `media` | handles images, icons, video, audio and backgrounds |
| `tools` | works on existing decks: edit, merge, split, convert, export, check quality/accessibility |

If a skill fits two categories, choose the one that matches what a user would ask for. A new category means a new entry in `skills/categories.json` (id = folder name).

## Naming

- Folder name = frontmatter `name`: lowercase, digits and hyphens, max 64 characters, unique in the repo.
- Start with `ppt-` and say what it does: `ppt-3d-popout`, `ppt-timeline-layout`, `ppt-csv-to-charts`, `ppt-speaker-notes`.

## SKILL.md

- `description` (max 1024 characters) is what the agent uses to decide when to use the skill. Say **what it builds** and **when to use it**, using the words a user would type ("3D pop-out", "timeline slide", "make my notes into slides").
- Keep the body short and practical. Include requirements, then a step-by-step workflow (collect input → run → check → deliver), a config/options table, and limits.
- Move long material (XML details, manual PowerPoint steps, design rules) into `references/` and link it. The agent only reads it when it needs it.
- Use relative links (`scripts/...`, `references/...`). The validator checks that they exist.

## Scripts

- Use Python 3.9+, and pin dependencies in `scripts/requirements.txt`. Avoid heavy or uncommon dependencies.
- Use a CLI with `--config <json>` and `--output <file.pptx>`, and include a demo mode that runs with no config. Resolve paths relative to the config file.
- Validate input with a clear error message, and exit non-zero on failure.
- Don't use the network at run time, and don't write outside the output path or a temp folder.
- Make it headless (e.g. `matplotlib.use("Agg")`) so it runs in CI and in agent sandboxes.

## PowerPoint output rules

- Prefer **native** features (Morph, 3-D Rotation, animations, real charts and tables, slide masters) so the user can keep editing the deck.
- Name objects that must animate across slides with a `!!` prefix (Morph matching).
- Write valid OOXML. Invalid markup triggers PowerPoint's "repair" prompt. Common traps:
  - Attributes that should be child elements, e.g. `<a:spcBef><a:spcPts val="400"/></a:spcBef>`.
  - Unescaped `&` `<` `>` in text.
  - Image bytes that don't match the declared type.
- Use 16:9 (12192000 × 6858000 EMU) unless the skill says otherwise.
- Text may be in any language. Use fonts that exist on Windows/Office, with a CJK fallback where text is drawn into images.

## Tests and previews

- `tests/smoke_test.py` must build at least one deck in a temp folder and check it. At a minimum: a valid zip, XML that parses, the expected slide count, and the skill's key feature (e.g. a Morph transition) present. CI runs it with the skill folder as the working directory.
- Before publishing, open the output once in real PowerPoint: no repair prompt, and the slides look right.
- Previews appear in the catalog. Best: `assets/preview/` with one image per slide, named in order (`1-cover.jpg`, `2-flat-window.jpg`, ...; the name becomes the caption, about 960×540 JPG each). Or a single `assets/preview.png`. Export slides from PowerPoint rather than drawing a mock-up.

## Before you push

```bash
python scripts/build_catalog.py
python scripts/validate_skills.py
python scripts/install_requirements.py && python scripts/run_skill_tests.py
```
