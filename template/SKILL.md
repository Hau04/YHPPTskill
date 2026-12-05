---
name: ppt-your-skill-name
description: What this skill builds or does to a PowerPoint deck AND when the agent should use it - include the words a user would say (e.g. "timeline slide", "turn my notes into slides", "brand colours").
---

# Your Skill Name

What the result looks like, in 2-3 lines, and which PowerPoint features it relies on.

## Requirements

- Packages: `pip install -r scripts/requirements.txt`
- Apps that show it correctly (PowerPoint 2019 / Microsoft 365, WPS, ...).

## Workflow

1. Collect inputs from the user (list them; give defaults for "freestyle").
2. Write the config (format: `assets/example_config.json`).
3. Run `python scripts/<script>.py --config <config.json> --output <file.pptx>`.
4. Check the output (slide count, opens without a repair prompt).
5. Deliver the .pptx and tell the user how to view/edit it.

## Options

| Key | Type | Default | Notes |
|---|---|---|---|

## Limits

- What it cannot do.

<!--
Folder: skills/<category>/<skill-name>/   (name above must equal the folder name)
  scripts/            script(s) + requirements.txt
  references/         longer docs, loaded only when needed
  assets/             example_config.json, preview/ (slide images), templates
  tests/smoke_test.py builds a deck in a temp folder and checks it (exit 0 = pass)
Then run: python scripts/build_catalog.py && python scripts/validate_skills.py
See docs/authoring-guide.md
-->
