---
name: ppt-your-effect-name
description: One or two sentences - what PowerPoint effect/deck this skill builds AND when the agent should use it (the words a user would say, e.g. "zoom transition", "typewriter text", "Morph timeline").
---

# Your Effect Name

What the finished deck looks like, in 2-3 lines. Which PowerPoint features it relies on (Morph, 3-D Rotation, animations, ...).

## Requirements

- Tools/packages the script needs (`pip install -r scripts/requirements.txt`).
- Which apps play it correctly (PowerPoint 2019 / 365, WPS, ...).

## Workflow

1. Collect inputs from the user (list them; give defaults for "freestyle").
2. Write the config (`assets/example_config.json` shows the format).
3. Run `python scripts/<generator>.py --config ... --output ...`.
4. Check the output (slide count, opens without repair prompt).
5. Deliver the .pptx and tell the user how to play/edit it (F5, Change Picture, ...).

## Config reference

| Key | Type | Default | Notes |
|---|---|---|---|

## Limits

- What it cannot do.

<!--
Folder layout:
  skills/<name>/SKILL.md          this file (name must equal the folder name)
  skills/<name>/scripts/          generator + requirements.txt
  skills/<name>/references/       how the effect works (XML, manual steps) - loaded only when needed
  skills/<name>/assets/           example config, preview images
Then add "./skills/<name>" to .claude-plugin/marketplace.json and a row to the README catalog,
and run: python scripts/validate_skills.py
-->
