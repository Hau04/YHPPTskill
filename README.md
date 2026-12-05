# YHPPTskill

A collection of **PowerPoint skills for AI agents**: each skill teaches an agent how to build one kind of animated slide deck (Morph, 3D, ...) as a real, ready-to-present `.pptx`. Native PowerPoint effects only - no videos or add-ins.

Skills follow the [Agent Skills](https://agentskills.io) format: a folder with a `SKILL.md` (instructions + metadata) plus scripts, references and assets the agent loads when needed.

## Skill catalog

| Skill | Effect | Preview |
|---|---|---|
| [ppt-3d-popout](skills/ppt-3d-popout) | A PowerPoint-window stage tilts back in 3D while characters pop out one per slide, with Morph transitions and info cards. 2–4 characters, custom PNGs or generated robots. | ![3D pop-out preview](skills/ppt-3d-popout/assets/preview.png) |

## Use the skills

### Claude Code

```text
/plugin marketplace add Hau04/YHPPTskill
/plugin install ppt-animation-skills@yhpptskill
```

Then just ask, e.g. *"Make a 3D pop-out PPT introducing my 3 team members"*.

Or copy a skill folder by hand into `~/.claude/skills/` (personal) or `.claude/skills/` (one project).

### Claude.ai

Zip a skill folder (e.g. `skills/ppt-3d-popout`) and upload it under **Settings → Capabilities → Skills**.

### Other agents / chat AIs

Any agent that supports Agent Skills can load a folder from `skills/`. For chat tools without skill support (Gemini, ChatGPT, ...), attach the skill's `SKILL.md` and its `scripts/` file and ask it to follow the instructions.

### Run a generator yourself

```bash
pip install -r skills/ppt-3d-popout/scripts/requirements.txt
python skills/ppt-3d-popout/scripts/generate_3d_popout_pptx.py --output out/demo.pptx
python skills/ppt-3d-popout/scripts/generate_3d_popout_pptx.py --config my_deck.json --output out/my_deck.pptx
```

Open the result in PowerPoint 2019 / Microsoft 365 or WPS and press **F5** - Morph animations only play in Slide Show.

## Repository layout

```text
skills/
  <skill-name>/
    SKILL.md          instructions + frontmatter (name, description)
    scripts/          generator script + requirements.txt
    references/       how the effect works (XML, manual PowerPoint steps)
    assets/           example config, preview image
template/SKILL.md     starting point for a new skill
scripts/validate_skills.py   layout checker (also run by CI)
.claude-plugin/marketplace.json   Claude Code plugin marketplace
```

## Add a new animation skill

1. Copy `template/` to `skills/<new-name>/` (lowercase-hyphen name, same as `name:` in the frontmatter).
2. Write the generator in `scripts/`, an example config in `assets/`, and explain the technique in `references/`.
3. Add `"./skills/<new-name>"` to `.claude-plugin/marketplace.json` and a row to the catalog above.
4. Run `python scripts/validate_skills.py`. CI runs it on every push, together with a sample-deck build.

Tips for good PPT skills:
- Prefer **native** PowerPoint features (Morph, 3-D Rotation, animations) so users can still edit the deck.
- Name objects that must animate across slides with a `!!` prefix (Morph matching).
- Always open the output once in PowerPoint (or check the XML) - invalid OOXML gives a "repair" prompt.
