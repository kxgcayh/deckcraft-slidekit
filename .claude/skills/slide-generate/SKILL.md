---
name: slide-generate
description: Generate a complete, editable PowerPoint presentation by filling the layouts and placeholders of a .pptx or .potx template through DeckCraft.
triggers:
  - generate presentation
  - create presentation
  - generate slides
  - make presentation
  - create slides from template
  - /slide-generate
compatibility: Requires uv and deckcraft-cli (see README). Falls back to shared/docs/freeform-generation.md, which needs Node.js 18+.
metadata:
  author: slide-deck-utils
  version: 1.0.0
---

# Skill: slide-generate

Fill a template's own layouts through DeckCraft, so every title, text, picture, chart and table stays an editable placeholder that follows the template.

## Workflow

1. **Gather the input:** the topic, the template and, optionally, the slide count (default 8-10). The template is any `.pptx` or `.potx`: a path, a ready-made one in `templates/`, one made by `template-create` in `slide-workspace/designs/`, or `original.pptx` in an analyzed template's folder. It does not need `slide-analyze`.
2. **List its layouts:** `uv run shared/scripts/generate_deck.py describe "{template}"`
   - Exit code 3 (DeckCraft missing or failed), or no layouts with usable placeholders: tell the user, then follow `shared/docs/freeform-generation.md` instead.
3. **Create the folder** `slide-workspace/presentations/{topic-slug}-{YYYYMMDD-HHmmss}/`.
4. **Write `outline.md`** in it, following `shared/prompts/outline-rules.md`. The listed layouts take the place of the guideline's Layout Patterns.
5. **Write `deck.json`** beside it, following `shared/prompts/deck-rules.md`.
6. **Build:** `uv run shared/scripts/generate_deck.py build "{template}" "{folder}/deck.json"`
7. **Fix every `ERROR` and `PROBLEM`** in `deck.json` and rebuild.
8. **Look at every image** in `{folder}/preview/`, starting with `all-layouts.png`. Fix crowded, empty or unclear slides and rebuild.
9. **Report** the path of `output.pptx`, the slide count, the template, any example data, and placeholders left for the user. Save the template's path in `{folder}/template.txt` so `slide-edit` can rebuild.
