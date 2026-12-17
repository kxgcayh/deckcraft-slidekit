---
description: Create an original, reusable PowerPoint template (.pptx and .potx) with a theme, slide layouts and editable placeholders from a written brief or mood images.
handoffs:
  - label: Generate Presentation
    agent: slide-generate
    prompt: Generate a presentation with the template I just created
---

# Skill: template-create

## Workflow

1. **Read the brief.** Settle the audience, the mood and which layouts are needed. Ask only if the purpose is unclear.
2. **Read the rules** in `shared/prompts/template-rules.md` and the format in `shared/docs/template-spec.md`.
3. **Write `specs/{name}.json`**, using `specs/classroom.json` as a structural example.
4. **Build:** `uv run shared/scripts/create_template.py specs/{name}.json`. DeckCraft builds and renders it by default. If the output says it was built with Python, tell the user DeckCraft was not used and why.
5. **Fix every `PROBLEM` line** and rebuild.
6. **Look at every image** in `slide-workspace/designs/{name}/preview/`, starting with `all-layouts.png`. The checks do not judge balance, empty space or taste. Correct the spec until it looks right.
7. **Hand over** the `.pptx` (one example slide per layout) and the `.potx` (blank). Say which checks ran.

To make presentations from the result, run `slide-generate` with `slide-workspace/designs/{name}/{name}.potx`.
