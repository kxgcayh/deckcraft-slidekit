#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = ["python-pptx>=1.0.2", "pillow>=11"]
# ///
"""Make a presentation by filling a template's own layouts through DeckCraft.

Usage:
  uv run shared/scripts/generate_deck.py describe <template>              list layouts and what each can hold
  uv run shared/scripts/generate_deck.py build <template> <deck.json>     write output.pptx and preview/ beside deck.json

Exit codes: 0 success, 1 a check found a problem, 2 bad input, 3 DeckCraft is missing or failed.
"""

import argparse
import json
import shutil
import sys
import tempfile
from pathlib import Path

from pptx import Presentation

import deckcraft
from create_template import contact_sheet, image_name, load_font, text_height

TEXT_KINDS = {"title", "ctrTitle", "centerTitle", "subTitle", "subtitle", "body", "obj", "content", "object"}
CHARTS = {"column", "bar", "line", "pie", "doughnut", "area", "stackedColumn"}


class DeckError(Exception):
    pass


def open_template(dc, path):
    dc.tool("open_presentation", path=str(path))
    for _ in dc.tool("inspect_document")["slides"]:
        dc.run("slide.delete", index=0)


def read_layouts(dc):
    """Every layout with its slots: position in inches, and the font a new slide would really use."""
    layouts = {}
    for layout in dc.tool("inspect_document")["layouts"]:
        name = layout["name"]
        if name in layouts:
            continue
        dc.run("slide.new", layout=name)
        slots = deckcraft.slots_of(dc)
        for slot in slots.values():
            dc.run("edit.select", ids=[slot["id"]])
            state = dc.run("format.state")
            slot.update(font=state["font"], size=state["size"], bold=state["bold"])
        layouts[name] = slots
        dc.run("slide.delete", index=0)
    return layouts


def is_text(slot):
    return slot["placeholder"] in TEXT_KINDS


def room(slot):
    """Rough text capacity: (lines, characters per line)."""
    _, _, w, h = slot["box"]
    return max(1, int(h / (slot["size"] * 1.3))), max(1, int(w / (slot["size"] * 0.5)))


def describe(layouts):
    for name, slots in layouts.items():
        print(f"\n{name}")
        for key, slot in slots.items():
            x, y, w, h = (v / 72 for v in slot["box"])
            size = "about {} lines of {} characters at {:g}pt".format(*room(slot), slot["size"]) if is_text(slot) else f"{w:.1f} x {h:.1f} in"
            print(f"  - {key} [{slot['placeholder']}]: {size}")


def check_deck(deck, layouts, folder):
    """Reject content the template cannot hold. Returns nothing; raises DeckError with every fault."""
    faults = []
    if not isinstance(deck.get("slides"), list) or not deck["slides"]:
        raise DeckError("deck.json needs a non-empty 'slides' list")
    for n, slide in enumerate(deck["slides"], 1):
        slots = layouts.get(slide.get("layout"))
        if slots is None:
            faults.append(f"slide {n}: no layout '{slide.get('layout')}' (choose from: {', '.join(layouts)})")
            continue
        content = slide.get("content", {})
        faults += [f"slide {n}: '{k}' is not a placeholder of {slide['layout']} (it has: {', '.join(slots)})" for k in content if k not in slots]
        faults += [f"slide {n}: '{k}' has no content; use null to leave it for the user" for k in slots if k not in content]
        for key, value in content.items():
            if key in slots and value is not None:
                faults += [f"slide {n} / {key}: {f}" for f in value_faults(value, slots[key], folder)]
    if faults:
        raise DeckError("\n".join(faults))


def value_faults(value, slot, folder):
    kind = slot["placeholder"]
    if isinstance(value, str) or (isinstance(value, list) and value and all(isinstance(v, str) for v in value)):
        return [] if is_text(slot) else [f"a {kind} placeholder cannot hold text"]
    if not isinstance(value, dict):
        return ["must be text, a list of text lines, a picture, a chart, a table or null"]
    if "picture" in value:
        return [] if (folder / value["picture"]).is_file() else [f"picture not found: {value['picture']}"]
    if "series" in value:
        faults = [] if value.get("chart", "column") in CHARTS else [f"chart must be one of: {', '.join(sorted(CHARTS))}"]
        count = len(value.get("categories", []))
        return faults + [f"series '{k}' has {len(v)} values for {count} categories" for k, v in value["series"].items() if len(v) != count]
    if "table" in value:
        rows = value["table"]
        return [] if rows and rows[0] and len({len(r) for r in rows}) == 1 else ["table rows must be non-empty and equally long"]
    return ["needs 'picture', 'series' or 'table'"]


def check_fit(deck, layouts):
    """Text that overflows its placeholder, measured with the real font. Returns (problems, unmeasured fonts)."""
    problems, unmeasured = [], set()
    for n, slide in enumerate(deck["slides"], 1):
        for key, value in slide["content"].items():
            if not isinstance(value, (str, list)):
                continue
            slot = layouts[slide["layout"]][key]
            font = load_font(slot["font"], slot["bold"], round(slot["size"] * 10))
            if font is None:
                unmeasured.add(slot["font"])
                continue
            lines = value.split("\n") if isinstance(value, str) else value
            bullets = 0.3 * 72 * (1 + max(len(v) - len(v.lstrip("\t")) for v in lines)) if isinstance(value, list) else 0
            if text_height(lines, font, slot["size"], slot["box"][2] - bullets, 8) > slot["box"][3] + 1:
                problems.append(f"slide {n} / {key}: text does not fit; shorten it or split the slide")
    return problems, unmeasured


def check_output(deck, layouts, path):
    """Every slide must use its layout, with all content inside placeholders."""
    problems = []
    slides = list(Presentation(path).slides)
    if len(slides) != len(deck["slides"]):
        return [f"expected {len(deck['slides'])} slides, found {len(slides)}"]
    for n, (slide, wanted) in enumerate(zip(slides, deck["slides"]), 1):
        if slide.slide_layout.name != wanted["layout"]:
            problems.append(f"slide {n}: uses layout {slide.slide_layout.name}, not {wanted['layout']}")
        problems += [f"slide {n}: '{s.name}' is not in a placeholder" for s in slide.shapes if not s.is_placeholder]
        slots = layouts[wanted["layout"]]
        for s in slide.shapes:
            if s.has_table and s.name in slots and sum(r.height for r in s.table.rows) / 12700 > slots[s.name]["box"][3] + 1:
                problems.append(f"slide {n} / {s.name}: the table is taller than its placeholder; use fewer rows")
        have = "\n".join(s.text_frame.text for s in slide.shapes if s.has_text_frame)
        for key, value in wanted["content"].items():
            for line in [value] if isinstance(value, str) else value if isinstance(value, list) else []:
                if any(part.strip() not in have for part in line.split("\n")):
                    problems.append(f"slide {n} / {key}: text is missing from the file")
    return problems


def build(dc, deck, folder, target):
    for slide in deck["slides"]:
        dc.run("slide.new", layout=slide["layout"])
        slots = deckcraft.slots_of(dc)
        for key, value in slide["content"].items():
            if isinstance(value, dict) and "picture" in value:
                value = {**value, "picture": folder / value["picture"]}
            if value is not None:
                deckcraft.fill(dc, slots[key], value)
    dc.run("design.headerFooter", slideNumber=True, all=True)
    dc.tool("save_presentation", path=str(target))


def finish(path, deck):
    prs = Presentation(path)
    deckcraft.attach_graphics(prs)
    for slide, wanted in zip(prs.slides, deck["slides"]):
        if wanted.get("notes"):
            slide.notes_slide.notes_text_frame.text = wanted["notes"]
    prs.core_properties.title = deck.get("title", "")
    prs.save(path)


def copy_inputs(args, tmp, deck):
    """DeckCraft only sees this temporary folder, so copy in the template and the deck's pictures."""
    template = tmp / f"template{args.template.suffix.lower()}"
    shutil.copy(args.template, template)
    count = 0
    for slide in (deck or {}).get("slides", []):
        for key, value in slide.get("content", {}).items():
            if isinstance(value, dict) and "picture" in value:
                source = args.deck.parent / value["picture"]
                if source.is_file():
                    count += 1
                    copied = tmp / f"picture-{count}{source.suffix.lower()}"
                    shutil.copy(source, copied)
                    slide["content"][key] = {**value, "picture": copied.name}
    return template


def run(args):
    if args.template.suffix.lower() not in (".pptx", ".potx") or not args.template.is_file():
        raise DeckError(f"not a .pptx or .potx file: {args.template}")
    cli = deckcraft.find_cli()
    if not cli:
        raise deckcraft.DeckCraftError("deckcraft-cli was not found (see README)")
    deck = json.loads(args.deck.read_text(encoding="utf-8")) if args.command == "build" else None
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp).resolve()
        template = copy_inputs(args, tmp, deck)
        with deckcraft.Session(cli, tmp) as dc:
            open_template(dc, template)
            layouts = read_layouts(dc)
            if args.command == "describe":
                describe(layouts)
                return 0
            check_deck(deck, layouts, tmp)
            build(dc, deck, tmp, tmp / "output.pptx")
        finish(tmp / "output.pptx", deck)
        fit, unmeasured = check_fit(deck, layouts)
        problems = fit + check_output(deck, layouts, tmp / "output.pptx")
        shots = tmp / "shots"
        shots.mkdir()
        images = deckcraft.render(cli, tmp / "output.pptx", shots)
        folder = args.deck.parent
        output, previews = folder / "output.pptx", folder / "preview"
        if output.exists():
            shutil.copy(output, folder / "output.pptx.bak")
        shutil.copy(tmp / "output.pptx", output)
        shutil.rmtree(previews, ignore_errors=True)
        previews.mkdir()
        kept = []
        for i, (shot, slide) in enumerate(zip(images, deck["slides"], strict=True)):
            kept.append(previews / f"{image_name(i, {'name': slide['layout']})}.png")
            shutil.copy(shot, kept[-1])
        contact_sheet(kept, previews)
    for font in sorted(unmeasured):
        print(f"NOTE font '{font}' is not installed here, so its text fit was not checked")
    for problem in problems:
        print(f"PROBLEM {problem}", file=sys.stderr)
    print(f"{len(deck['slides'])} slides -> {output}\npreviews -> {previews}")
    print("checks passed" if not problems else f"{len(problems)} problem(s)")
    return 1 if problems else 0


def main():
    parser = argparse.ArgumentParser(description="Fill a template's layouts through DeckCraft.")
    commands = parser.add_subparsers(dest="command", required=True)
    for name in ("describe", "build"):
        sub = commands.add_parser(name)
        sub.add_argument("template", type=Path)
        if name == "build":
            sub.add_argument("deck", type=Path)
    args = parser.parse_args()
    try:
        sys.exit(run(args))
    except (DeckError, OSError, ValueError) as e:
        print(f"ERROR {e}", file=sys.stderr)
        sys.exit(2)
    except deckcraft.DeckCraftError as e:
        print(f"ERROR DeckCraft: {e}", file=sys.stderr)
        sys.exit(3)


if __name__ == "__main__":
    main()
