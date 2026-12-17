"""Build and render templates with DeckCraft through its command-line tool (deckcraft-cli)."""

import itertools
import json
import os
import shutil
import subprocess
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

ROOT = Path(__file__).resolve().parents[2]
PT = 72
KINDS = {"body": "text", "subTitle": "text", "obj": "content", "pic": "picture", "chart": "chart", "tbl": "table", "media": "media"}
ALIGN = {"l": "left", "ctr": "center", "r": "right"}
GRAPHIC = "slidekit-graphic-for-"  # temporary name that carries the id of the placeholder to fill
ANCHOR = {"t": "top", "ctr": "middle", "b": "bottom"}


class DeckCraftError(RuntimeError):
    pass


def find_cli():
    """The tool's path, or None. DECKCRAFT_CLI overrides the usual places."""
    if os.environ.get("DECKCRAFT_CLI"):
        return os.environ["DECKCRAFT_CLI"]
    local = sorted((ROOT / ".tools").glob("*/deckcraft-cli"))
    return shutil.which("deckcraft-cli") or (str(local[-1]) if local else None)


class Session:
    """A windowless DeckCraft presentation that can only write inside `folder`."""

    def __init__(self, cli, folder):
        self.ids = itertools.count(1)
        self.process = subprocess.Popen(
            [cli, "mcp", "--automation-read-root", str(folder), "--automation-write-root", str(folder)],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True, encoding="utf-8",
        )
        self._request("initialize", {"protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "deckcraft-slidekit", "version": "1"}})
        self._send({"method": "notifications/initialized"})

    def __enter__(self):
        return self

    def __exit__(self, *_):
        self.process.stdin.close()
        try:
            self.process.wait(10)
        except subprocess.TimeoutExpired:
            self.process.kill()

    def _send(self, message):
        self.process.stdin.write(json.dumps({"jsonrpc": "2.0", **message}) + "\n")
        self.process.stdin.flush()

    def _request(self, method, params):
        number = next(self.ids)
        self._send({"id": number, "method": method, "params": params})
        for line in self.process.stdout:
            reply = json.loads(line)
            if reply.get("id") == number:
                if "error" in reply:
                    raise DeckCraftError(reply["error"].get("message", "unknown error"))
                return reply["result"]
        raise DeckCraftError("DeckCraft stopped unexpectedly")

    def tool(self, name, **arguments):
        result = self._request("tools/call", {"name": name, "arguments": arguments})
        text = "".join(c.get("text", "") for c in result.get("content", []))
        if result.get("isError"):
            raise DeckCraftError(f"{name} {json.dumps(arguments)[:200]}: {text}")
        try:
            return json.loads(text)
        except ValueError:
            return text

    def run(self, command, **params):
        return self.tool("run_command", command=command, params=params)


def rect(s):
    return [round(s[k] * PT, 2) for k in ("x", "y", "w", "h")]


def format_text(dc, h, heading):
    """Format the selected placeholder."""
    indent = {"none": 0, "bullet": 0.3, "number": 0.6}[h.get("bullet", "none")] * PT
    dc.run("format.size", size=h.get("size", 18))
    dc.run("format.bold", on=h.get("bold", False))
    dc.run("format.color", color=h.get("color", "tx1"))
    dc.run("format.font", family="+mj-lt" if heading else "+mn-lt")
    dc.run("format.anchor", anchor=ANCHOR[h.get("anchor", "t")])
    dc.run("format.margins", left=0, top=0, right=0, bottom=0)
    if h.get("bullet") == "number":
        dc.run("format.numbering", on=True, scheme="arabicPeriod")
    else:
        dc.run("format.bullets", on=h.get("bullet") == "bullet")
    dc.run("format.paragraph", align=ALIGN[h.get("align", "l")], indentLeft=indent, indentFirst=-indent,
           spaceBefore=0 if heading else h.get("gap", 8), lineSpacing=1.0)
    dc.run("format.autofit", mode="shrink")


def set_master(dc, master, footers):
    dc.run("view.slideMaster", master=0)
    title, body, date, footer, number = dc.run("edit.selectAll")["ids"]
    dc.run("edit.delete", ids=[date])
    for shape, h in ((title, master["title"]), (body, master["body"]), (footer, footers[0]), (number, footers[1])):
        dc.run("edit.select", ids=[shape])
        x, y, w, height = rect(h)
        dc.run("shape.setBounds", x=x, y=y, w=w, h=height)
        format_text(dc, h, shape == title)
        dc.run("shape.rename", name=h["name"], id=shape)
    dc.run("design.background", color="bg1")


def add_layout(dc, layout, decor):
    dc.run("master.insertLayout", name=layout["name"])
    title = dc.run("edit.selectAll")["ids"][0]
    dc.run("design.background", color=layout.get("background", "bg1"))
    for s in decor:
        if "points" in s:
            dc.run("shape.freeform", points=[[round(x * PT, 2), round(y * PT, 2)] for x, y in s["points"]],
                   closed=s.get("closed", False), smooth=s.get("smooth", False))
        else:
            dc.run("shape.insert", preset=s["shape"], rect=rect(s))
        fill, line = s.get("fill", "none"), s.get("line", "none")
        dc.run("shape.fill", **({"none": True} if fill == "none" else {"color": fill}))
        dc.run("shape.line", **({"none": True} if line == "none" else {"color": line, "width": s.get("width", 1.5), "cap": "round", "join": "round"}))
        for i, value in enumerate(s.get("adj", {}).values()):
            dc.run("shape.adjust", index=i, value=value)
        dc.run("shape.rename", name="Decor")
    for h in layout["placeholders"]:
        is_title = h["type"] in ("title", "ctrTitle")
        if is_title:
            dc.run("edit.select", ids=[title])
            dc.run("arrange.bringToFront")
            x, y, w, height = rect(h)
            dc.run("shape.setBounds", x=x, y=y, w=w, h=height)
        else:
            dc.run("master.insertPlaceholder", kind=KINDS[h["type"]], rect=rect(h))
        dc.run("shape.rename", name=h["name"])
        if h.get("prompt"):
            dc.run("text.set", text=h["prompt"])
        format_text(dc, h, is_title or h.get("font") == "heading")
    dc.run("master.placeholders", footers=bool(layout.get("footer")))


def slots_of(dc):
    """The fillable placeholders of the current slide, by name. A repeated name gets a number: "Text", "Text (2)"."""
    slots = {}
    for shape in dc.tool("inspect_slide")["shapes"]:
        if shape["kind"] != "placeholder" or shape["placeholder"] in ("date", "footer", "slideNumber", "dt", "ftr", "sldNum"):
            continue
        name, n = shape["name"], 1
        while name in slots:
            n += 1
            name = f"{shape['name']} ({n})"
        slots[name] = shape
    return slots


def fill(dc, slot, value):
    """Put text, a picture, a chart or a table into a placeholder of the current slide."""
    x, y, w, h = slot["box"]
    if isinstance(value, dict) and "picture" in value:
        dc.run("edit.select", ids=[slot["id"]])
        shape = dc.run("insert.picture", path=str(value["picture"]))["id"]
        dc.run("shape.altText", text=value.get("alt", ""), decorative=not value.get("alt"), ids=[shape])
    elif isinstance(value, dict) and "series" in value:
        shape = dc.run("insert.chart", type=value.get("chart", "column"), rect=[x, y, w, h], categories=value["categories"],
                       series=[{"name": k, "values": v} for k, v in value["series"].items()])["id"]
        single = len(value["series"]) == 1
        dc.run("chart.options", title=None, legend=None if single else "b", dataLabels=single, gridlines=not single, id=shape)
        dc.run("shape.rename", name=f"{GRAPHIC}{slot['id']}", id=shape)
    elif isinstance(value, dict) and "table" in value:
        rows = value["table"]
        dc.tool("insert_table", rows=len(rows), cols=len(rows[0]), data=[[str(c) for c in row] for row in rows], x=x, y=y, w=w)
        dc.run("shape.setBounds", x=x, y=y, w=w, h=min(h, 36 * len(rows)))  # insert_table centers the table
        dc.run("shape.rename", name=f"{GRAPHIC}{slot['id']}")
    else:
        dc.run("text.set", id=slot["id"], text="\n".join(value) if isinstance(value, list) else value)


def add_sample(dc, layout):
    dc.run("slide.new", layout=layout["name"])
    slots = slots_of(dc)
    for name, value in layout.get("sample", {}).items():
        if name not in slots:
            raise DeckCraftError(f"{layout['name']}: the slide has no '{name}' (found: {', '.join(slots)})")
        slots[name]["name"] = name
        fill(dc, slots[name], value)


def attach_graphics(prs):
    """Turn charts and tables that DeckCraft placed over a placeholder into that placeholder's content."""
    for slide in prs.slides:
        shapes = {s.shape_id: s for s in slide.shapes}
        for graphic in list(slide.shapes):
            if not graphic.name.startswith(GRAPHIC):
                continue
            target = shapes[int(graphic.name[len(GRAPHIC):])]
            graphic.name = target.name
            if graphic.has_table:  # DeckCraft moves a table but keeps its own width
                widths = [c.width for c in graphic.table.columns]
                for column, width in zip(graphic.table.columns, widths):
                    column.width = round(width * target.width / sum(widths))
                graphic.width = target.width
            graphic._element.nvGraphicFramePr.nvPr.insert(0, target.element.ph)
            target.element.getparent().remove(target.element)


def finish(path, spec, footers, levels_xml):
    """Fix what DeckCraft 0.20 leaves: no custom-prompt flags, flat nested levels, a stray date, plain footers, the theme's name."""
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    prs = Presentation(path)
    attach_graphics(prs)
    holders = {l["name"]: {h["name"]: h for h in l["placeholders"] + (footers(l["footer"]) if l.get("footer") else [])} for l in spec["layouts"]}
    for layout in prs.slide_layouts:
        for shape in list(layout.placeholders):
            if shape.element.ph.get("type") == "dt":
                shape.element.getparent().remove(shape.element)
                continue
            h = holders.get(layout.name, {}).get(shape.name)
            if h is None:
                continue
            if h.get("prompt"):
                shape.element.ph.set("hasCustomPrompt", "1")
            styles = shape.element.txBody.find(f"{{{a}}}lstStyle")
            for level in list(styles):
                styles.remove(level)
            styles.extend(etree.fromstring(f'<a:lstStyle xmlns:a="{a}">{levels_xml(h)}</a:lstStyle>'))
    part = prs.slide_master.part.part_related_by(RT.THEME)
    theme = etree.fromstring(part.blob)
    for element in (theme, theme.find(f".//{{{a}}}clrScheme"), theme.find(f".//{{{a}}}fontScheme")):
        element.set("name", spec["name"])
    part._blob = etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)
    props = prs.core_properties
    props.title, props.author, props.last_modified_by = spec["name"], "", ""
    prs.save(path)


def build(cli, spec, pptx, blank, master, footers, decor_of, levels_xml):
    """Write `pptx` with one example slide per layout, and `blank` with no slides."""
    pptx, blank = Path(pptx).resolve(), Path(blank).resolve()
    with Session(cli, pptx.parent) as dc:
        dc.tool("new_presentation", blank=True)
        dc.run("design.colors", colors={k: f"#{v}" for k, v in spec["colors"].items()})
        dc.run("design.fonts", major=spec["fonts"]["heading"], minor=spec["fonts"]["body"])
        original = len(dc.tool("inspect_document")["layouts"])
        set_master(dc, master, footers("accent5"))
        dc.run("view.slideMaster", master=0, layout=original - 1)
        for layout in spec["layouts"]:
            add_layout(dc, layout, decor_of(spec, layout))
        for _ in range(original):
            dc.run("master.deleteLayout", master=0, layout=0)
        dc.run("view.closeMaster")
        dc.tool("save_presentation", path=str(blank))
        for layout in spec["layouts"]:
            add_sample(dc, layout)
        dc.run("design.headerFooter", slideNumber=True, all=True)
        dc.tool("save_presentation", path=str(pptx))
    for path in (pptx, blank):
        finish(path, spec, footers, levels_xml)


def render(cli, pptx, folder):
    """Draw every slide of `pptx` into `folder`; returns the images in slide order."""
    result = subprocess.run([cli, "render", str(pptx), "--all", str(folder)], capture_output=True, text=True, timeout=300)
    if result.returncode:
        raise DeckCraftError(result.stderr.strip() or "render failed")
    return sorted(Path(folder).glob("slide-*.png"))
