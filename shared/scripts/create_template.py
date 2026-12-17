#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = ["python-pptx>=1.0.2", "pillow>=11"]
# ///
"""Build a PowerPoint template (.pptx and .potx) from a JSON design spec.

Usage: uv run shared/scripts/create_template.py <spec.json> [--out DIR] [--no-preview] [--engine deckcraft|python]

DeckCraft builds and renders the template. Without its command-line tool, a Python builder takes over.
"""

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from copy import deepcopy
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.parts.slide import SlideLayoutPart

import deckcraft

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
PML = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = f'xmlns:a="{A}" xmlns:p="{PML}" xmlns:r="{R}"'
W, H = 13.333, 7.5
THEME_KEYS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]
ALIASES = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
TITLES = {"title", "ctrTitle"}
TEXTLESS = {"pic", "chart", "tbl", "media"}
INDENT = 0.3
FONT_DIRS = ["/System/Library/Fonts/Supplemental", "/Library/Fonts", "C:/Windows/Fonts", "/usr/share/fonts/truetype/msttcorefonts"]


class SpecError(Exception):
    pass


DRAWINGS = json.loads((Path(__file__).resolve().parents[1] / "drawings.json").read_text(encoding="utf-8"))


def emu(inches):
    return round(inches * 914400)


def check_spec(spec):
    """Reject specs that could not produce a valid file."""
    missing = [k for k in THEME_KEYS if not re.fullmatch(r"[0-9A-Fa-f]{6}", spec.get("colors", {}).get(k, ""))]
    if missing:
        raise SpecError(f"colors must be 6-digit hex without '#': {', '.join(missing)}")
    for key in ("heading", "body"):
        if not spec.get("fonts", {}).get(key):
            raise SpecError(f"fonts.{key} is missing")
    if not spec.get("layouts"):
        raise SpecError("layouts is empty")
    known = set(THEME_KEYS) | set(ALIASES)
    names = set()
    for layout in spec["layouts"]:
        where = layout.get("name", "unnamed layout")
        if where in names:
            raise SpecError(f"duplicate layout name: {where}")
        names.add(where)
        holders = [h["name"] for h in layout["placeholders"]]
        if len(set(holders)) != len(holders):
            raise SpecError(f"{where}: duplicate placeholder names")
        stray = set(layout.get("sample", {})) - set(holders)
        if stray:
            raise SpecError(f"{where}: sample names no placeholder: {', '.join(sorted(stray))}")
        for ref in layout.get("decor", []):
            if ref not in spec.get("decor", {}):
                raise SpecError(f"{where}: unknown decor set: {ref}")
        used = [layout.get("background", "bg1")]
        used += [h.get("color", "tx1") for h in layout["placeholders"]]
        for s in items_of(spec, layout):
            if s["shape"] == "drawing" and s["name"] not in DRAWINGS:
                raise SpecError(f"{where}: unknown drawing '{s['name']}' (choose from: {', '.join(DRAWINGS)})")
        used += [s[k] for s in decor_of(spec, layout) for k in ("fill", "line") if s.get(k, "none") != "none"]
        for color in used:
            if color not in known:
                raise SpecError(f"{where}: '{color}' is not a theme color")


def items_of(spec, layout):
    return [s for ref in layout.get("decor", []) for s in spec["decor"][ref]] + layout.get("shapes", [])


def place(drawing, part):
    """One part of a library drawing, scaled and moved to where the drawing sits on the slide."""
    source = DRAWINGS[drawing["name"]]
    scale = drawing["w"] / source["size"][0]
    flip = drawing.get("flip", False)
    roles = {"main": drawing.get("main", "accent2"), "ink": drawing.get("ink", "tx1"), "paper": drawing.get("paper", "bg1")}
    s = {"line": "ink", "width": 1.5, **part}
    for key in ("fill", "line"):
        s[key] = roles.get(s.get(key, "none"), s.get(key, "none"))

    def across(x, w=0):
        return round(drawing["x"] + scale * (source["size"][0] - x - w if flip else x), 4)

    if "points" in part:
        s["points"] = [[across(x), round(drawing["y"] + scale * y, 4)] for x, y in part["points"]]
        return s
    return {**s, "x": across(part["x"], part["w"]), "y": round(drawing["y"] + scale * part["y"], 4),
            "w": round(part["w"] * scale, 4), "h": round(part["h"] * scale, 4)}


def with_bounds(s):
    """A path's box, taken from its points."""
    if "points" not in s:
        return s
    xs, ys = [p[0] for p in s["points"]], [p[1] for p in s["points"]]
    return {**s, "x": min(xs), "y": min(ys), "w": max(xs) - min(xs), "h": max(ys) - min(ys)}


def decor_of(spec, layout):
    """Decorative shapes of a layout, back to front, with drawings and pencils expanded."""
    result = []
    for s in items_of(spec, layout):
        if s["shape"] == "drawing":
            result += [with_bounds(place(s, part)) for part in DRAWINGS[s["name"]]["parts"]]
            continue
        s = with_bounds(s)
        if s["shape"] != "pencil":
            result.append(s)
            continue
        x, y, w = s["x"], s["y"], s["w"]
        tip = w * 1.1
        result += [
            {"shape": "rect", "x": x, "y": y + tip, "w": w, "h": round(H - y - tip, 3), "fill": s["fill"]},
            {"shape": "triangle", "x": x, "y": y, "w": w, "h": tip, "fill": s.get("wood", "accent6")},
            {"shape": "triangle", "x": x + w / 3, "y": y, "w": w / 3, "h": tip / 3, "fill": s["fill"]},
        ]
    return result


# ---------- XML ----------

def xfrm(s):
    return f'<a:xfrm><a:off x="{emu(s["x"])}" y="{emu(s["y"])}"/><a:ext cx="{emu(s["w"])}" cy="{emu(s["h"])}"/></a:xfrm>'


def path_xml(s):
    """Custom geometry through the path's points; a smooth path uses Catmull-Rom curves."""
    pts = [(emu(x - s["x"]), emu(y - s["y"])) for x, y in s["points"]]
    closed, n = s.get("closed", False), len(pts)
    at = (lambda i: pts[i % n]) if closed else (lambda i: pts[min(max(i, 0), n - 1)])
    steps = ""
    for i in range(n if closed else n - 1):
        a, b, c, d = at(i - 1), at(i), at(i + 1), at(i + 2)
        if s.get("smooth"):
            curve = [(b[0] + (c[0] - a[0]) // 6, b[1] + (c[1] - a[1]) // 6), (c[0] - (d[0] - b[0]) // 6, c[1] - (d[1] - b[1]) // 6), c]
            steps += "<a:cubicBezTo>" + "".join(f'<a:pt x="{x}" y="{y}"/>' for x, y in curve) + "</a:cubicBezTo>"
        else:
            steps += f'<a:lnTo><a:pt x="{c[0]}" y="{c[1]}"/></a:lnTo>'
    fill = "" if closed else ' fill="none"'
    return (
        f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>'
        f'<a:path w="{max(1, emu(s["w"]))}" h="{max(1, emu(s["h"]))}"{fill}><a:moveTo><a:pt x="{pts[0][0]}" y="{pts[0][1]}"/></a:moveTo>'
        f'{steps}{"<a:close/>" if closed else ""}</a:path></a:pathLst></a:custGeom>'
    )


def paint_xml(s):
    def solid(color):
        return f'<a:solidFill><a:schemeClr val="{color}"/></a:solidFill>' if color != "none" else "<a:noFill/>"
    return f'{solid(s.get("fill", "none"))}<a:ln w="{round(s.get("width", 1.5) * 12700)}" cap="rnd">{solid(s.get("line", "none"))}<a:round/></a:ln>'


def shape_xml(s, sid):
    adj = "".join(f'<a:gd name="{k}" fmla="val {v}"/>' for k, v in s.get("adj", {}).items())
    geometry = path_xml(s) if "points" in s else f'<a:prstGeom prst="{s["shape"]}"><a:avLst>{adj}</a:avLst></a:prstGeom>'
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="Decor {sid}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
        f'<p:spPr>{xfrm(s)}{geometry}{paint_xml(s)}</p:spPr></p:sp>'
    )


def bullet_xml(kind):
    return {
        "bullet": '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>',
        "number": '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>',
        "none": "<a:buNone/>",
    }[kind]


def levels_xml(h):
    """Formatting for all five outline levels, so indented text keeps the placeholder's color."""
    size, kind = h.get("size", 18), h.get("bullet", "none")
    font = "+mj-lt" if h.get("font") == "heading" or h["type"] in TITLES else "+mn-lt"
    out = ""
    for level in range(5):
        step = INDENT if kind != "number" else INDENT * 2
        marker = kind if level == 0 else "bullet"
        left = emu(step * (level + (kind != "none")))
        hang = 0 if marker == "none" else -emu(step)
        pts = max(12, size - 2 * level) if level else size
        before = "" if h["type"] in TITLES else f'<a:spcBef><a:spcPts val="{h.get("gap", 8) * 100}"/></a:spcBef>'
        out += (
            f'<a:lvl{level + 1}pPr marL="{left}" indent="{hang}" algn="{h.get("align", "l")}">{before}{bullet_xml(marker)}'
            f'<a:defRPr sz="{round(pts * 100)}" b="{int(h.get("bold", False))}"><a:solidFill><a:schemeClr val="{h.get("color", "tx1")}"/></a:solidFill>'
            f'<a:latin typeface="{font}"/></a:defRPr></a:lvl{level + 1}pPr>'
        )
    return out


def placeholder_xml(h, sid, idx):
    kind = "" if h["type"] == "obj" else f' type="{h["type"]}"'
    index = "" if h["type"] in TITLES else f' idx="{idx}"'
    if h["type"] == "sldNum":
        text = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld>'
    else:
        text = f'<a:r><a:rPr lang="en-US"/><a:t>{escape(h.get("prompt", ""))}</a:t></a:r>' if h.get("prompt") else ""
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name={quoteattr(h["name"])}/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        f'<p:nvPr><p:ph{kind}{index}{" hasCustomPrompt=" + chr(34) + "1" + chr(34) if h.get("prompt") else ""}/></p:nvPr></p:nvSpPr>'
        f'<p:spPr>{xfrm(h)}</p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="{h.get("anchor", "t")}"><a:normAutofit/></a:bodyPr>'
        f'<a:lstStyle>{levels_xml(h)}</a:lstStyle><a:p>{text}<a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
    )


def footers(color):
    common = {"y": 6.87, "h": 0.3, "size": 10, "anchor": "ctr", "color": color}
    return [
        {"type": "ftr", "name": "Footer", "x": 1.1, "w": 7.0, **common},
        {"type": "sldNum", "name": "Slide number", "x": 11.6, "w": 1.0, "align": "r", **common},
    ]


def tree_xml(shapes):
    return (
        '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
        + "".join(shapes) + "</p:spTree>"
    )


def bg_xml(color):
    return f'<p:bg><p:bgPr><a:solidFill><a:schemeClr val="{color}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'


def layout_xml(spec, layout):
    decor = decor_of(spec, layout)
    holders = list(layout["placeholders"])
    if layout.get("footer"):
        holders += footers(layout["footer"])
    shapes = [shape_xml(s, i) for i, s in enumerate(decor, 2)]
    reserved = {"ftr": 11, "sldNum": 12}
    nxt = 13
    for i, h in enumerate(holders, 2 + len(decor)):
        idx = reserved.get(h["type"])
        if idx is None:
            idx, nxt = nxt, nxt + 1
        shapes.append(placeholder_xml(h, i, idx))
    kind = f' type="{layout["type"]}"' if layout.get("type") else ' userDrawn="1"'
    return (
        f'<p:sldLayout {NS}{kind} preserve="1"><p:cSld name={quoteattr(layout["name"])}>{bg_xml(layout.get("background", "bg1"))}'
        f'{tree_xml(shapes)}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
    )


def theme_blob(blob, spec):
    root = etree.fromstring(blob)
    name = spec["name"]
    root.set("name", name)
    elements = root.find(f"{{{A}}}themeElements")
    colors = "".join(f'<a:{k}><a:srgbClr val="{spec["colors"][k].upper()}"/></a:{k}>' for k in THEME_KEYS)
    fonts = "".join(
        f'<a:{tag}><a:latin typeface={quoteattr(spec["fonts"][key])}/><a:ea typeface=""/><a:cs typeface=""/></a:{tag}>'
        for tag, key in (("majorFont", "heading"), ("minorFont", "body"))
    )
    solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    lines = "".join(f'<a:ln w="{w}">{solid}<a:prstDash val="solid"/></a:ln>' for w in (6350, 12700, 19050))
    effects = "<a:effectStyle><a:effectLst/></a:effectStyle>" * 3
    new = etree.fromstring(
        f'<a:themeElements xmlns:a="{A}"><a:clrScheme name={quoteattr(name)}>{colors}</a:clrScheme>'
        f'<a:fontScheme name={quoteattr(name)}>{fonts}</a:fontScheme>'
        f'<a:fmtScheme name="Flat"><a:fillStyleLst>{solid * 3}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst>'
        f'<a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{solid * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements>'
    )
    root.replace(elements, new)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


MASTER = {
    "title": {"type": "title", "name": "Title", "x": 1.1, "y": 0.5, "w": 11.5, "h": 1.1, "size": 34, "anchor": "b", "color": "tx2", "prompt": "Click to add a title"},
    "body": {"type": "body", "name": "Text", "x": 1.1, "y": 2.0, "w": 11.5, "h": 4.5, "size": 18, "bullet": "bullet", "prompt": "Click to add text"},
}


def set_master(master, spec):
    title, body = MASTER["title"], MASTER["body"]
    shapes = [placeholder_xml(h, i, i) for i, h in enumerate([title, body, *footers("accent5")], 2)]
    c_sld = master._element.find(f"{{{PML}}}cSld")
    c_sld.getparent().replace(c_sld, parse_xml(f'<p:cSld {NS}>{bg_xml("bg1")}{tree_xml(shapes).replace(" hasCustomPrompt=" + chr(34) + "1" + chr(34), "")}</p:cSld>'))
    styles = master._element.find(f"{{{PML}}}txStyles")
    other = styles.find(f"{{{PML}}}otherStyle")
    new = parse_xml(f"<p:txStyles {NS}><p:titleStyle>{levels_xml(title)}</p:titleStyle><p:bodyStyle>{levels_xml(body)}</p:bodyStyle></p:txStyles>")
    new.append(deepcopy(other))
    styles.getparent().replace(styles, new)


def set_layouts(prs, master, spec):
    for layout in list(master.slide_layouts):
        master.slide_layouts.remove(layout)
    id_list = master._element.find(f"{{{PML}}}sldLayoutIdLst")
    for n, layout in enumerate(spec["layouts"], 1):
        part = SlideLayoutPart.load(
            PackURI(f"/ppt/slideLayouts/slideLayout{n}.xml"), CT.PML_SLIDE_LAYOUT, prs.part.package, layout_xml(spec, layout).encode()
        )
        part.relate_to(master.part, RT.SLIDE_MASTER)
        entry = etree.SubElement(id_list, f"{{{PML}}}sldLayoutId")
        entry.set("id", str(2147483648 + n))
        entry.set(f"{{{R}}}id", master.part.relate_to(part, RT.SLIDE_LAYOUT))


# ---------- sample slides ----------

def add_sample(prs, index, layout):
    source = prs.slide_layouts[index]
    slide = prs.slides.add_slide(source)
    by_idx = {p.placeholder_format.idx: p.name for p in source.placeholders}
    for shape in list(slide.placeholders):
        name = by_idx[shape.placeholder_format.idx]
        shape.name = name
        value = layout.get("sample", {}).get(name)
        if isinstance(value, dict) and "table" in value:
            rows = value["table"]
            table = shape.insert_table(len(rows), len(rows[0])).table
            for r, row in enumerate(rows):
                for c, text in enumerate(row):
                    table.cell(r, c).text = text
        elif isinstance(value, dict):
            data = CategoryChartData()
            data.categories = value["categories"]
            for series, numbers in value["series"].items():
                data.add_series(series, numbers)
            style_chart(shape.insert_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, data).chart)
        elif value is not None:
            lines = value if isinstance(value, list) else [value]
            shape.text_frame.text = lines[0]
            for line in lines[1:]:
                shape.text_frame.add_paragraph().text = line
    for p in source.placeholders:
        if p.element.ph.get("type") == "sldNum":
            copy = deepcopy(p.element)
            copy.nvSpPr.cNvPr.set("id", str(max(s.shape_id for s in slide.shapes) + 1))
            ph = copy.ph
            ph.attrib.pop("hasCustomPrompt", None)
            copy.txBody.find(f"{{{A}}}lstStyle").clear()
            copy.txBody.find(f".//{{{A}}}t").text = str(len(prs.slides))
            slide.shapes._spTree.append(copy)


def style_chart(chart):
    from pptx.enum.dml import MSO_THEME_COLOR
    from pptx.util import Pt

    chart.has_title = False
    chart.has_legend = len(list(chart.series)) > 1
    chart.font.size = Pt(12)
    chart.font.color.theme_color = MSO_THEME_COLOR.TEXT_1
    plot = chart.plots[0]
    plot.gap_width = 70
    plot.has_data_labels = True
    plot.data_labels.font.size = Pt(12)
    plot.data_labels.show_value = True
    chart.value_axis.visible = False
    chart.value_axis.has_major_gridlines = False
    chart.category_axis.format.line.color.theme_color = MSO_THEME_COLOR.ACCENT_5
    for series, color in zip(chart.series, (MSO_THEME_COLOR.ACCENT_1, MSO_THEME_COLOR.ACCENT_2, MSO_THEME_COLOR.ACCENT_3)):
        series.format.fill.solid()
        series.format.fill.fore_color.theme_color = color


def build(spec, path, samples=None):
    """Write a .pptx. `samples` lists the layout indexes to add as filled slides (default: all)."""
    check_spec(spec)
    prs = Presentation()
    prs.slide_width, prs.slide_height = emu(W), emu(H)
    master = prs.slide_master
    set_master(master, spec)
    set_layouts(prs, master, spec)
    theme = master.part.part_related_by(RT.THEME)
    theme._blob = theme_blob(theme.blob, spec)
    props = prs.core_properties
    props.title, props.author, props.last_modified_by = spec["name"], "", ""
    for i in range(len(spec["layouts"])) if samples is None else samples:
        add_sample(prs, i, spec["layouts"][i])
    prs.save(path)


def to_potx(pptx, potx):
    """A .potx is the same package with a different main content type."""
    with zipfile.ZipFile(pptx) as src, zipfile.ZipFile(potx, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"presentationml.presentation.main+xml", b"presentationml.template.main+xml")
            dst.writestr(item, data)


# ---------- checks ----------

def luminance(hexa):
    parts = [int(hexa[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    r, g, b = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in parts]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a, b):
    hi, lo = sorted((luminance(a), luminance(b)), reverse=True)
    return (hi + 0.05) / (lo + 0.05)


def intersects(a, b, slack=0.01):
    return (a["x"] + slack < b["x"] + b["w"] and b["x"] + slack < a["x"] + a["w"]
            and a["y"] + slack < b["y"] + b["h"] and b["y"] + slack < a["y"] + a["h"])


def contains(outer, inner, slack=0.01):
    return (outer["x"] <= inner["x"] + slack and outer["y"] <= inner["y"] + slack
            and outer["x"] + outer["w"] >= inner["x"] + inner["w"] - slack
            and outer["y"] + outer["h"] >= inner["y"] + inner["h"] - slack)


def load_font(family, bold, size):
    for folder in FONT_DIRS:
        for name in ([f"{family} Bold.ttf"] if bold else []) + [f"{family}.ttf"]:
            path = Path(folder) / name
            if path.exists():
                return ImageFont.truetype(str(path), size)
    return None


def text_height(lines, font, size, width, gap):
    """Height in points of wrapped paragraphs, measured with the real font at 10x scale."""
    total = 0
    for n, line in enumerate(lines):
        rows, current = 1, ""
        for word in line.split():
            trial = f"{current} {word}".strip()
            if current and font.getlength(trial) / 10 > width:
                rows, current = rows + 1, word
            else:
                current = trial
            if font.getlength(word) / 10 > width:
                return float("inf")
        total += rows * size * 1.2 + (gap if n else 0)
    return total


def check_layouts(spec):
    """Design problems in the spec, as a list of sentences."""
    problems, unknown_fonts = [], set()
    rgb = {**spec["colors"], **{alias: spec["colors"][key] for alias, key in ALIASES.items()}}
    slide = {"x": 0, "y": 0, "w": W, "h": H}
    for layout in spec["layouts"]:
        where, decor = layout["name"], decor_of(spec, layout)
        holders = layout["placeholders"] + (footers(layout["footer"]) if layout.get("footer") else [])
        if not any(h["type"] in TITLES for h in holders):
            problems.append(f"{where}: no title placeholder")
        for s in decor:
            if not contains(slide, s):
                problems.append(f"{where}: a {s['shape']} runs off the slide")
        for i, h in enumerate(holders):
            label = f"{where} / {h['name']}"
            if not contains(slide, h):
                problems.append(f"{label}: runs off the slide")
            for other in holders[i + 1:]:
                if intersects(h, other):
                    problems.append(f"{label}: overlaps {other['name']}")
            behind = layout.get("background", "bg1")
            for s in decor:
                if contains(s, h) and s.get("fill", "none") != "none" and "points" not in s:
                    behind = s["fill"]
                elif intersects(s, h):
                    problems.append(f"{label}: partly covers a decorative {s['shape']}")
            size = h.get("size", 18)
            ratio, need = contrast(rgb[h.get("color", "tx1")], rgb[behind]), 3 if size >= 24 else 4.5
            if ratio < need:
                problems.append(f"{label}: contrast {ratio:.1f} is below {need}")
            if h["type"] in TEXTLESS:
                continue
            family = spec["fonts"]["heading" if h.get("font") == "heading" or h["type"] in TITLES else "body"]
            font = load_font(family, h.get("bold", False), round(size * 10))
            if font is None:
                unknown_fonts.add(family)
                continue
            indent = {"none": 0, "bullet": INDENT, "number": INDENT * 2}[h.get("bullet", "none")]
            for source, value in (("prompt", h.get("prompt")), ("sample", layout.get("sample", {}).get(h["name"]))):
                if not value:
                    continue
                lines = value if isinstance(value, list) else [value]
                tall = text_height(lines, font, size, (h["w"] - indent) * 72, h.get("gap", 8))
                if tall > h["h"] * 72 + 1:
                    problems.append(f"{label}: {source} text does not fit")
    problems += [f"font '{f}' is not installed here, so text fit was not checked" for f in sorted(unknown_fonts)]
    return problems


def check_file(spec, path):
    """Problems in the written file: layouts, placeholders and theme must survive a reload."""
    problems = []
    prs = Presentation(path)
    found = {l.name: l for l in prs.slide_layouts}
    for layout in spec["layouts"]:
        saved = found.get(layout["name"])
        if saved is None:
            problems.append(f"{layout['name']}: missing from the file")
            continue
        names = {p.name for p in saved.placeholders}
        lost = [h["name"] for h in layout["placeholders"] if h["name"] not in names]
        if lost:
            problems.append(f"{layout['name']}: placeholders missing from the file: {', '.join(lost)}")
        if saved._element.findall(f".//{{{A}}}srgbClr"):
            problems.append(f"{layout['name']}: has fixed colors that ignore the theme")
    theme = etree.fromstring(prs.slide_master.part.part_related_by(RT.THEME).blob)
    for key in THEME_KEYS:
        if theme.find(f".//{{{A}}}{key}/{{{A}}}srgbClr").get("val") != spec["colors"][key].upper():
            problems.append(f"theme color {key} was not saved")
    return problems


# ---------- previews ----------

def image_name(i, layout):
    return f"{i + 1:02d}-{re.sub(r'[^a-z0-9]+', '-', layout['name'].lower()).strip('-')}"


def preview(spec, folder):
    """One PNG per layout plus a contact sheet, rendered by macOS Quick Look."""
    folder.mkdir(parents=True, exist_ok=True)
    images = []
    with tempfile.TemporaryDirectory() as tmp:
        for i, layout in enumerate(spec["layouts"]):
            name = image_name(i, layout)
            deck = Path(tmp) / f"{name}.pptx"
            build(spec, deck, samples=[i])
            subprocess.run(["qlmanage", "-t", "-s", "1600", "-o", tmp, str(deck)], capture_output=True, timeout=90)
            shot = Path(tmp) / f"{deck.name}.png"
            if not shot.exists():
                raise RuntimeError(f"Quick Look did not render {layout['name']}")
            target = folder / f"{name}.png"
            shutil.copy(shot, target)
            images.append(target)
    contact_sheet(images, folder)


def contact_sheet(images, folder):
    cols, tw, th, pad = 3, 640, 360, 16
    rows = -(-len(images) // cols)
    sheet = Image.new("RGB", (cols * (tw + pad) + pad, rows * (th + pad) + pad), "#8a8f8d")
    for i, path in enumerate(images):
        with Image.open(path) as im:
            sheet.paste(im.convert("RGB").resize((tw, th)), (pad + (i % cols) * (tw + pad), pad + (i // cols) * (th + pad)))
    sheet.save(folder / "all-layouts.png")


def preview_deckcraft(cli, spec, pptx, folder):
    folder.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        images = []
        for i, (shot, layout) in enumerate(zip(deckcraft.render(cli, pptx, tmp), spec["layouts"], strict=True)):
            images.append(folder / f"{image_name(i, layout)}.png")
            shutil.copy(shot, images[-1])
        contact_sheet(images, folder)


def main():
    parser = argparse.ArgumentParser(description="Build a PowerPoint template from a JSON design spec.")
    parser.add_argument("spec", type=Path)
    parser.add_argument("--out", type=Path, default=Path("slide-workspace/designs"))
    parser.add_argument("--no-preview", action="store_true")
    parser.add_argument("--engine", choices=["deckcraft", "python"], default="deckcraft")
    args = parser.parse_args()
    try:
        spec = json.loads(args.spec.read_text())
        check_spec(spec)
    except (OSError, ValueError, KeyError, SpecError) as e:
        sys.exit(f"{args.spec}: {type(e).__name__}: {e}")
    folder = args.out / args.spec.stem
    folder.mkdir(parents=True, exist_ok=True)
    pptx, potx = folder / f"{args.spec.stem}.pptx", folder / f"{args.spec.stem}.potx"
    cli = deckcraft.find_cli() if args.engine == "deckcraft" else None
    if args.engine == "deckcraft" and not cli:
        print("DeckCraft's command-line tool was not found; using the Python builder (see README)")
    with tempfile.TemporaryDirectory() as tmp:
        blank, filled = Path(tmp) / "blank.pptx", Path(tmp) / "filled.pptx"
        if cli:
            deckcraft.build(cli, spec, filled, blank, MASTER, footers, decor_of, levels_xml)
        else:
            build(spec, filled)
            build(spec, blank, samples=[])
        shutil.copy(filled, pptx)
        to_potx(blank, potx)
    problems = check_layouts(spec) + check_file(spec, pptx)
    print(f"{len(spec['layouts'])} layouts -> {pptx} and {potx.name} (built with {'DeckCraft' if cli else 'Python'})")
    if not args.no_preview:
        if cli:
            preview_deckcraft(cli, spec, pptx, folder / "preview")
        elif shutil.which("qlmanage"):
            preview(spec, folder / "preview")
        else:
            print("previews skipped: they need DeckCraft or macOS")
        if (folder / "preview").exists():
            print(f"previews -> {folder / 'preview'}")
    for p in problems:
        print(f"PROBLEM {p}", file=sys.stderr)
    print("checks passed" if not problems else f"{len(problems)} problem(s)")
    sys.exit(1 if problems else 0)


if __name__ == "__main__":
    main()
