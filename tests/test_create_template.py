"""Run: uv run --with pytest --with python-pptx --with pillow pytest -q"""
import copy
import json
import sys
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT / "shared/scripts"))
import create_template  # noqa: E402

SPEC = json.loads((ROOT / "specs/classroom.json").read_text())


@pytest.fixture
def spec():
    return copy.deepcopy(SPEC)


@pytest.fixture(params=sorted((ROOT / "specs").glob("*.json")), ids=lambda p: p.stem)
def any_spec(request):
    return json.loads(request.param.read_text())


def holder(spec, layout, name):
    found = next(l for l in spec["layouts"] if l["name"] == layout)
    return next(h for h in found["placeholders"] if h["name"] == name)


def test_every_spec_is_clean(any_spec, tmp_path):
    spec = any_spec
    deck = tmp_path / "a.pptx"
    create_template.build(spec, deck)
    assert create_template.check_layouts(spec) == []
    assert create_template.check_file(spec, deck) == []
    assert len(Presentation(deck).slides) == len(spec["layouts"])


@pytest.mark.parametrize("change, expected", [
    ({"y": 1.2}, "overlaps"),
    ({"x": 9}, "runs off the slide"),
    ({"color": "bg2"}, "contrast"),
    ({"h": 0.4}, "does not fit"),
])
def test_checks_catch_design_faults(spec, change, expected):
    holder(spec, "Title and content", "Content").update(change)
    assert any(expected in p for p in create_template.check_layouts(spec))


def test_missing_title_is_reported(spec):
    spec["layouts"][3]["placeholders"].pop(0)
    assert any("no title placeholder" in p for p in create_template.check_layouts(spec))


def test_unknown_drawing_is_rejected(spec):
    spec["layouts"][3]["shapes"] = [{"shape": "drawing", "name": "dragon", "x": 1, "y": 1, "w": 1}]
    with pytest.raises(create_template.SpecError, match="dragon"):
        create_template.check_spec(spec)


def test_drawings_stay_inside_their_box():
    for name, drawing in create_template.DRAWINGS.items():
        for part in drawing["parts"]:
            box = create_template.with_bounds(part)
            assert create_template.contains({"x": 0, "y": 0, "w": drawing["size"][0], "h": drawing["size"][1]}, box, 0.02), name


def test_lost_layout_is_reported(spec, tmp_path):
    deck = tmp_path / "a.pptx"
    create_template.build({**spec, "layouts": spec["layouts"][:-1]}, deck)
    assert any("missing from the file" in p for p in create_template.check_file(spec, deck))


@pytest.mark.parametrize("value", ["#FF0000", "red", ""])
def test_bad_color_is_rejected(spec, value):
    spec["colors"]["accent1"] = value
    with pytest.raises(create_template.SpecError):
        create_template.check_spec(spec)


def test_potx_has_template_type_and_no_slides(spec, tmp_path):
    deck, template = tmp_path / "a.pptx", tmp_path / "a.potx"
    create_template.build(spec, deck, samples=[])
    create_template.to_potx(deck, template)
    with zipfile.ZipFile(template) as z:
        assert b"presentationml.template.main+xml" in z.read("[Content_Types].xml")
        assert not [n for n in z.namelist() if n.startswith("ppt/slides/")]


def test_special_characters_survive(spec, tmp_path):
    spec["name"] = 'Art & "Craft"'
    spec["layouts"][0]["name"] = 'Cover & <intro>'
    deck = tmp_path / "a.pptx"
    create_template.build(spec, deck)
    assert create_template.check_file(spec, deck) == []


@pytest.mark.skipif(not create_template.deckcraft.find_cli(), reason="deckcraft-cli is not installed")
def test_deckcraft_matches_python_builder(any_spec, tmp_path):
    spec = any_spec
    ours, theirs, blank = tmp_path / "ours.pptx", tmp_path / "theirs.pptx", tmp_path / "blank.pptx"
    create_template.build(spec, ours)
    create_template.deckcraft.build(
        create_template.deckcraft.find_cli(), spec, theirs, blank, create_template.MASTER, create_template.footers, create_template.decor_of, create_template.levels_xml
    )
    assert create_template.check_file(spec, theirs) == []

    def layouts(path):
        return {
            l.name: {p.name: [round(v / 914400, 1) for v in (p.left, p.top, p.width, p.height)] for p in l.placeholders}
            for l in Presentation(path).slide_layouts
        }

    assert layouts(theirs) == layouts(ours)
    assert len(Presentation(theirs).slides) == len(spec["layouts"])
    assert len(Presentation(blank).slides) == 0


def test_deckcraft_errors_are_raised(tmp_path):
    cli = create_template.deckcraft.find_cli()
    if not cli:
        pytest.skip("deckcraft-cli is not installed")
    with create_template.deckcraft.Session(cli, tmp_path) as dc, pytest.raises(create_template.deckcraft.DeckCraftError):
        dc.run("no.suchCommand")
