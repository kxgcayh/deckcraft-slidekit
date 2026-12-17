import json
import sys
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT / "shared/scripts"))
import create_template  # noqa: E402
import deckcraft  # noqa: E402
import generate_deck  # noqa: E402

pytestmark = pytest.mark.skipif(not deckcraft.find_cli(), reason="deckcraft-cli is not installed")


@pytest.fixture(scope="module")
def template(tmp_path_factory):
    path = tmp_path_factory.mktemp("template") / "classroom.pptx"
    create_template.build(json.loads((ROOT / "specs/classroom.json").read_text()), path)
    return path


def build(monkeypatch, template, folder, slides):
    (folder / "deck.json").write_text(json.dumps({"title": "Test", "slides": slides}))
    monkeypatch.setattr(sys, "argv", ["generate_deck.py", "build", str(template), str(folder / "deck.json")])
    with pytest.raises(SystemExit) as stop:
        generate_deck.main()
    return stop.value.code


CONTENT = "Title and content"


def test_everything_lands_in_placeholders(monkeypatch, template, tmp_path):
    Image.new("RGB", (40, 30), "green").save(tmp_path / "p.png")
    slides = [
        {"layout": CONTENT, "content": {"Title": "List & <text>", "Content": ["One", "\tNested"]}, "notes": "Say this"},
        {"layout": "Picture and text", "content": {"Title": "Photo", "Text": "Words", "Picture": {"picture": "p.png", "alt": "Green"}}},
        {"layout": CONTENT, "content": {"Title": "Table", "Content": {"table": [["A", "B"], ["1", "2"]]}}},
        {"layout": "Chart and takeaway", "content": {"Title": "Chart", "Chart": {"categories": ["x", "y"], "series": {"s": [1, 2]}}, "Takeaway": None}},
    ]
    assert build(monkeypatch, template, tmp_path, slides) == 0
    deck = list(Presentation(tmp_path / "output.pptx").slides)
    assert len(deck) == 4  # the template's own example slides are gone
    assert all(s.is_placeholder for slide in deck for s in slide.shapes)
    body = next(s for s in deck[0].placeholders if s.name == "Content")
    assert [(p.text, p.level) for p in body.text_frame.paragraphs] == [("One", 0), ("Nested", 1)]
    assert deck[0].notes_slide.notes_text_frame.text == "Say this"
    table = next(s for s in deck[2].shapes if s.has_table)
    assert table.table.cell(1, 1).text == "2"
    assert abs(table.left / 914400 - 1.1) < 0.02
    assert abs(sum(c.width for c in table.table.columns) / 914400 - 11.5) < 0.02
    assert list(next(s for s in deck[3].shapes if s.has_chart).chart.plots[0].categories) == ["x", "y"]
    assert len(list((tmp_path / "preview").glob("0*.png"))) == 4


@pytest.mark.parametrize("slide", [
    {"layout": "Nope", "content": {}},
    {"layout": CONTENT, "content": {"Title": "No body"}},
    {"layout": CONTENT, "content": {"Title": "x", "Content": "y", "Extra": "z"}},
    {"layout": CONTENT, "content": {"Title": "x", "Content": {"picture": "missing.png"}}},
    {"layout": CONTENT, "content": {"Title": "x", "Content": {"table": [["a", "b"], ["c"]]}}},
    {"layout": "Picture and text", "content": {"Title": "x", "Text": "y", "Picture": "not a picture"}},
])
def test_bad_content_is_rejected_before_writing(monkeypatch, template, tmp_path, slide):
    assert build(monkeypatch, template, tmp_path, [slide]) == 2
    assert not (tmp_path / "output.pptx").exists()


def test_overflow_is_reported(monkeypatch, template, tmp_path, capsys):
    slide = {"layout": CONTENT, "content": {"Title": "Too much", "Content": ["A long line of words that keeps going " * 4] * 12}}
    assert build(monkeypatch, template, tmp_path, [slide]) == 1
    assert "does not fit" in capsys.readouterr().err


def test_template_made_elsewhere(monkeypatch, tmp_path):
    foreign = tmp_path / "foreign.pptx"
    Presentation().save(foreign)
    slides = [{"layout": "Title and Content", "content": {"Title 1": "Hello", "Content Placeholder 2": ["A", "B"]}}]
    assert build(monkeypatch, foreign, tmp_path, slides) == 0
