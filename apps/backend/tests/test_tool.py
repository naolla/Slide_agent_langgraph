import os
import pytest
from pptx import Presentation
from app.tool import PowerPointTool

@pytest.fixture
def tool():
    return PowerPointTool()

@pytest.fixture
def deck_path(tmp_path):
    return tmp_path / "test_deck.pptx"

def test_insert_slide_template_a(tool, deck_path):
    data = {"title": "Title A", "body": "Body A"}
    result = tool.insert_slide("A", data, str(deck_path))
    assert "Slide inserted" in result
    assert os.path.exists(deck_path)
    pres = Presentation(deck_path)
    assert len(pres.slides) == 1
    slide = pres.slides[0]
    assert slide.shapes.title.text == "Title A"
    assert slide.placeholders[1].text == "Body A"

def test_insert_slide_template_b(tool, deck_path):
    data = {"title": "Title B", "left_text": "Left", "right_text": "Right"}
    result = tool.insert_slide("B", data, str(deck_path))
    assert "Slide inserted" in result
    pres = Presentation(deck_path)
    assert len(pres.slides) == 1
    slide = pres.slides[0]
    assert slide.shapes.title.text == "Title B"
    assert slide.placeholders[1].text == "Left"
    assert slide.placeholders[2].text == "Right"

def test_insert_slide_template_c(tool, deck_path):
    data = {
        "title": "Title C",
        "chart_type": "bar",
        "data": [{"label": "Category 1", "value": 10}],
    }
    result = tool.insert_slide("C", data, str(deck_path))
    assert "Slide inserted" in result
    pres = Presentation(deck_path)
    assert len(pres.slides) == 1
    slide = pres.slides[0]
    assert slide.shapes.title.text == "Title C"
    assert slide.has_chart

def test_delete_slide(tool, deck_path):
    # First, insert a slide to be deleted
    tool.insert_slide("A", {"title": "To Be Deleted", "body": "Delete me"}, str(deck_path))
    
    # Insert another slide to ensure the deck is not empty after deletion
    tool.insert_slide("A", {"title": "Keeper", "body": "Don't delete me"}, str(deck_path))

    pres = Presentation(deck_path)
    assert len(pres.slides) == 2

    result = tool.delete_slide(0, str(deck_path))
    assert "Slide 0 deleted" in result

    pres = Presentation(deck_path)
    assert len(pres.slides) == 1
    assert pres.slides[0].shapes.title.text == "Keeper"

def test_read_slides(tool, deck_path):
    tool.insert_slide("A", {"title": "First Slide", "body": "Content 1"}, str(deck_path))
    tool.insert_slide("B", {"title": "Second Slide", "left_text": "Left", "right_text": "Right"}, str(deck_path))

    markdown = tool.read_slides(str(deck_path))
    assert "# Slide 1" in markdown
    assert "First Slide" in markdown
    assert "Content 1" in markdown
    assert "# Slide 2" in markdown
    assert "Second Slide" in markdown
    assert "Left" in markdown
    assert "Right" in markdown

