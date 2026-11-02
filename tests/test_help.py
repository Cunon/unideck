import pytest

import unideck
from unideck import Deck, _help


@pytest.fixture(autouse=True)
def _plain(monkeypatch):
    monkeypatch.setattr(_help, "HELP_COLOR", False)


def test_overview_lists_every_public_method(capsys):
    Deck().help()
    out = capsys.readouterr().out
    for cls in (unideck.Deck, unideck.Slide):
        for name in _help._public(cls):
            assert name in out
    assert "THIS DECK" in out
    assert "Other" not in out  # every method is in a category
    assert "'image_text'  text, image, title, text_side, image_fraction, font_size" in out


def test_overview_numbers_the_decks_templates(capsys):
    template = unideck.SlideTemplate("three_up", [unideck.ImageSlot(n, i / 3, 0, 1 / 3, 1) for i, n in enumerate("abc")])
    Deck(slide_templates=[template]).help()
    out = capsys.readouterr().out
    assert "1. 'title'  title, subtitle" in out
    assert "7. 'three_up'  title, a, b, c" in out


def test_module_help_has_no_deck_section(capsys):
    unideck.help()
    out = capsys.readouterr().out
    assert "QUICK START" in out
    assert "THIS DECK" not in out


def test_overview_shows_the_decks_theme(capsys):
    Deck(theme=unideck.Theme(accent_color="DC2626")).help()
    assert "accent_color = 'DC2626'" in capsys.readouterr().out


@pytest.mark.parametrize(
    "topic, expected",
    [
        ("add_slide", "image_fraction"),
        ("Slide.set_image", "slide.set_image(image, slot=0, *, alt_text=None)"),
        ("set_image", "slide.set_image"),
        ("render", "See also Slide.render"),
        ("Theme", "accent_color"),
        ("slides", "Every slide added so far"),
        ("batches", "add_image_pairs"),
        ("Slide", "image slots"),
        ("SlideTemplate", "deck.add_slide_template(three_up)"),
        ("textbox", "caption"),
        ("Span", "Span(text, style=None, bold=None"),
        ("rich", "One paragraph"),
        ("TextStyle", "Theme(styles={...})"),
        ("Theme", "styles = {}"),
    ],
)
def test_topics(capsys, topic, expected):
    Deck().help(topic)
    assert expected in capsys.readouterr().out


def test_unknown_topic_suggests_close_matches(capsys):
    Deck().help("add_slde")
    out = capsys.readouterr().out
    assert "No method or topic named 'add_slde'" in out
    assert "add_slide" in out


def test_color(monkeypatch, capsys):
    monkeypatch.setattr(_help, "HELP_COLOR", True)
    Deck().help("render")
    out = capsys.readouterr().out
    assert "\033[36mrender\033[0m" in out
    assert "``" not in out  # literal markup is replaced by color
    monkeypatch.setattr(_help, "HELP_COLOR", None)
    monkeypatch.setenv("NO_COLOR", "1")
    Deck().help("render")
    assert "\033[" not in capsys.readouterr().out


def _three_up():
    return unideck.SlideTemplate(
        "three_up",
        [unideck.ImageSlot(n, i / 3, 0, 1 / 3, 0.85) for i, n in enumerate("abc")]
        + [unideck.TextBox("note", 0, 0.85, 1, 0.15, style="caption", size=12)],
    )


@pytest.mark.parametrize("topic", ["image_text", 4, "4"])
def test_template_topic_lists_its_options(capsys, topic):
    Deck().help(topic)
    out = capsys.readouterr().out
    assert "Slide template 4 or 'image_text'" in out
    assert "deck.add_slide('image_text', text=None, image=None, title=None, text_side='right'," in out
    assert "image_fraction:" in out and "THIS SLIDE" not in out


def test_template_topic_without_a_deck(capsys):
    unideck.help("title")
    assert "deck.add_slide('title', title=None, subtitle=None, notes=None)" in capsys.readouterr().out


def test_custom_template_topic_describes_its_regions(capsys):
    template = _three_up()
    deck = Deck(slide_templates=[template])
    for topic in ("three_up", 7, template):
        deck.help(topic)
        out = capsys.readouterr().out
        assert "Slide template 7 or 'three_up'" in out
        assert "Image slot 1 at (0.333, 0, 0.333, 0.85)" in out
        assert "'caption' style, size 12" in out
    Deck().help(template)  # not registered: no number
    assert "Slide template 'three_up'" in capsys.readouterr().out


def test_unknown_template_number(capsys):
    Deck().help(9)
    assert "No slide template 9; the templates are 1 'title'" in capsys.readouterr().out


def test_slide_help_shows_its_values(capsys):
    deck = Deck()
    deck.add_slide("title", title="Results")
    slide = deck.add_slide("image_text", text=["Peak"], title="EGT", image_fraction=0.5)
    slide.help()
    out = capsys.readouterr().out
    assert "Slide template 4 or 'image_text'" in out
    assert "THIS SLIDE  (deck.slides[1])" in out
    assert "text = ['Peak']" in out
    assert "image_fraction = 0.5\n" in out
    assert "text_side = 'right'  (default)" in out
    assert "image = slot 0, empty: slide.set_image(image, 0)" in out


def test_custom_slide_help_shows_slot_state(capsys):
    from PIL import Image

    deck = Deck()
    slide = deck.add_slide(_three_up(), b=Image.new("RGB", (40, 30)), note="Same scale")
    deck.help(slide)
    out = capsys.readouterr().out
    assert "Slide template 'three_up'" in out
    assert "a = slot 0, empty" in out and "b = slot 1, filled" in out
    assert "note = 'Same scale'" in out
