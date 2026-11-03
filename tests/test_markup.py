import pytest
from pptx.dml.color import RGBColor
from pptx.util import Pt

from unideck import Deck, Span, TextStyle, Theme, md
from unideck.markup import inline, parse


@pytest.mark.parametrize(
    "text, spans",
    [
        ("Peak **718 °C** on *C*",
         [Span("Peak "), Span("718 °C", bold=True), Span(" on "), Span("C", italic=True)]),
        ("__b__ _i_", [Span("b", bold=True), Span(" "), Span("i", italic=True)]),
        ("***both*** x", [Span("both", bold=True, italic=True), Span(" x")]),
        ("**bold *it***", [Span("bold ", bold=True), Span("it", bold=True, italic=True)]),
        ("*it **bold***", [Span("it ", italic=True), Span("bold", bold=True, italic=True)]),
        ("`a*b*` code", [Span("a*b*", style="code"), Span(" code")]),
        ("``a `b` c``", [Span("a `b` c", style="code")]),
        ("[docs](https://x.org)!", [Span("docs", link="https://x.org"), Span("!")]),
        ("[**hot**]{.hot}", [Span("hot", style="hot", bold=True)]),
        ("[a [b]{.inner} c]{.outer}", [Span("a ", style="outer"), Span("b", style="inner"), Span(" c", style="outer")]),
    ],
)
def test_inline_formatting(text, spans):
    assert inline(text) == spans


@pytest.mark.parametrize(
    "text",
    ["2 * 3 * 4", "p < 0.05*", "snake_case_name", "**unclosed", "[not a link] (x)", "a ` b", "[x]{not a style}"],
)
def test_text_that_only_looks_like_markdown_stays_as_is(text):
    assert inline(text) == [Span(text)]


def test_backslash_shows_a_character_as_is():
    assert inline(r"\*lit\* \[x] \- \\") == [Span("*lit* [x] - \\")]


def test_lines_bullets_and_headings():
    lines = parse("""
        # Results
        Intro
        - one
          - one.a
            - deep
          - one.b
        * two

        \\- not a bullet
    """)
    assert [(" ".join(s.text for s in line.spans), line.level) for line in lines] == [
        ("Results", None), ("Intro", None), ("one", 0), ("one.a", 1), ("deep", 2), ("one.b", 1), ("two", 0),
        ("", None), ("- not a bullet", None),
    ]
    assert lines[0].spans[0].bold


def _runs(slide):
    box = [s for s in slide.shapes if s.has_text_frame and s.text_frame.text][-1]
    return box.text_frame.paragraphs


def test_md_on_a_slide():
    deck = Deck(theme=Theme(styles={"hot": TextStyle(color="DC2626")}))
    slide = deck.add_slide("text", title=md("EGT *review*"), text=md("""
        Findings
        - EGT is **stable**
          - engine C runs [hottest]{.hot}
    """))
    title = [s for s in slide.shapes if s.has_text_frame][0]
    assert [r.font.italic for r in title.text_frame.paragraphs[0].runs] == [None, True]
    intro, stable, hottest = _runs(slide)
    assert intro.runs[0].text == "Findings" and stable.runs[1].font.bold
    assert hottest.runs[1].font.color.rgb == RGBColor.from_string("DC2626")
    assert hottest.runs[1].font.size == Pt(deck.theme.body_size - 2)  # a sub-bullet
    assert slide._options["text"] == md(slide._options["text"].text)
    assert repr(md("**x**")) == "md('**x**')"


def test_md_in_a_list_nests_its_own_bullets():
    slide = Deck(markdown=False).add_slide("text", text=["plain *as is*", md("**item**\n- under it"), "last"])
    paragraphs = _runs(slide)
    assert paragraphs[0].text == "plain *as is*"
    assert [p.runs[0].text for p in paragraphs] == ["plain *as is*", "item", "under it", "last"]
    assert paragraphs[1].runs[0].font.bold
    assert paragraphs[2].runs[0].font.size == Pt(Deck().theme.body_size - 2)  # one level down


def test_code_uses_the_theme_code_style():
    slide = Deck().add_slide("text", text=md("set `egt_limit`"))
    assert _runs(slide)[0].runs[1].font.name == "Consolas"
    restyled = Deck(theme=Theme(styles={"code": TextStyle(font="Menlo", color="DC2626")}))
    run = _runs(restyled.add_slide("text", text=md("`x`")))[0].runs[0]
    assert run.font.name == "Menlo" and run.font.color.rgb == RGBColor.from_string("DC2626")


def test_deck_markdown_reads_every_plain_string_but_not_spans():
    deck = Deck()  # markdown=True is the default
    slide = deck.add_slide("image", title="A *b*", takeaway="**c**")
    title, caption = [s for s in slide.shapes if s.has_text_frame and s.text_frame.text]
    assert title.text_frame.paragraphs[0].runs[1].font.italic
    assert caption.text_frame.paragraphs[0].runs[0].font.bold
    literal = deck.add_slide("text", text=["**x**", Span("*as is*")])
    assert [p.text for p in _runs(literal)] == ["x", "*as is*"]

    deck.markdown = False
    assert [p.text for p in _runs(deck.add_slide("text", text="**x**"))] == ["**x**"]


def test_md_rejects_non_strings_and_unknown_styles():
    with pytest.raises(TypeError, match="md takes a string"):
        md(3)
    deck = Deck()
    with pytest.raises(ValueError, match="No text style 'nope'"):
        deck.add_slide("text", text=md("[x]{.nope}"))
    assert len(deck.prs.slides) == 0


def test_numbered_markdown_lines():
    lines = parse("""
        Steps:
        3. three
        4) four
           - detail
        9. five
        - bullet
        1. again
    """)
    assert [(line.spans[0].text, line.level, line.numbered, line.start) for line in lines] == [
        ("Steps:", None, False, None), ("three", 0, True, 3), ("four", 0, True, None),
        ("detail", 1, False, None), ("five", 0, True, 5),  # counts on, whatever number is written
        ("bullet", 0, False, None), ("again", 0, True, 1),
    ]
    assert inline(r"1\. not a list") == [Span("1. not a list")]
