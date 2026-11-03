import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from unideck import Deck, ImageSlot, Rich, SlideTemplate, Span, TextBox, TextStyle, Theme


def _boxes(slide):
    return [s for s in slide.shapes if s.has_text_frame and s.text_frame.text]


def _runs(shape):
    return [r for p in shape.text_frame.paragraphs for r in p.runs]


def _body(slide):
    """The last text box on the slide (below the title)."""
    return _boxes(slide)[-1]


def test_span_formats_part_of_a_line():
    deck = Deck()
    slide = deck.add_slide("text", text=Rich("Peak ", Span("718 °C", bold=True, color="#dc2626"), " on C"))
    plain, hot, rest = _runs(_body(slide))
    assert (plain.text, hot.text, rest.text) == ("Peak ", "718 °C", " on C")
    assert hot.font.bold and not plain.font.bold
    assert hot.font.color.rgb == RGBColor.from_string("DC2626")
    assert plain.font.color.rgb == RGBColor.from_string(deck.theme.text_color)
    assert hot.font.size == plain.font.size == Pt(deck.theme.body_size)


def test_spans_and_rich_work_as_bullets_titles_and_captions():
    deck = Deck()
    slide = deck.add_slide("text", title=Rich("EGT ", Span("review", italic=True)), text=[
        Rich("a ", Span("b", underline=True)),
        [Span("sub", size=11)],
        "plain",
    ])
    title, body = _boxes(slide)
    assert [r.font.italic for r in _runs(title)] == [None, True]
    assert all(r.font.bold for r in _runs(title))  # still the title's look
    first, sub, plain = body.text_frame.paragraphs
    assert first.runs[1].font.underline
    assert sub.runs[0].font.size == Pt(11)  # a set size is kept as given at any level
    assert plain.runs[0].font.size == Pt(deck.theme.body_size)

    pair = deck.add_slide("two_images", captions=[Span("left", bold=True), None])
    assert _runs(_body(pair))[0].font.bold


def test_newlines_inside_a_span_break_the_line():
    slide = Deck().add_slide("text", text=["one", Span("two\nlines")])
    paragraphs = _body(slide).text_frame.paragraphs
    assert len(paragraphs) == 2
    assert paragraphs[1].text == "two\vlines"  # a line break, still one bullet


def test_links_are_underlined_hyperlinks():
    slide = Deck().add_slide("text", text=Rich("see ", Span("docs", link="https://example.org")))
    see, docs = _runs(_body(slide))
    assert docs.hyperlink.address == "https://example.org" and docs.font.underline
    assert see.hyperlink.address is None


@pytest.mark.parametrize(
    "make, error",
    [
        (lambda: Span(3), "string"),
        (lambda: Span("x", color="red"), "hex"),
        (lambda: Span("x", size=0), "size"),
        (lambda: Span("x", bold="yes"), "bold"),
        (lambda: Rich("x", 3), "strings and Spans"),
        (lambda: TextStyle(align="justify"), "align"),
        (lambda: Theme(styles={"x": "big"}), "TextStyle"),
    ],
)
def test_formatting_is_checked(make, error):
    with pytest.raises((TypeError, ValueError), match=error):
        make()


def test_text_of_the_wrong_type_is_rejected():
    deck = Deck()
    with pytest.raises(TypeError, match="List items must be"):
        deck.add_slide("text", text=["ok", 3])
    assert len(deck.prs.slides) == len(deck.slides) == 0  # no half-made slide left


def test_reprs_read_like_the_calls():
    assert repr(Span("x", bold=True)) == "Span('x', bold=True)"
    assert repr(Rich("a ", Span("b", color="dc2626"))) == "Rich('a ', Span('b', color='DC2626'))"
    assert repr(TextStyle(size=20, bold=True)) == "TextStyle(size=20, bold=True)"


def test_named_styles_for_text_boxes():
    theme = Theme(styles={"callout": TextStyle(size=26, color="DC2626", bold=True)})
    deck = Deck(theme=theme)
    slide = deck.add_slide("text", text="Hot", text_style="callout")
    (run,) = _runs(_body(slide))
    assert run.font.size == Pt(26) and run.font.bold and run.font.color.rgb == RGBColor.from_string("DC2626")

    sized = deck.add_slide("image_text", text="Hot", text_style="callout", font_size=30)
    assert _runs(_body(sized))[0].font.size == Pt(30)  # font_size beats the style

    loose = deck.add_slide("text", text="x", text_style=TextStyle(italic=True))
    (run,) = _runs(_body(loose))
    assert run.font.italic and run.font.size == Pt(theme.body_size)  # unset size: the body's


def test_spans_can_use_named_styles_and_override_them():
    deck = Deck(theme=Theme(styles={"hot": TextStyle(color="DC2626", bold=True)}))
    slide = deck.add_slide("text", text=Rich("a ", Span("b", style="hot"), Span("c", style="hot", bold=False)))
    _, b, c = _runs(_body(slide))
    assert b.font.bold and b.font.color.rgb == RGBColor.from_string("DC2626")
    assert c.font.bold is False and c.font.color.rgb == RGBColor.from_string("DC2626")
    assert b.font.size == Pt(deck.theme.body_size)  # the style leaves size to the line


def test_builtin_style_names_can_be_restyled():
    theme = Theme(styles={"caption": TextStyle(italic=True), "title": TextStyle(font="Georgia", align="center")})
    deck = Deck(theme=theme)
    slide = deck.add_slide("image", title="T", caption="cap")
    title, caption = _boxes(slide)
    (cap,) = _runs(caption)
    assert cap.font.italic and cap.font.size == Pt(theme.caption_size)  # laid over the built-in
    assert _runs(title)[0].font.name == "Georgia" and _runs(title)[0].font.bold
    rule = next(s for s in slide.shapes if not s.has_text_frame or not s.text_frame.text)
    assert abs((rule.left + rule.width / 2) - deck.prs.slide_width / 2) < Inches(0.01)  # under a centered title
    assert theme.style_names[:5] == ["title", "title_slide", "subtitle", "body", "caption"]


def test_unknown_style_names_fail_without_leaving_a_slide():
    template = SlideTemplate("noted", [ImageSlot("a", 0, 0, 1, 0.8), TextBox("note", 0, 0.8, 1, 0.2, style="callout")])
    deck = Deck()
    with pytest.raises(ValueError, match="No text style 'callout'.*'caption'"):
        deck.add_slide_template(template)
    with pytest.raises(ValueError, match="No text style"):
        deck.add_slide(template, note="x")
    with pytest.raises(ValueError, match="No text style"):
        deck.add_slide("text", text="x", text_style="huge")
    with pytest.raises(ValueError, match="No text style"):
        deck.add_slide("text", title="t", text=Span("x", style="huge"))
    assert len(deck.prs.slides) == len(deck.slides) == 0

    styled = Deck(theme=Theme(styles={"callout": TextStyle(size=24)}), slide_templates=[template])
    slide = styled.add_slide("noted", note="x")
    assert _runs(_body(slide))[0].font.size == Pt(24)


def test_text_box_style_can_be_a_text_style():
    template = SlideTemplate("k", [TextBox("t", style=TextStyle(color="DC2626", align="right"))])
    slide = Deck().add_slide(template, t="x")
    paragraph = _body(slide).text_frame.paragraphs[0]
    assert paragraph.runs[0].font.color.rgb == RGBColor.from_string("DC2626")
    assert paragraph.alignment == 3  # PP_ALIGN.RIGHT


def test_spans_in_template_placeholders_keep_the_template_look(tmp_path):
    prs = Presentation()
    example = prs.slides.add_slide(prs.slide_layouts[0])
    example.shapes.title.text = "Example"
    example.shapes.title.text_frame.paragraphs[0].runs[0].font.size = Pt(60)
    prs.save(tmp_path / "t.pptx")

    deck = Deck(template=tmp_path / "t.pptx")
    slide = deck.add_slide("title", title=Rich("Big ", Span("deal", color="DC2626")))
    big, deal = slide.shapes.title.text_frame.paragraphs[0].runs
    assert big.font.size == deal.font.size == Pt(60)
    assert deal.font.color.rgb == RGBColor.from_string("DC2626")


def _bullet_chars(shape):
    return [p._p.pPr.find(qn("a:buChar")).get("char") for p in shape.text_frame.paragraphs]


def test_theme_text_layout_defaults_are_unchanged():
    deck = Deck()
    body = _body(deck.add_slide("text", text=["a", ["b", ["c"]]]))
    assert _bullet_chars(body) == ["•", "–", "–"]
    a, b, c = body.text_frame.paragraphs
    assert [p.runs[0].font.size for p in (a, b, c)] == [Pt(18), Pt(16), Pt(14)]
    assert b.space_before == Pt(18 * 0.4) and a.line_spacing is None
    assert int(a._p.pPr.get("marL")) == Inches(0.3)


def test_theme_text_layout_settings():
    theme = Theme(line_spacing=1.2, paragraph_spacing=0, bullet_chars=("▸", "▹", "·"), bullet_indent=0.5,
                  sub_bullet_step=4)
    body = _body(Deck(theme=theme).add_slide("text", text=["a", ["b", ["c", ["d"]]]]))
    assert _bullet_chars(body) == ["▸", "▹", "·", "·"]  # the last for any deeper level
    a, b, c, d = body.text_frame.paragraphs
    assert [p.runs[0].font.size for p in (a, b, c, d)] == [Pt(18), Pt(14), Pt(10), Pt(8)]  # not below 8
    assert all(p.line_spacing == 1.2 for p in (a, b, c, d))
    assert b.space_before == 0
    assert int(b._p.pPr.get("marL")) == 2 * Inches(0.5) and int(b._p.pPr.get("indent")) == -Inches(0.5)

    one = _body(Deck(theme=Theme(bullet_chars="■")).add_slide("text", text=["a", ["b"]]))
    assert _bullet_chars(one) == ["■", "■"]


def test_small_text_does_not_grow_in_sub_bullets():
    deck = Deck(theme=Theme(styles={"tiny": TextStyle(size=6)}))
    body = _body(deck.add_slide("text", text=["a", ["b"]], text_style="tiny"))
    assert [p.runs[0].font.size for p in body.text_frame.paragraphs] == [Pt(6), Pt(6)]


def test_title_font_and_weight():
    deck = Deck(theme=Theme(font="Inter", title_font="Georgia", title_bold=False))
    title_slide = deck.add_slide("title", title="Big", subtitle="sub")
    big, sub = _boxes(title_slide)
    assert _runs(big)[0].font.name == "Georgia" and _runs(big)[0].font.bold is False
    assert _runs(sub)[0].font.name == "Inter"
    title, body = _boxes(deck.add_slide("text", title="T", text="x"))
    assert _runs(title)[0].font.name == "Georgia" and _runs(body)[0].font.name == "Inter"
    assert _runs(_boxes(Deck(theme=Theme(font="Inter")).add_slide("text", title="T", text="x"))[0])[0].font.name == "Inter"


@pytest.mark.parametrize(
    "options, error",
    [
        ({"line_spacing": 0}, "line_spacing"),
        ({"paragraph_spacing": -1}, "paragraph_spacing"),
        ({"bullet_indent": "wide"}, "bullet_indent"),
        ({"sub_bullet_step": True}, "sub_bullet_step"),
        ({"bullet_chars": ()}, "bullet_chars"),
        ({"bullet_chars": ("•", "")}, "bullet_chars"),
    ],
)
def test_theme_layout_validation(options, error):
    with pytest.raises(ValueError, match=error):
        Theme(**options)


def _plain_template(tmp_path):
    path = tmp_path / "plain.pptx"
    Presentation().save(path)
    return path


def _content_ph(slide):
    return next((s for s in slide.shapes if s.is_placeholder and s.placeholder_format.idx == 1), None)


def test_template_text_fills_the_content_placeholder(tmp_path):
    deck = Deck(template=_plain_template(tmp_path), template_text=True)
    slide = deck.add_slide("text", title="T", text=["Intro", Rich("a ", Span("b", bold=True)), ["sub"]])
    ph = _content_ph(slide)
    assert ph is not None and [s.is_placeholder for s in slide.shapes] == [True, True]  # no extra text box
    intro, a, sub = ph.text_frame.paragraphs
    assert intro.text == "Intro" and sub.level == 1 and a.level == 0
    assert a.runs[0].font.size is None and a.runs[0].font.name is None  # left to the template
    assert a.runs[1].font.bold
    assert a._p.pPr is None or a._p.pPr.find(qn("a:buNone")) is None  # list items keep the template's bullets
    assert ph._element.spPr.find(qn("a:xfrm")) is None  # not moved: keeps the layout's position

    para = _content_ph(deck.add_slide("text", text="one\ntwo")).text_frame.paragraphs
    assert all(p._p.pPr.find(qn("a:buNone")) is not None and p._p.pPr.get("marL") == "0" for p in para)


def test_template_text_moves_the_placeholder_beside_the_image(tmp_path):
    from PIL import Image

    deck = Deck(template=_plain_template(tmp_path), template_text=True)
    slide = deck.add_slide("image_text", image=Image.new("RGB", (60, 40)), text=["x"], font_size=14)
    ph = _content_ph(slide)
    picture = slide.pictures["image"]
    assert ph.left > picture.left + picture.width - Inches(0.01)
    assert ph.text_frame.paragraphs[0].runs[0].font.size == Pt(14)


def test_template_text_leaves_other_styles_and_extra_boxes_to_the_theme(tmp_path):
    theme = Theme(styles={"callout": TextStyle(size=26)})
    deck = Deck(template=_plain_template(tmp_path), theme=theme, template_text=True)
    styled = deck.add_slide("text", text="x", text_style="callout")
    assert _content_ph(styled) is None  # the empty placeholder is removed
    assert _runs(_body(styled))[0].font.size == Pt(26)

    two_columns = SlideTemplate("cols", [TextBox("a", 0, 0, 0.5, 0.8), TextBox("b", 0.5, 0, 0.5, 0.8, align="right"),
                                     TextBox("note", 0, 0.8, 1, 0.2, style="caption")])
    slide = deck.add_slide(two_columns, a="left", b="right", note="n")
    ph = _content_ph(slide)
    assert ph.text_frame.text == "left"
    others = [s for s in slide.shapes if not s.is_placeholder]
    assert sorted(s.text_frame.text for s in others) == ["n", "right"]
    assert ph.width < deck.prs.slide_width / 2  # moved into its region


def test_template_text_off_by_default_and_needs_a_template(tmp_path):
    slide = Deck(template=_plain_template(tmp_path)).add_slide("text", text="x")
    assert _content_ph(slide) is None and _runs(_body(slide))[0].font.size == Pt(18)
    with pytest.raises(ValueError, match="template_text"):
        Deck(template_text=True)


def test_template_text_with_markdown_and_template_alignment(tmp_path):
    deck = Deck(template=_plain_template(tmp_path), template_text=True, markdown=True)
    template = SlideTemplate("k", [TextBox("t", align="center")])
    ph = _content_ph(deck.add_slide(template, t="**big** news\n- point"))
    first, point = ph.text_frame.paragraphs
    assert first.runs[0].font.bold and first.alignment == 2  # PP_ALIGN.CENTER
    assert point.level == 0 and point._p.pPr.find(qn("a:buNone")) is None


def _numbering(shape):
    out = []
    for p in shape.text_frame.paragraphs:
        num = p._p.pPr.find(qn("a:buAutoNum")) if p._p.pPr is not None else None
        out.append((p.text, None if num is None else (num.get("type"), num.get("startAt"))))
    return out


def test_numbered_lists():
    from unideck import Numbered

    body = _body(Deck().add_slide("text", text=Numbered(["a", "b", ["note", Numbered(["x", "y"])], "c", "d"])))
    assert _numbering(body) == [  # numbering style by level: 1., a., i.
        ("a", ("arabicPeriod", "1")), ("b", ("arabicPeriod", None)),
        ("note", None),
        ("x", ("romanLcPeriod", "1")), ("y", ("romanLcPeriod", None)),
        ("c", ("arabicPeriod", "3")),  # written out after nested lines, as LibreOffice restarts there
        ("d", ("arabicPeriod", None)),
    ]
    assert body.text_frame.paragraphs[2]._p.pPr.find(qn("a:buChar")) is not None

    nested = _body(Deck().add_slide("text", text=["Steps", Numbered(["one", "two"], start=5)]))
    assert _numbering(nested)[1:] == [("one", ("alphaLcPeriod", "5")), ("two", ("alphaLcPeriod", None))]
    assert repr(Numbered(["a"], start=2)) == "Numbered(['a'], start=2)"
    with pytest.raises(ValueError, match="start"):
        Numbered(["a"], start=0)
    with pytest.raises(TypeError, match="list of items"):
        Numbered("abc")


def test_numbered_lists_in_template_placeholders(tmp_path):
    from unideck import Numbered

    deck = Deck(template=_plain_template(tmp_path), template_text=True)
    ph = _content_ph(deck.add_slide("text", text=Numbered(["a", "b"])))
    assert [n for _, n in _numbering(ph)] == [("arabicPeriod", "1"), ("arabicPeriod", None)]
