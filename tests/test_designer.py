"""Template Designer (unideck.designer): building, importing and in-place editing of layouts."""

import copy
import io
import json
import threading
import urllib.request
import zipfile

import pytest
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

import unideck.designer as designer
from unideck import Deck, SlideTemplate
from unideck.designer import builder, cli
from unideck.designer.server import make_server

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}


def _c14n(blob: bytes) -> bytes:
    return etree.tostring(etree.fromstring(blob), method="c14n")


def _png_data_url(color="navy", size=(120, 60)) -> str:
    import base64

    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, "PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()


def _ph(ph_type, **props):
    return {"kind": "placeholder", "ph.type": ph_type, **props}


@pytest.fixture
def spec():
    """A design touching every element kind, as the GUI would send it."""
    return {
        "slide": {"width": 13.333, "height": 7.5},
        "output": {"format": "pptx", "keepBuiltin": False, "samples": True},
        "layouts": [
            {"name": "Cover", "bg.type": "solid", "bg.color": "#0B2545", "elements": [
                _ph("ctrTitle", name="Title", x=1, y=2.5, w=11.3, h=1.4,
                    **{"font.name": "Georgia", "font.size": 48, "font.color": "#FFFFFF"}),
                _ph("subTitle", name="Subtitle", x=1, y=4, w=11.3, h=0.8, **{"font.color": "#F18F01"}),
            ]},
            {"name": "Figure", "elements": [
                _ph("title", name="Title", x=0.5, y=0.3, w=12.3, h=1, **{"font.size": 32, "para.align": "l"}),
                _ph("pic", name="Picture", x=0.5, y=1.6, w=8, h=5.2),
                _ph("body", name="Caption", x=8.8, y=1.6, w=4, h=5.2,
                    **{"font.size": 16, "bullet.type": "char", "bullet.char": "▸", "bullet.color": "#F18F01"}),
                {"kind": "shape", "name": "Band", "shape.type": "rect", "x": 0, "y": 7, "w": 13.333, "h": 0.5,
                 "fill.type": "solid", "fill.color": "#0B2545", "line.type": "none"},
                {"kind": "textbox", "name": "Note", "x": 9, "y": 7.05, "w": 4, "h": 0.4, "text.content": "ACME",
                 "font.bold": True, "font.color": "#FFFFFF"},
                {"kind": "line", "name": "Rule", "x": 0.5, "y": 1.4, "w": 2, "h": 0, "line.color": "#F18F01",
                 "line.width": 2, "line.tailEnd": "triangle"},
                {"kind": "picture", "name": "Logo", "x": 0.3, "y": 7.05, "w": 0.8, "h": 0.4,
                 "picture.src": _png_data_url()},
            ]},
        ],
    }


@pytest.fixture
def rich_base():
    """A file whose layout holds things the designer can't express: a gradient, a group and
    mixed-format text, plus a slide that uses the layout."""
    prs = Presentation()
    layout = prs.slide_layouts[1]
    scratch = prs.slides.add_slide(prs.slide_layouts[6])
    band = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(6.9), Inches(10), Inches(0.6))
    band.fill.gradient()
    band.fill.gradient_stops[0].color.rgb = RGBColor(0x0B, 0x25, 0x45)
    band.name = "Gradient band"
    dots = [scratch.shapes.add_shape(MSO_SHAPE.OVAL, Inches(9 + i * 0.4), Inches(0.2), Inches(0.3), Inches(0.3))
            for i in range(2)]
    group = scratch.shapes.add_group_shape(dots)
    group.name = "Dots"
    box = scratch.shapes.add_textbox(Inches(6), Inches(6.95), Inches(3.5), Inches(0.5))
    box.name = "Mixed"
    p = box.text_frame.paragraphs[0]
    r1, r2 = p.add_run(), p.add_run()
    r1.text, r1.font.bold, r1.font.size = "ACME ", True, Pt(14)
    r2.text, r2.font.italic, r2.font.size = "Corp", True, Pt(14)
    for shape in (band, group, box):
        layout.shapes._spTree.append(shape._element)
    for i, c_nv_pr in enumerate(layout.shapes._spTree.iter("{%s}cNvPr" % NS["p"])):
        c_nv_pr.set("id", str(i + 1))
    sld_id_lst = prs.part._element.sldIdLst
    entry = sld_id_lst[-1]
    sld_id_lst.remove(entry)
    prs.part.drop_rel(entry.rId)
    slide = prs.slides.add_slide(layout)
    slide.shapes.title.text = "Agenda"
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def _import_spec(info, layouts=None, **output):
    layouts = info["layouts"] if layouts is None else layouts
    return {"slide": {"width": info["width"], "height": info["height"]},
            "output": {"format": "pptx", "samples": False, **output},
            "layouts": layouts, "assets": info["assets"],
            "imported": [lay["src"]["part"] for lay in layouts], "importedFile": info["file"]}


def _layout_shapes(blob: bytes, partname: str) -> dict:
    tree = etree.fromstring(zipfile.ZipFile(io.BytesIO(blob)).read(partname))
    return {c.find(".//p:cNvPr", NS).get("name"): etree.tostring(c, method="c14n")
            for c in tree.find("p:cSld/p:spTree", NS) if c.find(".//p:cNvPr", NS) is not None}


# -- building ---------------------------------------------------------------------------------


def test_build_makes_layouts_that_slides_inherit_from(spec):
    data, warnings = designer.build_with_report(spec)
    prs = Presentation(io.BytesIO(data))
    assert warnings == []
    assert [lay.name for lay in prs.slide_layouts] == ["Cover", "Figure"]
    assert prs.slide_width == 12192000  # 13.333 in is exactly 16:9
    figure = prs.slide_layouts[1]
    assert [s.name for s in figure.shapes] == ["Title", "Picture", "Caption", "Band", "Note", "Rule", "Logo"]
    caption = figure.placeholders[2]
    lvl = caption._element.xpath(".//a:lstStyle/a:lvl1pPr")[0]
    assert lvl.xpath("./a:buChar/@char", namespaces=NS) == ["▸"]
    assert lvl.xpath("./a:defRPr/@sz", namespaces=NS) == ["1600"]
    assert len(caption._element.xpath(".//a:lstStyle/*")) == 5  # every outline level
    # -- one sample slide per layout, its placeholders named as in the designer --
    assert [s.slide_layout.name for s in prs.slides] == ["Cover", "Figure"]
    assert {ph.name for ph in prs.slides[1].placeholders} == {"Title", "Picture", "Caption"}


def test_sample_slides_show_prompts_and_a_template_label(spec):
    figure = spec["layouts"][1]["elements"]
    figure[0]["ph.prompt"] = "Figure title goes here"
    figure[2]["ph.prompt"] = "What the figure shows\n\tA detail"
    prs = Presentation(io.BytesIO(designer.build(spec)))
    cover, fig = prs.slides
    by_name = {s.name: s for s in fig.shapes}
    assert by_name["Title"].text_frame.text == "Figure title goes here"
    caption = by_name["Caption"].text_frame.paragraphs
    assert [(p.text, p.level) for p in caption] == [("What the figure shows", 0), ("A detail", 1)]
    assert by_name["Picture"].text_frame.text == ""  # pictures keep their icon to click
    # -- no prompt set: the designer's default prompt for the type --
    assert {s.name: s.text_frame.text for s in cover.placeholders}["Subtitle"] == "Click to add subtitle"
    for slide, layout_name in ((cover, "Cover"), (fig, "Figure")):
        label = next(s for s in slide.shapes if s.name == builder.SAMPLE_LABEL_NAME)
        assert not label.is_placeholder
        assert label.text_frame.text == f"Template: {layout_name}"
        assert label.fill.type == MSO_FILL.SOLID
        assert label.left + label.width <= prs.slide_width


def test_template_copied_from_a_sample_slide_leaves_out_the_label(spec):
    prs = Presentation(io.BytesIO(designer.build(spec)))
    template = SlideTemplate.from_slide(prs, 1)
    assert [r.name for r in template.regions] == ["image", "text"]  # the picture and caption placeholders


def test_shrink_on_overflow_stores_how_far_the_text_shrinks():
    long = "A long run of words that will not fit in a small box at this size. " * 3
    box = {"kind": "textbox", "x": 1, "y": 1, "w": 4, "h": 1.5, "font.size": 24, "frame.autofit": "shrink"}
    spec = {"slide": {"width": 13.333, "height": 7.5}, "output": {"samples": False}, "layouts": [
        {"name": "Fit", "elements": [{**box, "name": "Long", "text.content": long},
                                     {**box, "name": "Short", "text.content": "Fits", "x": 6},
                                     {**box, "name": "Shape", "kind": "shape", "text.content": long, "y": 4}]}]}
    layout = Presentation(io.BytesIO(designer.build(spec))).slide_layouts[0]
    fit = {s.name: s._element.find(".//a:normAutofit", NS) for s in layout.shapes}
    assert 50000 <= int(fit["Long"].get("fontScale")) < 100000  # -- PowerPoint shows it shrunk as is
    assert int(fit["Shape"].get("fontScale")) < 100000
    assert fit["Short"].get("fontScale") is None  # -- fits: left at full size


def test_editing_a_shrinking_text_box_in_place_refits_it(rich_base):
    info = designer.import_template(rich_base)
    lay = copy.deepcopy(next(lay for lay in info["layouts"] if lay["name"] == "Title and Content"))
    lay["elements"].append({"kind": "textbox", "name": "Long", "x": 1, "y": 1, "w": 3, "h": 1, "font.size": 24,
                            "frame.autofit": "shrink", "text.content": "Short"})
    built = designer.build(_import_spec(info, [lay]), rich_base)
    info = designer.import_template(built)
    lay = next(lay for lay in info["layouts"] if lay["name"] == "Title and Content")
    next(e for e in lay["elements"] if e["name"] == "Long")["text.content"] = "Far too many words for this box. " * 4
    out = designer.build(_import_spec(info, [lay]), built)  # -- edits the text box in place
    layout = Presentation(io.BytesIO(out)).slide_layouts.get_by_name("Title and Content")
    shape = next(s for s in layout.shapes if s.name == "Long")
    assert int(shape._element.find(".//a:normAutofit", NS).get("fontScale")) < 100000


def test_build_rejects_two_titles(spec):
    spec["layouts"][1]["elements"].append(_ph("ctrTitle"))
    with pytest.raises(designer.SpecError, match="more than one title"):
        designer.build(spec)


def test_potx_round_trips(spec, tmp_path):
    spec["output"]["format"] = "potx"
    data = designer.build(spec)
    assert b"presentationml.template.main+xml" in zipfile.ZipFile(io.BytesIO(data)).read("[Content_Types].xml")
    with pytest.raises(ValueError):
        Presentation(io.BytesIO(data))  # python-pptx refuses templates ...
    prs = designer.open_presentation(data)  # ... the designer opens them
    assert len(prs.slide_layouts) == 2


def test_cli_builds_a_saved_design(spec, tmp_path, capsys):
    design = tmp_path / "my.design.json"
    design.write_text(json.dumps(spec))
    out = tmp_path / "out.pptx"
    cli.main(["build", str(design), str(out)])
    assert "wrote" in capsys.readouterr().out
    assert [lay.name for lay in Presentation(out).slide_layouts] == ["Cover", "Figure"]


# -- importing and editing in place -----------------------------------------------------------


def test_import_reads_layouts_and_keeps_what_it_cannot_edit(rich_base):
    info = designer.import_template(rich_base)
    lay = next(lay for lay in info["layouts"] if lay["name"] == "Title and Content")
    kinds = {e["name"]: e["kind"] for e in lay["elements"]}
    assert kinds["Gradient band"] == "shape" and kinds["Mixed"] == "textbox"
    assert kinds["Dots"] == "preserved"
    band = next(e for e in lay["elements"] if e["name"] == "Gradient band")
    assert band["fill.type"] == "source" and band["fill.color"] == "#0B2545"
    assert lay["usedBySlides"] == 1


@pytest.mark.parametrize("keep", [True, False])
def test_unedited_import_round_trips_exactly(rich_base, keep):
    """Exporting imported layouts unchanged gives what python-pptx itself saves."""
    plain = io.BytesIO()
    Presentation(io.BytesIO(rich_base)).save(plain)
    info = designer.import_template(rich_base)
    out = designer.build(_import_spec(info, keepBuiltin=keep), rich_base)
    zp, zo = zipfile.ZipFile(plain), zipfile.ZipFile(io.BytesIO(out))
    assert set(zp.namelist()) == set(zo.namelist())
    for name in zp.namelist():
        if name.endswith((".xml", ".rels")):
            assert _c14n(zp.read(name)) == _c14n(zo.read(name)), name


def test_edits_touch_only_what_changed(rich_base):
    info = designer.import_template(rich_base)
    layouts = copy.deepcopy(info["layouts"])
    lay = next(lay for lay in layouts if lay["name"] == "Title and Content")
    part = lay["src"]["part"].lstrip("/")
    by_name = {e["name"]: e for e in lay["elements"]}
    by_name["Gradient band"]["y"] -= 0.3
    by_name["Mixed"]["font.name"] = "Georgia"
    out = designer.build(_import_spec(info, layouts, keepBuiltin=True), rich_base)
    before, after = _layout_shapes(rich_base, part), _layout_shapes(out, part)
    assert sorted(n for n in before if before[n] != after[n]) == ["Gradient band", "Mixed"]
    band = etree.fromstring(after["Gradient band"])
    assert band.find(".//a:gradFill", NS) is not None  # the gradient survives the move
    runs = etree.fromstring(after["Mixed"]).findall(".//a:r/a:rPr", NS)
    assert [(r.get("b"), r.get("i"), r.find("a:latin", NS).get("typeface")) for r in runs] == \
        [("1", None, "Georgia"), (None, "1", "Georgia")]  # per-run bold/italic kept


def test_duplicate_and_delete(rich_base):
    info = designer.import_template(rich_base)
    layouts = copy.deepcopy(info["layouts"])
    i = next(i for i, lay in enumerate(layouts) if lay["name"] == "Title and Content")
    layouts[i]["elements"] = [e for e in layouts[i]["elements"] if e["name"] != "Dots"]
    dup = copy.deepcopy(layouts[i])
    dup["name"] = "Dark copy"
    layouts.insert(i + 1, dup)
    out = designer.build(_import_spec(info, layouts, keepBuiltin=True), rich_base)
    prs = Presentation(io.BytesIO(out))
    by_name = {lay.name: lay for lay in prs.slide_layouts}
    for name in ("Title and Content", "Dark copy"):
        shapes = [s.name for s in by_name[name].shapes]
        assert "Dots" not in shapes and "Gradient band" in shapes
        ids = [s.shape_id for s in by_name[name].shapes]
        assert len(ids) == len(set(ids))
    assert prs.slides[0].slide_layout.name == "Title and Content"  # the base slide is kept


def test_odd_slide_size_is_not_nudged(rich_base):
    prs = Presentation(io.BytesIO(rich_base))
    prs.slide_width, prs.slide_height = 10080000, 7560000  # 28 x 21 cm: not whole points
    buf = io.BytesIO()
    prs.save(buf)
    info = designer.import_template(buf.getvalue())
    out = designer.build(_import_spec(info, keepBuiltin=True), buf.getvalue())
    assert Presentation(io.BytesIO(out)).slide_width == 10080000


# -- with unideck -----------------------------------------------------------------------------


def test_exported_template_drives_a_deck(spec, tmp_path):
    template = tmp_path / "designed.pptx"
    template.write_bytes(designer.build(spec))
    deck = Deck(tmp_path / "deck.pptx", template=template, title_layout="Cover", content_layout="Figure")
    deck.add_slide("title", title="Hello", subtitle="from the designer")
    figure = SlideTemplate.from_slide(template, 1, name="figure", names={"Caption": "caption"})
    assert [r.name for r in figure.regions] == ["image", "caption"]
    deck.add_slide_template(figure)
    deck.add_slide("figure", title="A figure", caption="Caption text")
    deck.save()
    assert [s.slide_layout.name for s in Presentation(tmp_path / "deck.pptx").slides] == ["Cover", "Figure"]


# -- server -----------------------------------------------------------------------------------


def test_server_serves_the_ui_and_builds(spec):
    httpd = make_server(port=0, quiet=True)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{httpd.server_address[1]}"
    try:
        page = urllib.request.urlopen(base + "/").read().decode()
        assert "Template Designer" in page
        schema = json.loads(urllib.request.urlopen(base + "/static/schema.json").read())
        assert "placeholder" in schema["kinds"]
        req = urllib.request.Request(base + "/api/build", data=json.dumps({"spec": spec}).encode(),
                                     headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req) as res:
            assert json.loads(res.headers["X-Template-Warnings"]) == []
            assert len(Presentation(io.BytesIO(res.read())).slide_layouts) == 2
        with pytest.raises(urllib.error.HTTPError) as err:
            urllib.request.urlopen(base + "/static/../builder.py")
        assert err.value.code == 404  # nothing outside static/ is served
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_launch_and_stop():
    url = designer.launch(port=0, open_browser=False)
    try:
        assert "Template Designer" in urllib.request.urlopen(url).read().decode()
        assert designer.launch(open_browser=False) == url  # a second call reuses it
    finally:
        designer.stop()


# -- saved backgrounds ------------------------------------------------------------------------

def _set_bg(owner, inner):
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls

    cSld = owner._element.cSld
    for old in cSld.findall("p:bg", NS):
        cSld.remove(old)
    cSld.insert(0, parse_xml(f"<p:bg {nsdecls('p', 'a', 'r')}>{inner}</p:bg>"))


@pytest.fixture
def client_file():
    """A 'client' file with a theme-linked gradient master, a picture, a theme background style
    (p:bgRef) and a pattern on layouts, and a slide with its own solid background."""
    import base64

    prs = Presentation()
    master = prs.slide_masters[0]
    lay = {layout.name: layout for layout in master.slide_layouts}
    _set_bg(master, '<p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"><a:lumMod val="50000"/>'
                    '</a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="accent1"/></a:gs></a:gsLst>'
                    '<a:lin ang="5400000" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr>')
    png = base64.b64decode(_png_data_url("teal", (160, 90)).split(",")[1])
    _, rId = lay["Title Slide"].part.get_or_add_image_part(io.BytesIO(png))
    _set_bg(lay["Title Slide"], f'<p:bgPr><a:blipFill><a:blip r:embed="{rId}"/><a:stretch><a:fillRect/></a:stretch>'
                                '</a:blipFill><a:effectLst/></p:bgPr>')
    _set_bg(lay["Title and Content"], '<p:bgRef idx="1003"><a:schemeClr val="accent2"/></p:bgRef>')
    _set_bg(lay["Section Header"], '<p:bgPr><a:pattFill prst="wdUpDiag"><a:fgClr><a:srgbClr val="D9E2F3"/></a:fgClr>'
                                   '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill><a:effectLst/></p:bgPr>')
    slide = prs.slides.add_slide(lay["Title Only"])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(0xFF, 0xF4, 0xE0)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), png


def _bg_of(blob, name):
    prs = Presentation(io.BytesIO(blob))
    owner = prs.slide_masters[0] if name == "master" else next(lo for lo in prs.slide_layouts if lo.name == name)
    return owner, owner._element.cSld.find("p:bg", NS)


def test_backgrounds_are_saved_and_reused_on_another_file(client_file, tmp_path):
    from unideck.designer import design as td

    data, png = client_file
    d = td.new_design("Reuse", 10, 7.5)
    added = td.add_backgrounds(d, data, "client.pptx")
    kinds = {e["name"]: e["kind"] for e in d["backgrounds"].values()}
    assert sorted(added.values()) == sorted(kinds) and kinds == {
        "Slide master 1": "gradient", "Title Slide": "picture", "Title and Content": "gradient",
        "Section Header": "pattern", "Slide 1": "solid"}
    d["masterBackground"] = td.background_id(d, "Slide master 1")
    d["layouts"] = [td.new_layout(n, background=td.background_id(d, n))
                    for n in ("Title Slide", "Title and Content", "Section Header")] + [td.new_layout("Plain")]
    path = td.save_design(d, tmp_path / "reuse.design.json")       # the JSON carries everything
    blob, warnings = td.build_design(td.load_design(path))
    assert warnings == []
    # -- no base: the self-contained copies, with theme colors and the theme style resolved --
    owner, bg = _bg_of(blob, "Title and Content")
    assert bg.find("p:bgPr/a:gradFill", NS) is not None and bg.find(".//a:schemeClr", NS) is None
    owner, bg = _bg_of(blob, "Title Slide")
    assert owner.part.related_part(bg.find(".//a:blip", NS).get(
        "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")).blob == png
    assert _bg_of(blob, "Section Header")[1].find("p:bgPr/a:pattFill", NS) is not None
    assert _bg_of(blob, "master")[1].find("p:bgPr/a:gradFill/a:gsLst/a:gs/a:srgbClr", NS) is not None
    assert _bg_of(blob, "Plain")[1] is None                          # inherits the master's


def test_saved_background_is_exact_on_its_own_file(client_file):
    from unideck.designer import design as td

    data, _ = client_file
    d = td.design_from_file(data, "client.pptx", ["Title Only"])
    d["layouts"].append(td.new_layout("Agenda", background=td.background_id(d, "Title and Content")))
    blob, _ = td.build_design(d)
    _, bg = _bg_of(blob, "Agenda")
    assert bg.find("p:bgRef", NS) is not None                        # same file: kept theme-linked
    _, orig = _bg_of(data, "Title and Content")
    assert etree.tostring(bg, method="c14n", exclusive=True) == etree.tostring(orig, method="c14n", exclusive=True)


def test_imported_layout_rebuilt_on_another_base_keeps_its_background(client_file):
    data, _ = client_file
    info = designer.import_template(data)
    lay = copy.deepcopy(next(lo for lo in info["layouts"] if lo["name"] == "Section Header"))
    del lay["src"]                                                    # as "Add to current design" from another file
    lay["elements"] = [e for e in lay["elements"] if e["kind"] != "preserved"]
    for e in lay["elements"]:
        e.pop("src", None)
    assert lay["bg.type"] == "source" and lay["bg.library"]
    spec = {"slide": {"width": 10, "height": 7.5}, "output": {"samples": False}, "layouts": [lay],
            "backgrounds": info["backgrounds"], "assets": info["assets"]}
    _, bg = _bg_of(designer.build(spec), "Section Header")
    assert bg.find("p:bgPr/a:pattFill", NS) is not None


def test_missing_saved_background_warns():
    from unideck.designer import design as td

    d = td.new_design()
    d["layouts"] = [td.new_layout("X", background="bg-nope")]
    _, warnings = td.build_design(d)
    assert any("saved background" in w for w in warnings)


def test_same_theme_reference_under_two_themes_is_two_backgrounds():
    from unideck.designer import design as td

    def file_with_accent1(hex_):
        prs = Presentation()
        master = prs.slide_masters[0]
        _set_bg(master, '<p:bgRef idx="1001"><a:schemeClr val="accent1"/></p:bgRef>')
        theme = next(r.target_part for r in master.part.rels.values() if r.reltype.endswith("/theme"))
        root = etree.fromstring(theme.blob)
        root.find(".//a:clrScheme/a:accent1/a:srgbClr", NS).set("val", hex_)
        theme._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        buf = io.BytesIO()
        prs.save(buf)
        return buf.getvalue()

    d = td.new_design()
    td.add_backgrounds(d, file_with_accent1("FF0000"), "red.pptx")
    td.add_backgrounds(d, file_with_accent1("0000FF"), "blue.pptx")
    masters = [e for e in d["backgrounds"].values() if e["where"] == "master"]
    assert sorted(e["source"] for e in masters) == ["blue.pptx", "red.pptx"]
    assert {e["color"].upper() for e in masters} == {"#FF0000", "#0000FF"}
