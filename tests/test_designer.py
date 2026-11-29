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
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

import unideck.designer as designer
from unideck import Deck, SlideTemplate
from unideck.designer import cli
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
