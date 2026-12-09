"""Build a .pptx/.potx template from a Template Designer spec (JSON).

The spec is produced by the browser UI (see ``static/app.js``) and described by
``static/schema.json``. Each designed layout becomes a real *slide layout* on the slide
master, so slides created from it in PowerPoint inherit its placeholders and formatting.

- ``placeholder`` elements become layout placeholders (``p:ph``). Text formatting is
  written to the placeholder's ``a:lstStyle`` (level 1) and ``a:bodyPr``, which is
  where slides inherit it from.
- ``textbox``, ``shape``, ``line`` and ``picture`` elements are fixed decoration
  that shows on every slide using the layout.

Usage as a library::

    from unideck.designer.builder import build
    pptx_bytes = build(spec_dict, base_template_bytes=None)
"""

from __future__ import annotations

import base64
import copy
import io
import json
import os
import re
import uuid
import zipfile
from typing import Any

from lxml import etree

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import CONTENT_TYPE as CT
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.oxml.shapes.autoshape import CT_Shape
from pptx.oxml.shapes.connector import CT_Connector
from pptx.parts.image import ImagePart
from pptx.oxml.shapes.picture import CT_Picture
from pptx.oxml.text import CT_TextBody
from pptx.parts.slide import SlideLayoutPart
from pptx.shapes.autoshape import Shape
from pptx.shapes.connector import Connector
from pptx.shapes.picture import Picture
from pptx.util import Emu, Pt

from . import reader

HERE = os.path.dirname(os.path.abspath(__file__))
SCHEMA_PATH = os.path.join(HERE, "static", "schema.json")

EMU_PER_INCH = 914400

PH_TYPES = {
    "title": PP_PLACEHOLDER.TITLE,
    "ctrTitle": PP_PLACEHOLDER.CENTER_TITLE,
    "subTitle": PP_PLACEHOLDER.SUBTITLE,
    "body": PP_PLACEHOLDER.BODY,
    "obj": PP_PLACEHOLDER.OBJECT,
    "pic": PP_PLACEHOLDER.PICTURE,
    "tbl": PP_PLACEHOLDER.TABLE,
    "chart": PP_PLACEHOLDER.CHART,
    "dt": PP_PLACEHOLDER.DATE,
    "ftr": PP_PLACEHOLDER.FOOTER,
    "sldNum": PP_PLACEHOLDER.SLIDE_NUMBER,
}
TITLE_PH_TYPES = {"title", "ctrTitle"}
FOOTER_PH_IDX = {"dt": 10, "ftr": 11, "sldNum": 12}

DASH_STYLES = {
    "solid": MSO_LINE.SOLID,
    "sysDot": MSO_LINE.ROUND_DOT,
    "sysDash": MSO_LINE.SQUARE_DOT,
    "dash": MSO_LINE.DASH,
    "dashDot": MSO_LINE.DASH_DOT,
    "lgDash": MSO_LINE.LONG_DASH,
    "lgDashDot": MSO_LINE.LONG_DASH_DOT,
}

LAYOUT_XML = (
    "<p:sldLayout %s preserve=\"1\" userDrawn=\"1\">"
    "<p:cSld><p:spTree>"
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    "<p:grpSpPr><a:xfrm>"
    '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
    "</a:xfrm></p:grpSpPr>"
    "</p:spTree></p:cSld>"
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
    "</p:sldLayout>"
) % nsdecls("a", "p", "r")


class SpecError(ValueError):
    """Raised for a spec the builder cannot turn into a valid template."""


# ------------------------------------------------------------------------------------------
# schema / spec normalisation
# ------------------------------------------------------------------------------------------


def load_schema() -> dict[str, Any]:
    with open(SCHEMA_PATH, encoding="utf-8") as f:
        return json.load(f)


def default_key(el: dict[str, Any]) -> str:
    if el.get("kind") == "placeholder":
        return "ph:" + str(el.get("ph.type", "body"))
    return str(el.get("kind"))


def field_default(field: dict[str, Any], el: dict[str, Any]) -> Any:
    d = field.get("default")
    if not isinstance(d, dict):
        return d
    for k in (default_key(el), el.get("kind"), "*"):
        if k in d:
            return d[k]
    return None


def normalize_element(el: dict[str, Any], schema: dict[str, Any]) -> dict[str, Any]:
    """Return a copy of `el` with every schema field for its kind present."""
    out = dict(el)
    kind = out.get("kind")
    if kind not in schema["kinds"]:
        raise SpecError(f"unknown element kind {kind!r}")
    for field in schema["fields"]:
        kinds = field["kinds"]
        if "*" in kinds or kind in kinds:
            if field["key"] not in out or out[field["key"]] is None:
                out[field["key"]] = field_default(field, out)
    return out


def _blank(v: Any) -> bool:
    return v is None or v == ""


def _num(v: Any) -> float | None:
    if _blank(v):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _tri(v: Any) -> bool | None:
    """Tri-state: '' / None -> inherit, else bool."""
    if _blank(v):
        return None
    if isinstance(v, str):
        return v.lower() in ("true", "1", "on", "yes")
    return bool(v)


def _hex(v: Any) -> str | None:
    if _blank(v):
        return None
    s = str(v).strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if not re.fullmatch(r"[0-9a-fA-F]{6}", s):
        raise SpecError(f"invalid color {v!r}")
    return s.upper()


def _emu(inches: Any) -> int:
    n = _num(inches)
    return int(round((n or 0.0) * EMU_PER_INCH))


def decode_data_url(data_url: str) -> bytes:
    if not data_url:
        raise SpecError("empty image")
    if data_url.startswith("data:"):
        _, _, payload = data_url.partition(",")
        return base64.b64decode(payload)
    return base64.b64decode(data_url)


# ------------------------------------------------------------------------------------------
# XML helpers for text formatting
# ------------------------------------------------------------------------------------------


def _sub(parent: etree._Element, tag: str, **attrs: Any) -> etree._Element:
    el = etree.SubElement(parent, qn(tag))
    for k, v in attrs.items():
        el.set(k, str(v))
    return el


def _solid_fill(parent: etree._Element, hex_: str, alpha_pct: float | None = None):
    fill = _sub(parent, "a:solidFill")
    clr = _sub(fill, "a:srgbClr", val=hex_)
    if alpha_pct is not None and alpha_pct < 100:
        _sub(clr, "a:alpha", val=int(round(alpha_pct * 1000)))
    return fill


# -- outline levels 2-5 step the font size down like PowerPoint's default master (32/28/24/20/20)
LEVEL_SIZE_SCALE = (1.0, 0.875, 0.75, 0.625, 0.625)
LEVEL_STEP_IN = 0.375  # -- minimum extra left margin per outline level
MULTI_LEVEL_PH_TYPES = {"body", "obj", "subTitle"}


def build_rpr(el: dict[str, Any], tag: str, level: int = 0) -> etree._Element | None:
    """Return an `a:rPr`/`a:defRPr`/`a:endParaRPr` element, or None if nothing is set.

    `level` is the 0-based outline level; it scales an explicit font size.
    """
    attrs: dict[str, str] = {}
    size = _num(el.get("font.size"))
    if size:
        size = max(1.0, size * LEVEL_SIZE_SCALE[min(level, 4)])
        attrs["sz"] = str(int(round(size * 100)))
    for key, attr in (("font.bold", "b"), ("font.italic", "i")):
        t = _tri(el.get(key))
        if t is not None:
            attrs[attr] = "1" if t else "0"
    u = _tri(el.get("font.underline"))
    if u is not None:
        attrs["u"] = "sng" if u else "none"
    s = _tri(el.get("font.strike"))
    if s is not None:
        attrs["strike"] = "sngStrike" if s else "noStrike"
    caps = el.get("font.caps")
    if caps in ("none", "all", "small"):
        attrs["cap"] = caps
    spc = _num(el.get("font.spacing"))
    if spc is not None:
        attrs["spc"] = str(int(round(spc * 100)))
    color = _hex(el.get("font.color"))
    name = (el.get("font.name") or "").strip()

    if not attrs and not color and not name and tag != "a:rPr":
        return None
    rpr = etree.Element(qn(tag))
    rpr.set("lang", "en-US")
    for k, v in attrs.items():
        rpr.set(k, v)
    # -- child order per CT_TextCharacterProperties: ln, fill, effect, highlight, uLn..., latin, ea, cs
    if color:
        _solid_fill(rpr, color)
    if name:
        _sub(rpr, "a:latin", typeface=name)
        _sub(rpr, "a:cs", typeface=name)
    return rpr


def build_ppr(el: dict[str, Any], tag: str, level: int = 0) -> etree._Element | None:
    """Return an `a:pPr`/`a:lvlNpPr` element carrying paragraph + bullet settings.

    `level` is the 0-based outline level; deeper levels get a larger left margin.
    """
    ppr = etree.Element(qn(tag))
    algn = el.get("para.align")
    if algn in ("l", "ctr", "r", "just"):
        ppr.set("algn", algn)

    btype = el.get("bullet.type") or ""
    indent = _num(el.get("bullet.indent"))
    if btype == "none" and indent is None:
        indent = 0.0
    if indent is not None:
        step = max(indent, LEVEL_STEP_IN)
        ppr.set("marL", str(_emu(indent + level * step)))
        ppr.set("indent", str(-_emu(indent)))

    # -- child order: lnSpc, spcBef, spcAft, buClr, buSz, buFont, bu*, tabLst, defRPr
    ls = _num(el.get("para.lineSpacing"))
    if ls:
        _sub(_sub(ppr, "a:lnSpc"), "a:spcPct", val=int(round(ls * 100000)))
    for key, tag_ in (("para.spaceBefore", "a:spcBef"), ("para.spaceAfter", "a:spcAft")):
        v = _num(el.get(key))
        if v is not None:
            _sub(_sub(ppr, tag_), "a:spcPts", val=int(round(v * 100)))

    if btype in ("char", "number"):
        bclr = _hex(el.get("bullet.color"))
        if bclr:
            _sub(_sub(ppr, "a:buClr"), "a:srgbClr", val=bclr)
    if btype == "none":
        _sub(ppr, "a:buNone")
    elif btype == "char":
        char = (el.get("bullet.char") or "•")[:1]
        _sub(ppr, "a:buFont", typeface="Arial")
        _sub(ppr, "a:buChar", char=char)
    elif btype == "number":
        _sub(ppr, "a:buAutoNum", type=el.get("bullet.number") or "arabicPeriod")

    if len(ppr) == 0 and not ppr.attrib:
        return None
    return ppr


def apply_body_pr(txBody: etree._Element, el: dict[str, Any]) -> None:
    bodyPr = txBody.find(qn("a:bodyPr"))
    if bodyPr is None:
        bodyPr = etree.Element(qn("a:bodyPr"))
        txBody.insert(0, bodyPr)
    for key, attr in (
        ("frame.marginL", "lIns"),
        ("frame.marginR", "rIns"),
        ("frame.marginT", "tIns"),
        ("frame.marginB", "bIns"),
    ):
        v = _num(el.get(key))
        if v is not None:
            bodyPr.set(attr, str(_emu(v)))
    anchor = el.get("frame.anchor")
    if anchor in ("t", "ctr", "b"):
        bodyPr.set("anchor", anchor)
    wrap = _tri(el.get("frame.wrap"))
    if wrap is not None:
        bodyPr.set("wrap", "square" if wrap else "none")
    vert = el.get("frame.vert")
    if vert in ("horz", "vert", "vert270"):
        bodyPr.set("vert", vert)
    autofit = el.get("frame.autofit")
    if autofit in ("none", "shrink", "resize"):
        for child in list(bodyPr):
            if child.tag in (qn("a:noAutofit"), qn("a:normAutofit"), qn("a:spAutoFit")):
                bodyPr.remove(child)
        tag = {"none": "a:noAutofit", "shrink": "a:normAutofit", "resize": "a:spAutoFit"}[autofit]
        # -- autofit goes after optional a:prstTxWarp, before everything else
        idx = 1 if bodyPr.find(qn("a:prstTxWarp")) is not None else 0
        bodyPr.insert(idx, etree.Element(qn(tag)))


def set_paragraphs(
    txBody: etree._Element, lines: list[str], el: dict[str, Any], run_props: bool, field: str | None = None
) -> None:
    """Replace the paragraphs of `txBody` with `lines`.

    `run_props` writes paragraph and run formatting directly (fixed text boxes). For layout
    placeholders the formatting lives in lstStyle instead, so only the text is written.
    `field` makes each paragraph an `a:fld` of that type (slide number / date).
    """
    for p in txBody.findall(qn("a:p")):
        txBody.remove(p)
    if not lines:
        lines = [""]
    for raw in lines:
        # -- leading tabs set the outline level (Tab in the designer's text fields) --
        line = raw.lstrip("\t")
        level = min(len(raw) - len(line), 4)
        p = _sub(txBody, "a:p")
        ppr = build_ppr(el, "a:pPr", level) if run_props else None
        if level:
            if ppr is None:
                ppr = etree.Element(qn("a:pPr"))
            ppr.set("lvl", str(level))
        if ppr is not None:
            p.append(ppr)
        plain = etree.Element(qn("a:rPr"), lang="en-US")
        if field:
            fld = _sub(p, "a:fld", id="{%s}" % str(uuid.uuid4()).upper(), type=field)
            fld.append(build_rpr(el, "a:rPr", level) if run_props else plain)
            _sub(fld, "a:t").text = line
        elif line:
            r = _sub(p, "a:r")
            r.append(build_rpr(el, "a:rPr", level) if run_props else plain)
            _sub(r, "a:t").text = line
        end = build_rpr(el, "a:endParaRPr", level) if run_props else None
        if end is not None:
            p.append(end)


def set_lst_style(txBody: etree._Element, el: dict[str, Any]) -> None:
    """Write the placeholder's text defaults to `a:lstStyle`, where slides inherit them from.

    Body-like placeholders get all five outline levels so indented (Tab) paragraphs keep the
    same font, color and bullet style instead of falling back to the master's.
    """
    lst = txBody.find(qn("a:lstStyle"))
    if lst is None:
        lst = etree.Element(qn("a:lstStyle"))
        txBody.insert(1, lst)
    for child in list(lst):
        lst.remove(child)
    levels = 5 if el.get("ph.type") in MULTI_LEVEL_PH_TYPES else 1
    for level in range(levels):
        tag = f"a:lvl{level + 1}pPr"
        ppr = build_ppr(el, tag, level)
        rpr = build_rpr(el, "a:defRPr", level)
        if ppr is None and rpr is None:
            return
        if ppr is None:
            ppr = etree.Element(qn(tag))
        if rpr is not None:
            ppr.append(rpr)
        lst.append(ppr)


# ------------------------------------------------------------------------------------------
# shape-level formatting (spPr) via python-pptx proxies
# ------------------------------------------------------------------------------------------


FILL_LOCALS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")


def apply_fill(shape, el: dict[str, Any], replace: bool = False) -> None:
    """Write the fill fields. `replace` also clears an existing fill for 'default'.

    'source' (a gradient/picture fill read from a file) is left alone when editing in place;
    for a newly built shape it falls back to a solid fill in the approximated color.
    """
    ftype = el.get("fill.type")
    sp_pr = shape._element.spPr
    if ftype == "default" and replace:
        for child in list(sp_pr):
            if etree.QName(child).localname in FILL_LOCALS:
                sp_pr.remove(child)
        return
    if ftype == "source":
        if replace or _blank(el.get("fill.color")):
            return
        ftype = "solid"
    if ftype == "none":
        shape.fill.background()
    elif ftype == "solid":
        color = _hex(el.get("fill.color")) or "FFFFFF"
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(color)
        transparency = _num(el.get("fill.transparency")) or 0.0
        if transparency > 0:
            srgb = shape._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
            _sub(srgb, "a:alpha", val=int(round((100 - min(transparency, 100)) * 1000)))


def apply_line(shape, el: dict[str, Any], replace: bool = False) -> None:
    ltype = el.get("line.type")
    if ltype == "default" and replace:
        ln = shape._element.spPr.find(qn("a:ln"))
        if ln is not None:
            for child in list(ln):
                if etree.QName(child).localname in FILL_LOCALS:
                    ln.remove(child)
        return
    if ltype == "source":
        if replace or _blank(el.get("line.color")):
            return
        ltype = "solid"
    if ltype == "none":
        shape.line.fill.background()
    elif ltype == "solid":
        line = shape.line
        line.fill.solid()
        line.color.rgb = RGBColor.from_string(_hex(el.get("line.color")) or "000000")
        width = _num(el.get("line.width"))
        if width is not None:
            line.width = Pt(width)
        dash = el.get("line.dash") or "solid"
        line.dash_style = DASH_STYLES.get(dash, MSO_LINE.SOLID)


def apply_arrows(cxn_shape, el: dict[str, Any]) -> None:
    head, tail = el.get("line.headEnd") or "none", el.get("line.tailEnd") or "none"
    if head == "none" and tail == "none":
        return
    ln = cxn_shape._element.spPr.get_or_add_ln()
    # -- headEnd/tailEnd come after fill, prstDash and join, before extLst
    for tag, val in (("a:headEnd", head), ("a:tailEnd", tail)):
        if val != "none":
            end = etree.Element(qn(tag), type=val, w="med", len="med")
            ext = ln.find(qn("a:extLst"))
            if ext is not None:
                ext.addprevious(end)
            else:
                ln.append(end)


def set_geometry(shape, el: dict[str, Any]) -> None:
    shape.left, shape.top = Emu(_emu(el.get("x"))), Emu(_emu(el.get("y")))
    shape.width, shape.height = Emu(max(_emu(el.get("w")), 0)), Emu(max(_emu(el.get("h")), 0))
    rot = _num(el.get("rotation")) or 0.0
    if rot % 360:
        shape.rotation = rot % 360


# ------------------------------------------------------------------------------------------
# element writers
# ------------------------------------------------------------------------------------------


def _text_lines(value: Any) -> list[str]:
    return str(value or "").replace("\r\n", "\n").split("\n")


def add_placeholder(layout, spTree, el, shape_id: int, idx: int) -> None:
    ph_key = el.get("ph.type") or "body"
    if ph_key not in PH_TYPES:
        raise SpecError(f"unknown placeholder type {ph_key!r}")
    name = el.get("name") or f"{ph_key} placeholder {shape_id - 1}"
    sp = CT_Shape.new_placeholder_sp(shape_id, name, PH_TYPES[ph_key], "horz", "full", idx)
    ph = sp.nvSpPr.nvPr.ph
    prompt = el.get("ph.prompt")
    if not _blank(prompt) and ph_key not in ("dt", "sldNum", "ftr"):
        ph.set("hasCustomPrompt", "1")
    if sp.txBody is None:
        sp.append(CT_TextBody.new_p_txBody())
    spTree.append(sp)

    shape = Shape(sp, layout.shapes)
    set_geometry(shape, el)
    apply_fill(shape, el)
    apply_line(shape, el)

    txBody = sp.txBody
    apply_body_pr(txBody, el)
    set_lst_style(txBody, el)
    field = {"sldNum": "slidenum", "dt": "datetime1"}.get(ph_key)
    set_paragraphs(txBody, _text_lines(prompt), el, run_props=False, field=field)
    return sp


def add_text_shape(layout, spTree, el, shape_id: int) -> None:
    kind = el["kind"]
    x, y, w, h = (_emu(el.get(k)) for k in ("x", "y", "w", "h"))
    if kind == "textbox":
        name = el.get("name") or f"TextBox {shape_id - 1}"
        sp = CT_Shape.new_textbox_sp(shape_id, name, x, y, w, h)
    else:
        name = el.get("name") or f"Shape {shape_id - 1}"
        prst = el.get("shape.type") or "rect"
        if not re.fullmatch(r"[A-Za-z0-9]+", prst):
            raise SpecError(f"invalid shape type {prst!r}")
        sp = CT_Shape.new_autoshape_sp(shape_id, name, prst, x, y, w, h)
    spTree.append(sp)

    shape = Shape(sp, layout.shapes)
    set_geometry(shape, el)
    apply_fill(shape, el)
    apply_line(shape, el)
    if kind == "shape" and el.get("effects.shadow", "off") == "off":
        shape.shadow.inherit = False

    txBody = sp.txBody
    apply_body_pr(txBody, el)
    set_paragraphs(txBody, _text_lines(el.get("text.content")), el, run_props=True)
    fit_shrunk_text(layout, sp)
    return sp


def fit_shrunk_text(layout, sp) -> None:
    """Store how far a "shrink text on overflow" shape's text must shrink to fit.

    PowerPoint only works out the shrink (``normAutofit/@fontScale``) when the text is edited,
    so fixed text written with a bare ``<a:normAutofit/>`` overflows until someone types in it.
    The text is measured as unideck's renderer lays it out, with the steps ``Deck(overflow=
    "shrink")`` uses; with no fonts to measure with, the shape is left for PowerPoint to fit.
    """
    tx_body = sp.find(qn("p:txBody"))
    body_pr = tx_body.find(qn("a:bodyPr")) if tx_body is not None else None
    autofit = body_pr.find(qn("a:normAutofit")) if body_pr is not None else None
    if autofit is None:
        return
    for attr in ("fontScale", "lnSpcReduction"):
        autofit.attrib.pop(attr, None)
    if not "".join(t.text or "" for t in tx_body.iter(qn("a:t"))).strip():
        return
    from types import SimpleNamespace

    from ..deck import _FITS, _SHRINK_STEPS
    from ..draw import TextMeasure
    from ..render import RenderError

    prs = layout.part.package.presentation_part.presentation
    try:
        measure = TextMeasure(prs, SimpleNamespace(slide_layout=layout))  # -- only its layout is used
        if measure.overflow(sp, 1.0, 0.0) <= _FITS:
            return
        lo, hi = 0, len(_SHRINK_STEPS)  # -- the largest step that fits
        while lo < hi:
            mid = (lo + hi) // 2
            if measure.overflow(sp, *_SHRINK_STEPS[mid]) <= _FITS:
                hi = mid
            else:
                lo = mid + 1
    except RenderError:  # -- no fonts to measure with
        return
    scale, cut = _SHRINK_STEPS[min(lo, len(_SHRINK_STEPS) - 1)]
    autofit.set("fontScale", str(round(scale * 100000)))
    if cut:
        autofit.set("lnSpcReduction", str(round(cut * 100000)))


def add_line(layout, spTree, el, shape_id: int) -> None:
    x, y, w, h = (_emu(el.get(k)) for k in ("x", "y", "w", "h"))
    name = el.get("name") or f"Line {shape_id - 1}"
    cxn = CT_Connector.new_cxnSp(
        shape_id, name, "line", x, y, max(w, 0), max(h, 0),
        bool(el.get("line.flipH")), bool(el.get("line.flipV")),
    )
    spTree.append(cxn)
    shape = Connector(cxn, layout.shapes)
    apply_line(shape, el)
    apply_arrows(shape, el)
    return cxn


def add_picture(layout, spTree, el, shape_id: int) -> None:
    src = el.get("picture.src")
    if _blank(src):
        raise SpecError(f"picture {el.get('name') or shape_id} has no image")
    image_part, rId = layout.part.get_or_add_image_part(io.BytesIO(decode_data_url(src)))
    x, y, w, h = (_emu(el.get(k)) for k in ("x", "y", "w", "h"))
    name = el.get("name") or f"Picture {shape_id - 1}"
    desc = el.get("picture.alt") or image_part.desc or ""
    pic = CT_Picture.new_pic(shape_id, name, desc, rId, x, y, w, h)
    spTree.append(pic)
    shape = Picture(pic, layout.shapes)
    set_geometry(shape, el)
    for key, attr in (("crop.left", "crop_left"), ("crop.right", "crop_right"),
                      ("crop.top", "crop_top"), ("crop.bottom", "crop_bottom")):
        v = _num(el.get(key)) or 0.0
        if v:
            setattr(shape, attr, v / 100.0)
    apply_line(shape, el)
    return pic


# ------------------------------------------------------------------------------------------
# layouts
# ------------------------------------------------------------------------------------------


def _next_layout_id(prs) -> int:
    ids = [2147483648]
    for sldMasterId in prs.part._element.xpath("./p:sldMasterIdLst/p:sldMasterId"):
        ids.append(int(sldMasterId.get("id")))
    for master in prs.slide_masters:
        for sldLayoutId in master._element.xpath("./p:sldLayoutIdLst/p:sldLayoutId"):
            ids.append(int(sldLayoutId.get("id")))
    return max(ids) + 1


def set_background(layout, spec_layout: dict[str, Any]) -> None:
    bg_type = spec_layout.get("bg.type") or "master"
    if bg_type == "solid":
        fill = layout.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string(_hex(spec_layout.get("bg.color")) or "FFFFFF")
    elif bg_type == "picture":
        src = spec_layout.get("bg.image")
        if _blank(src):
            raise SpecError(f"layout {spec_layout.get('name')!r} has a picture background but no image")
        _, rId = layout.part.get_or_add_image_part(io.BytesIO(decode_data_url(src)))
        cSld = layout._element.cSld
        bg = cSld.find(qn("p:bg"))
        if bg is not None:
            cSld.remove(bg)
        bg = parse_xml(
            f"<p:bg {nsdecls('a', 'p', 'r')}><p:bgPr>"
            f'<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="{rId}"/><a:srcRect/>'
            f"<a:stretch><a:fillRect/></a:stretch></a:blipFill>"
            f"<a:effectLst/></p:bgPr></p:bg>"
        )
        cSld.insert(0, bg)


def assign_placeholder_indices(elements: list[dict[str, Any]], layout_name: str) -> list[int | None]:
    """Return a placeholder idx per element (None for non-placeholders)."""
    used: set[int] = set()
    out: list[int | None] = [None] * len(elements)
    titles = [e for e in elements if e["kind"] == "placeholder" and e.get("ph.type") in TITLE_PH_TYPES]
    if len(titles) > 1:
        raise SpecError(f"layout {layout_name!r} has more than one title placeholder; only one is allowed")
    for i, e in enumerate(elements):
        if e["kind"] != "placeholder":
            continue
        t = e.get("ph.type")
        if t in TITLE_PH_TYPES:
            out[i] = 0
            used.add(0)
        elif t in FOOTER_PH_IDX and FOOTER_PH_IDX[t] not in used:
            out[i] = FOOTER_PH_IDX[t]
            used.add(out[i])
    nxt = 1
    for i, e in enumerate(elements):
        if e["kind"] == "placeholder" and out[i] is None:
            while nxt in used or nxt in FOOTER_PH_IDX.values():
                nxt += 1
            out[i] = nxt
            used.add(nxt)
    return out


# ------------------------------------------------------------------------------------------
# layouts: creation, cloning and in-place editing of imported layouts
# ------------------------------------------------------------------------------------------

SHAPE_TAGS = reader.SHAPE_TAGS
GEOMETRY_KEYS = {"x", "y", "w", "h", "rotation", "line.flipH", "line.flipV"}
PPR_ORDER = ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx",
             "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"]
RPR_ORDER = ["ln", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "effectLst", "effectDag",
             "highlight", "uLnTx", "uLn", "uFillTx", "uFill", "latin", "ea", "cs", "sym", "hlinkClick",
             "hlinkMouseOver", "rtl", "extLst"]
LN_ORDER = ["noFill", "solidFill", "gradFill", "pattFill", "prstDash", "custDash", "round", "bevel", "miter",
            "headEnd", "tailEnd", "extLst"]
BODYPR_ORDER = ["prstTxWarp", "noAutofit", "normAutofit", "spAutoFit", "scene3d", "sp3d", "flatTx", "extLst"]
LST_ORDER = ["defPPr"] + [f"lvl{i}pPr" for i in range(1, 10)] + ["extLst"]


def _local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _insert_ordered(parent, child, order: list[str]) -> None:
    idx = order.index(_local(child))
    for existing in parent:
        name = _local(existing)
        if name in order and order.index(name) > idx:
            existing.addprevious(child)
            return
    parent.append(child)


def _remove(parent, *names: str) -> None:
    for child in list(parent):
        if _local(child) in names:
            parent.remove(child)


def _set_attr(el, attr: str, value: str | None) -> None:
    if value is None:
        el.attrib.pop(attr, None)
    else:
        el.set(attr, value)


def update_rpr(rpr, el: dict[str, Any], keys: set[str], level: int = 0) -> None:
    """Rewrite only the font fields in `keys` on an existing rPr/defRPr/endParaRPr."""
    if "font.size" in keys:
        size = _num(el.get("font.size"))
        _set_attr(rpr, "sz", str(int(round(max(1.0, size * LEVEL_SIZE_SCALE[min(level, 4)]) * 100))) if size else None)
    for key, attr in (("font.bold", "b"), ("font.italic", "i")):
        if key in keys:
            t = _tri(el.get(key))
            _set_attr(rpr, attr, None if t is None else "1" if t else "0")
    if "font.underline" in keys:
        t = _tri(el.get("font.underline"))
        _set_attr(rpr, "u", None if t is None else "sng" if t else "none")
    if "font.strike" in keys:
        t = _tri(el.get("font.strike"))
        _set_attr(rpr, "strike", None if t is None else "sngStrike" if t else "noStrike")
    if "font.caps" in keys:
        caps = el.get("font.caps")
        _set_attr(rpr, "cap", caps if caps in ("none", "all", "small") else None)
    if "font.spacing" in keys:
        spc = _num(el.get("font.spacing"))
        _set_attr(rpr, "spc", None if spc is None else str(int(round(spc * 100))))
    if "font.color" in keys:
        _remove(rpr, *FILL_LOCALS)
        color = _hex(el.get("font.color"))
        if color:
            fill = etree.Element(qn("a:solidFill"))
            _sub(fill, "a:srgbClr", val=color)
            _insert_ordered(rpr, fill, RPR_ORDER)
    if "font.name" in keys:
        _remove(rpr, "latin", "cs")
        name = (el.get("font.name") or "").strip()
        if name:
            for tag in ("a:latin", "a:cs"):
                _insert_ordered(rpr, etree.Element(qn(tag), typeface=name), RPR_ORDER)


def update_ppr(ppr, el: dict[str, Any], keys: set[str], level: int = 0) -> None:
    """Rewrite only the paragraph/bullet fields in `keys` on an existing pPr/lvlNpPr."""
    if "para.align" in keys:
        algn = el.get("para.align")
        _set_attr(ppr, "algn", algn if algn in ("l", "ctr", "r", "just") else None)
    if "para.lineSpacing" in keys:
        _remove(ppr, "lnSpc")
        ls = _num(el.get("para.lineSpacing"))
        if ls:
            node = etree.Element(qn("a:lnSpc"))
            _sub(node, "a:spcPct", val=int(round(ls * 100000)))
            _insert_ordered(ppr, node, PPR_ORDER)
    for key, tag in (("para.spaceBefore", "spcBef"), ("para.spaceAfter", "spcAft")):
        if key in keys:
            _remove(ppr, tag)
            v = _num(el.get(key))
            if v is not None:
                node = etree.Element(qn("a:" + tag))
                _sub(node, "a:spcPts", val=int(round(v * 100)))
                _insert_ordered(ppr, node, PPR_ORDER)
    btype = el.get("bullet.type") or ""
    if keys & {"bullet.type", "bullet.indent"}:
        indent = _num(el.get("bullet.indent"))
        if btype == "none" and indent is None:
            indent = 0.0
        if indent is None:
            if "bullet.indent" in keys:
                _set_attr(ppr, "marL", None)
                _set_attr(ppr, "indent", None)
        else:
            step = max(indent, LEVEL_STEP_IN)
            ppr.set("marL", str(_emu(indent + level * step)))
            ppr.set("indent", str(-_emu(indent)))
    if keys & {"bullet.type", "bullet.char", "bullet.number", "bullet.color"}:
        _remove(ppr, "buClrTx", "buClr", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip")
        new = []
        if btype in ("char", "number") and _hex(el.get("bullet.color")):
            clr = etree.Element(qn("a:buClr"))
            _sub(clr, "a:srgbClr", val=_hex(el.get("bullet.color")))
            new.append(clr)
        if btype == "none":
            new.append(etree.Element(qn("a:buNone")))
        elif btype == "char":
            new.append(etree.Element(qn("a:buFont"), typeface="Arial"))
            new.append(etree.Element(qn("a:buChar"), char=(el.get("bullet.char") or "•")[:1]))
        elif btype == "number":
            new.append(etree.Element(qn("a:buAutoNum"), type=el.get("bullet.number") or "arabicPeriod"))
        for node in new:
            _insert_ordered(ppr, node, PPR_ORDER)


def update_body_pr(tx_body, el: dict[str, Any], keys: set[str]) -> None:
    body_pr = tx_body.find(qn("a:bodyPr"))
    if body_pr is None:
        body_pr = etree.Element(qn("a:bodyPr"))
        tx_body.insert(0, body_pr)
    for key, attr in (("frame.marginL", "lIns"), ("frame.marginR", "rIns"), ("frame.marginT", "tIns"),
                      ("frame.marginB", "bIns")):
        if key in keys:
            v = _num(el.get(key))
            _set_attr(body_pr, attr, None if v is None else str(_emu(v)))
    if "frame.anchor" in keys:
        a = el.get("frame.anchor")
        _set_attr(body_pr, "anchor", a if a in ("t", "ctr", "b") else None)
    if "frame.wrap" in keys:
        w = _tri(el.get("frame.wrap"))
        _set_attr(body_pr, "wrap", None if w is None else "square" if w else "none")
    if "frame.vert" in keys:
        v = el.get("frame.vert")
        _set_attr(body_pr, "vert", v if v in ("horz", "vert", "vert270") else None)
    if "frame.autofit" in keys:
        _remove(body_pr, "noAutofit", "normAutofit", "spAutoFit")
        tag = {"none": "a:noAutofit", "shrink": "a:normAutofit", "resize": "a:spAutoFit"}.get(el.get("frame.autofit"))
        if tag:
            _insert_ordered(body_pr, etree.Element(qn(tag)), BODYPR_ORDER)


FONT_KEYS = {"font.name", "font.size", "font.color", "font.bold", "font.italic", "font.underline",
             "font.strike", "font.caps", "font.spacing"}
PARA_KEYS = {"para.align", "para.lineSpacing", "para.spaceBefore", "para.spaceAfter", "bullet.type",
             "bullet.char", "bullet.number", "bullet.color", "bullet.indent"}
FRAME_KEYS = {"frame.anchor", "frame.wrap", "frame.autofit", "frame.vert", "frame.marginL", "frame.marginR",
              "frame.marginT", "frame.marginB"}
FIT_KEYS = {"text.content", "w", "h", "shape.type"}  # -- besides font, paragraph and frame
FILL_KEYS = {"fill.type", "fill.color", "fill.transparency"}
LINE_KEYS = {"line.type", "line.color", "line.width", "line.dash"}
ARROW_KEYS = {"line.headEnd", "line.tailEnd"}


def update_lst_style(tx_body, el: dict[str, Any], keys: set[str]) -> None:
    """Placeholder text defaults: rewrite changed fields on lstStyle levels 1 (to 5)."""
    fkeys, pkeys = keys & FONT_KEYS, keys & PARA_KEYS
    if not (fkeys or pkeys):
        return
    lst = tx_body.find(qn("a:lstStyle"))
    if lst is None:
        lst = etree.Element(qn("a:lstStyle"))
        body_pr = tx_body.find(qn("a:bodyPr"))
        (body_pr.addnext(lst) if body_pr is not None else tx_body.insert(0, lst))
    levels = 5 if el.get("ph.type") in MULTI_LEVEL_PH_TYPES else 1
    for level in range(levels):
        tag = f"lvl{level + 1}pPr"
        ppr = lst.find(qn("a:" + tag))
        if ppr is None:
            ppr = etree.Element(qn("a:" + tag))
            _insert_ordered(lst, ppr, LST_ORDER)
        update_ppr(ppr, el, pkeys, level)
        if fkeys:
            def_rpr = ppr.find(qn("a:defRPr"))
            if def_rpr is None:
                def_rpr = etree.Element(qn("a:defRPr"))
                _insert_ordered(ppr, def_rpr, PPR_ORDER)
            update_rpr(def_rpr, el, fkeys, level)
            if not def_rpr.attrib and len(def_rpr) == 0:
                ppr.remove(def_rpr)
        if not ppr.attrib and len(ppr) == 0:
            lst.remove(ppr)


def update_runs(tx_body, el: dict[str, Any], keys: set[str]) -> None:
    """Fixed text: apply changed font/paragraph fields to every paragraph and run."""
    fkeys, pkeys = keys & FONT_KEYS, keys & PARA_KEYS
    for p in tx_body.findall(qn("a:p")):
        ppr = p.find(qn("a:pPr"))
        level = int(ppr.get("lvl", "0")) if ppr is not None else 0
        if pkeys:
            if ppr is None:
                ppr = etree.Element(qn("a:pPr"))
                p.insert(0, ppr)
            update_ppr(ppr, el, pkeys, level)
        if fkeys:
            for node in p:
                if _local(node) in ("r", "fld"):
                    rpr = node.find(qn("a:rPr"))
                    if rpr is None:
                        rpr = etree.Element(qn("a:rPr"), lang="en-US")
                        node.insert(0, rpr)
                    update_rpr(rpr, el, fkeys, level)
            end = p.find(qn("a:endParaRPr"))
            if end is not None:
                update_rpr(end, el, fkeys, level)


def _xfrm(xml, create: bool = True):
    tag = _local(xml)
    if tag == "grpSp":
        parent = xml.find(qn("p:grpSpPr"))
    elif tag == "graphicFrame":
        return xml.find(qn("p:xfrm"))
    else:
        parent = xml.find(qn("p:spPr"))
    if parent is None:
        return None
    xfrm = parent.find(qn("a:xfrm"))
    if xfrm is None and create:
        xfrm = etree.Element(qn("a:xfrm"))
        parent.insert(0, xfrm)
    return xfrm


def update_geometry(xml, el: dict[str, Any], keys: set[str]) -> None:
    xfrm = _xfrm(xml)
    if xfrm is None:
        return
    if keys & {"x", "y", "w", "h"}:
        off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
        if off is None:
            off = etree.Element(qn("a:off"))
            xfrm.insert(0, off)
        if ext is None:
            ext = etree.Element(qn("a:ext"))
            off.addnext(ext)
        off.set("x", str(_emu(el.get("x"))))
        off.set("y", str(_emu(el.get("y"))))
        ext.set("cx", str(max(_emu(el.get("w")), 0)))
        ext.set("cy", str(max(_emu(el.get("h")), 0)))
    if "rotation" in keys:
        rot = (_num(el.get("rotation")) or 0.0) % 360
        _set_attr(xfrm, "rot", str(int(round(rot * 60000))) if rot else None)
    for key, attr in (("line.flipH", "flipH"), ("line.flipV", "flipV")):
        if key in keys:
            _set_attr(xfrm, attr, "1" if el.get(key) else None)


def proxy_for(xml, layout):
    tag = _local(xml)
    if tag == "sp":
        return Shape(xml, layout.shapes)
    if tag == "pic":
        return Picture(xml, layout.shapes)
    if tag == "cxnSp":
        return Connector(xml, layout.shapes)
    return None


def update_line(proxy, el: dict[str, Any], keys: set[str]) -> None:
    if "line.type" in keys:
        apply_line(proxy, el, replace=True)
    elif el.get("line.type") == "solid":
        line = proxy.line
        if "line.color" in keys:
            line.color.rgb = RGBColor.from_string(_hex(el.get("line.color")) or "000000")
        if "line.width" in keys:
            width = _num(el.get("line.width"))
            if width is not None:
                line.width = Pt(width)
        if "line.dash" in keys:
            line.dash_style = DASH_STYLES.get(el.get("line.dash") or "solid", MSO_LINE.SOLID)


def update_arrows(xml, el: dict[str, Any]) -> None:
    ln = xml.spPr.get_or_add_ln()
    _remove(ln, "headEnd", "tailEnd")
    for tag, key in (("a:headEnd", "line.headEnd"), ("a:tailEnd", "line.tailEnd")):
        val = el.get(key) or "none"
        if val != "none":
            _insert_ordered(ln, etree.Element(qn(tag), type=val, w="med", len="med"), LN_ORDER)


def apply_changes(layout, xml, el: dict[str, Any], keys: set[str]) -> None:
    """Rewrite the fields in `keys` on an existing shape element, leaving everything else alone."""
    if not keys:
        return
    kind = el["kind"]
    if keys & GEOMETRY_KEYS:
        update_geometry(xml, el, keys)
    c_nv_pr = xml.find(".//" + qn("p:cNvPr"))
    if "name" in keys and c_nv_pr is not None and el.get("name"):
        c_nv_pr.set("name", el["name"])
    if kind == "preserved":
        return
    proxy = proxy_for(xml, layout)
    if proxy is None:
        return

    if kind == "picture":
        if "picture.alt" in keys and c_nv_pr is not None:
            c_nv_pr.set("descr", el.get("picture.alt") or "")
        if "picture.src" in keys and not _blank(el.get("picture.src")):
            _, rId = layout.part.get_or_add_image_part(io.BytesIO(decode_data_url(el["picture.src"])))
            xml.blipFill.blip.set(qn("r:embed"), rId)
        for key, attr in (("crop.left", "crop_left"), ("crop.right", "crop_right"),
                          ("crop.top", "crop_top"), ("crop.bottom", "crop_bottom")):
            if key in keys:
                setattr(proxy, attr, (_num(el.get(key)) or 0.0) / 100.0)
    if keys & LINE_KEYS:
        update_line(proxy, el, keys)
    if kind == "line":
        if keys & ARROW_KEYS:
            update_arrows(xml, el)
        return
    if kind == "picture":
        return

    if keys & FILL_KEYS:
        apply_fill(proxy, el, replace=True)
    tx_body = xml.find(qn("p:txBody"))
    if tx_body is None:
        tx_body = CT_TextBody.new_p_txBody()
        xml.append(tx_body)
    if keys & FRAME_KEYS:
        update_body_pr(tx_body, el, keys)

    if kind == "placeholder":
        ph = xml.find(".//" + qn("p:ph"))
        ph_key = el.get("ph.type") or "body"
        if "ph.type" in keys and ph is not None:
            ph.set("type", ph_key)
        if keys & {"ph.prompt", "ph.type"}:
            prompt = el.get("ph.prompt")
            if ph is not None and not _blank(prompt) and ph_key not in ("dt", "sldNum", "ftr"):
                ph.set("hasCustomPrompt", "1")
            field = {"sldNum": "slidenum", "dt": "datetime1"}.get(ph_key)
            set_paragraphs(tx_body, _text_lines(prompt), el, run_props=False, field=field)
        update_lst_style(tx_body, el, keys)
        return

    if "shape.type" in keys and kind == "shape":
        prst = el.get("shape.type") or "rect"
        geom = xml.spPr.find(qn("a:prstGeom"))
        if geom is not None and re.fullmatch(r"[A-Za-z0-9]+", prst):
            geom.set("prst", prst)
            _remove(geom, "avLst")
            geom.insert(0, etree.Element(qn("a:avLst")))
    if "effects.shadow" in keys and kind == "shape":
        if el.get("effects.shadow") == "off":
            proxy.shadow.inherit = False
        else:
            _remove(xml.spPr, "effectLst")
    if "text.content" in keys:
        set_paragraphs(tx_body, _text_lines(el.get("text.content")), el, run_props=True)
    else:
        update_runs(tx_body, el, keys)
    if keys & (FIT_KEYS | FONT_KEYS | PARA_KEYS | FRAME_KEYS):
        fit_shrunk_text(layout, xml)


def _same(key: str, a: Any, b: Any) -> bool:
    if key in ("picture.src", "bg.image"):
        return _asset_key(a) == _asset_key(b)
    a = "" if a is None else a
    b = "" if b is None else b
    if isinstance(a, bool) or isinstance(b, bool):
        return a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 6e-4
    if isinstance(a, str) and isinstance(b, str) and key.endswith("color"):
        return a.upper() == b.upper()
    return a == b


def _asset_key(v: Any) -> str:
    if not v:
        return ""
    if isinstance(v, str) and v.startswith("asset:"):
        return v[6:]
    try:
        return reader.asset_id(decode_data_url(v))
    except Exception:  # noqa: BLE001
        return str(v)


def changed_keys(orig: dict[str, Any], el: dict[str, Any], schema: dict[str, Any]) -> set[str]:
    kind = el["kind"]
    out = set()
    for f in schema["fields"]:
        key = f["key"]
        if key.startswith("ui.") or f["type"] == "info":
            continue
        if not ("*" in f["kinds"] or kind in f["kinds"]):
            continue
        if not _same(key, orig.get(key), el.get(key)):
            out.add(key)
    return out


def _next_shape_id(tree) -> int:
    ids = [int(c.get("id")) for c in tree.iter(qn("p:cNvPr")) if (c.get("id") or "").isdigit()]
    return max(ids + [1]) + 1


def alloc_ph_idx(ph_type: str, used: set[int]) -> int:
    if ph_type in TITLE_PH_TYPES:
        used.add(0)
        return 0
    if ph_type in FOOTER_PH_IDX and FOOTER_PH_IDX[ph_type] not in used:
        used.add(FOOTER_PH_IDX[ph_type])
        return FOOTER_PH_IDX[ph_type]
    n = 1
    while n in used or n in FOOTER_PH_IDX.values():
        n += 1
    used.add(n)
    return n


def _ph_idx_in_tree(tree) -> set[int]:
    used = set()
    for child in tree:
        ph = child.find("./*/" + qn("p:nvPr") + "/" + qn("p:ph"))
        if ph is not None:
            used.add(int(ph.get("idx", "0")))
    return used


def remap_rels(subtree, src_part, target_part) -> None:
    """Point r:* references copied from `src_part` at the same targets from `target_part`."""
    r_ns = "{%s}" % reader.NS["r"]
    for node in subtree.iter():
        if not isinstance(node.tag, str):
            continue
        for attr, val in list(node.attrib.items()):
            if attr.startswith(r_ns) and val in src_part.rels:
                rel = src_part.rels[val]
                if rel.reltype == RT.SLIDE_MASTER:
                    continue
                target = rel.target_ref if rel.is_external else rel.target_part
                node.set(attr, target_part.relate_to(target, rel.reltype, is_external=rel.is_external))


class BuildEnv:
    """The base file as it was before any edits: pristine XML, importer output, parts."""

    def __init__(self, prs, base: bytes | None, schema: dict[str, Any]):
        self.prs = prs
        self.schema = schema
        self.sha = reader.file_id(base) if base else None
        self.warnings: list[str] = []
        self.layouts: dict[str, Any] = {}
        self.pristine: dict[str, Any] = {}
        self.originals: dict[str, dict[int, dict[str, Any]]] = {}
        self.meta: dict[str, dict[str, Any]] = {}
        self.backgrounds: dict[str, dict[str, Any]] = {}  # the design's saved backgrounds
        self.assets: dict[str, str] = {}  # images they use, by asset id
        if not base:
            return
        for m_idx, master in enumerate(prs.slide_masters):
            theme = reader.theme_for_master(master)
            for layout in master.slide_layouts:
                pn = str(layout.part.partname)
                self.layouts[pn] = layout
                self.pristine[pn] = copy.deepcopy(layout._element)
                info = reader.read_layout(layout, m_idx, theme, schema, {}, self.sha)
                self.originals[pn] = {e["src"]["id"]: e for e in info.pop("elements") if e.get("src")}
                self.meta[pn] = info

    def ours(self, src: Any) -> bool:
        return bool(self.sha) and isinstance(src, dict) and src.get("file") == self.sha

    def lookup_shape(self, src: dict[str, Any]):
        """(part, pristine shape xml, importer element) for an element's src, or None."""
        pn = src.get("part")
        if pn not in self.pristine:
            return None
        for child in self.pristine[pn].cSld.spTree:
            if reader.shape_id(child) == src.get("id") and _local(child) in SHAPE_TAGS:
                orig = self.originals[pn].get(src.get("id"))
                return (self.layouts[pn].part, child, orig) if orig else None
        return None


def register_layout(prs, master, part) -> None:
    rId = master.part.relate_to(part, RT.SLIDE_LAYOUT)
    sldLayoutIdLst = master._element.get_or_add_sldLayoutIdLst()
    layout_id = _next_layout_id(prs)
    entry = sldLayoutIdLst._add_sldLayoutId()
    entry.set("id", str(layout_id))
    entry.set(qn("r:id"), rId)


def _image_rid(part, data_url: str) -> str:
    """Relate an image (data URL) to `part`, reusing an identical image already in the package."""
    blob = decode_data_url(data_url)
    try:
        return part.get_or_add_image_part(io.BytesIO(blob))[1]
    except Exception:  # noqa: BLE001 - a format python-pptx can't identify (SVG, some EMF): add it as is
        ct = data_url[5:data_url.index(";")] if data_url.startswith("data:") and ";" in data_url else "image/png"
        ext = {"image/svg+xml": "svg", "image/x-emf": "emf", "image/x-wmf": "wmf"}.get(ct, ct.split("/")[-1])
        package = part.package
        image_part = ImagePart(package.next_image_partname(ext), ct, package, blob)
        return part.relate_to(image_part, RT.IMAGE)


def apply_saved_background(target, bid: str, env: "BuildEnv", label: str) -> bool:
    """Give a layout or master the saved background `bid` from the design's background library.

    The XML exactly as it was in its file is used when building on that same file; otherwise the
    self-contained ("frozen") copy, whose theme colors and theme background style are resolved.
    """
    entry = env.backgrounds.get(bid) if bid else None
    if not entry:
        env.warnings.append(f"{label} uses a saved background that isn't in the design's background library.")
        return False
    same_file = bool(env.sha) and entry.get("file") == env.sha
    xml = (entry.get("xml") if same_file else entry.get("frozen")) or entry.get("frozen") or entry.get("xml")
    bg = parse_xml(xml)
    for node in bg.iter():
        if not isinstance(node.tag, str):
            continue
        for attr, val in list(node.attrib.items()):
            if isinstance(val, str) and val.startswith("asset:"):
                data = env.assets.get(val[6:])
                if not data:
                    env.warnings.append(f"{label}: an image of background “{entry.get('name')}” is missing.")
                    del node.attrib[attr]
                    continue
                node.set(attr, _image_rid(target.part, data))
    cSld = target._element.cSld
    _remove(cSld, "bg")
    cSld.insert(0, bg)
    return True


def add_empty_layout(prs, master, spec_layout: dict[str, Any], env: "BuildEnv | None" = None):
    package = prs.part.package
    element = parse_xml(LAYOUT_XML)
    partname = package.next_partname("/ppt/slideLayouts/slideLayout%d.xml")
    part = SlideLayoutPart(partname, CT.PML_SLIDE_LAYOUT, package, element)
    part.relate_to(master.part, RT.SLIDE_MASTER)
    register_layout(prs, master, part)
    layout = part.slide_layout
    layout.name = spec_layout.get("name") or "Custom Layout"
    if spec_layout.get("showMaster") is False:
        element.set("showMasterSp", "0")
    spec_bg = dict(spec_layout)
    bid = spec_bg.get("bg.library") or ""
    if env is not None and (spec_bg.get("bg.type") == "library" or (spec_bg.get("bg.type") == "source" and bid in env.backgrounds)):
        # -- a saved background, or an imported layout's own background (now rebuilt elsewhere) --
        if apply_saved_background(layout, bid, env, f"Layout “{layout.name}”"):
            return layout
        spec_bg["bg.type"] = "source"
    if spec_bg.get("bg.type") in ("source", "library"):
        spec_bg["bg.type"] = "solid" if _hex(spec_bg.get("bg.color") or None) else "master"
    set_background(layout, spec_bg)
    return layout


def clone_layout(prs, env: BuildEnv, partname: str):
    """A new layout part that is a copy of base layout `partname` as it was before edits."""
    src_layout = env.layouts[partname]
    master = src_layout.slide_master
    package = prs.part.package
    element = copy.deepcopy(env.pristine[partname])
    new_name = package.next_partname("/ppt/slideLayouts/slideLayout%d.xml")
    part = SlideLayoutPart(new_name, CT.PML_SLIDE_LAYOUT, package, element)
    part.relate_to(master.part, RT.SLIDE_MASTER)
    remap_rels(element, src_layout.part, part)
    register_layout(prs, master, part)
    return part.slide_layout


def update_layout_props(layout, spec_layout: dict[str, Any], meta: dict[str, Any] | None,
                        env: "BuildEnv | None" = None) -> None:
    """Name, master graphics and background of an edited (imported) layout."""
    if meta is None:
        return
    if (spec_layout.get("name") or "") != (meta.get("name") or ""):
        layout.name = spec_layout.get("name") or "Layout"
    if bool(spec_layout.get("showMaster", True)) != bool(meta.get("showMaster", True)):
        _set_attr(layout._element, "showMasterSp", None if spec_layout.get("showMaster", True) else "0")
    bg_changed = any(not _same(k, meta.get(k), spec_layout.get(k)) for k in ("bg.type", "bg.color", "bg.image"))
    if not bg_changed:
        return
    bg_type = spec_layout.get("bg.type") or "master"
    bid = spec_layout.get("bg.library") or ""
    if env is not None and (bg_type == "library" or (bg_type == "source" and bid in env.backgrounds)):
        apply_saved_background(layout, bid, env, f"Layout “{layout.name}”")
    elif bg_type == "master":
        _remove(layout._element.cSld, "bg")
    elif bg_type in ("solid", "picture"):
        if bg_type == "solid":
            _remove(layout._element.cSld, "bg")
        set_background(layout, spec_layout)


def populate(layout, spec_layout: dict[str, Any], env: BuildEnv, source: str | None) -> None:
    """Make `layout`'s shape tree match the spec.

    `source` is the base partname this layout started as (in place or as a clone). Elements
    pointing at one of its shapes edit that shape; elements pointing at another base shape
    copy it in; the rest are built from their fields.
    """
    schema = env.schema
    spTree = layout._element.cSld.spTree
    elements = [normalize_element(e, schema) for e in spec_layout.get("elements") or []]
    titles = [e for e in elements if e["kind"] == "placeholder" and e.get("ph.type") in TITLE_PH_TYPES]
    if len(titles) > 1:
        raise SpecError(f"layout {layout.name!r} has more than one title placeholder; only one is allowed")

    tree_shapes = {}
    if source:
        for child in spTree:
            sid = reader.shape_id(child)
            if _local(child) in SHAPE_TAGS and sid is not None:
                tree_shapes.setdefault(sid, child)
    plan, claimed = [], set()
    for el in elements:
        src = el.get("src")
        if source and env.ours(src) and src.get("part") == source and src.get("id") in tree_shapes \
                and src["id"] not in claimed:
            claimed.add(src["id"])
            plan.append(("inplace", el, src["id"]))
        elif env.ours(src) and env.lookup_shape(src):
            plan.append(("copy", el, src))
        elif el["kind"] == "preserved":
            env.warnings.append(f"“{el.get('name') or el.get('raw.label')}” on layout “{layout.name}” could not be "
                                "found in the base template and was left out")
        else:
            plan.append(("new", el, None))

    # -- the base slides on this very layout (a clone has none), by the placeholder idx they fill --
    slide_phs = [_ph_idx_in_tree(slide.shapes._spTree) for slide in layout.used_by_slides] if source else []
    removed, affected = [], set()
    for sid, child in tree_shapes.items():
        if sid not in claimed:
            ph = child.find("./*/" + qn("p:nvPr") + "/" + qn("p:ph"))
            users = {i for i, used in enumerate(slide_phs) if ph is not None and int(ph.get("idx", "0")) in used}
            if users:
                c_nv_pr = child.find(".//" + qn("p:cNvPr"))
                removed.append((c_nv_pr.get("name") if c_nv_pr is not None else None) or "a placeholder")
                affected |= users
            spTree.remove(child)
    if removed:
        names = ", ".join(f"“{n}”" for n in removed)
        env.warnings.append(
            f"Removed {names} from layout “{layout.name}”, which {len(affected)} slide(s) in the base file fill in; "
            "their content there falls back to the slide master's position and style.")

    next_id = _next_shape_id(spTree)
    ph_used = _ph_idx_in_tree(spTree)
    order = []
    for mode, el, ref in plan:
        if mode == "inplace":
            xml = tree_shapes[ref]
            orig = env.originals[source].get(ref)
            if orig is not None:
                apply_changes(layout, xml, el, changed_keys(orig, el, schema))
        elif mode == "copy":
            src_part, src_xml, orig = env.lookup_shape(ref)
            xml = copy.deepcopy(src_xml)
            remap_rels(xml, src_part, layout.part)
            for c_nv_pr in xml.iter(qn("p:cNvPr")):
                c_nv_pr.set("id", str(next_id))
                next_id += 1
            ph = xml.find("./*/" + qn("p:nvPr") + "/" + qn("p:ph"))
            if ph is not None and int(ph.get("idx", "0")) in ph_used and int(ph.get("idx", "0")) != 0:
                ph.set("idx", str(alloc_ph_idx(el.get("ph.type") or "body", ph_used)))
            elif ph is not None:
                ph_used.add(int(ph.get("idx", "0")))
            spTree.append(xml)
            apply_changes(layout, xml, el, changed_keys(orig, el, schema))
        else:
            kind = el["kind"]
            sid, next_id = next_id, next_id + 1
            if kind == "placeholder":
                xml = add_placeholder(layout, spTree, el, sid, alloc_ph_idx(el.get("ph.type") or "body", ph_used))
            elif kind in ("textbox", "shape"):
                xml = add_text_shape(layout, spTree, el, sid)
            elif kind == "line":
                xml = add_line(layout, spTree, el, sid)
            else:
                xml = add_picture(layout, spTree, el, sid)
        order.append(xml)

    current = [c for c in spTree if _local(c) in SHAPE_TAGS]
    if current != order:
        ext = spTree.find(qn("p:extLst"))
        for c in current:
            spTree.remove(c)
        for c in order:
            (ext.addprevious(c) if ext is not None else spTree.append(c))


def _scale_tree(spTree, sx: float, sy: float) -> None:
    for xfrm in spTree.xpath("./*/p:spPr/a:xfrm | ./p:graphicFrame/p:xfrm | ./p:grpSp/p:grpSpPr/a:xfrm"):
        off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
        if off is not None:
            off.set("x", str(int(int(off.get("x")) * sx)))
            off.set("y", str(int(int(off.get("y")) * sy)))
        if ext is not None:
            ext.set("cx", str(int(int(ext.get("cx")) * sx)))
            ext.set("cy", str(int(int(ext.get("cy")) * sy)))


def _slide_emu(inches: float) -> Emu:
    """Inches -> EMU rounded to a whole point, so 13.333 in is exactly 16:9's 12192000 EMU."""
    return Emu(int(round(inches * EMU_PER_INCH / 12700)) * 12700)


def set_slide_size(prs, width_in: float, height_in: float, skip_parts=()) -> None:
    """Set the slide size, scaling master shapes and layouts other than `skip_parts`.

    Designed layouts are skipped: their geometry already comes from the designer.
    """
    old_w, old_h = prs.slide_width, prs.slide_height
    # -- the designer shows sizes to 3 decimals; treat that as "unchanged" so a base whose size
    # -- isn't a whole number of points (e.g. 28 x 21 cm) isn't nudged and rescaled
    if abs(width_in - old_w / EMU_PER_INCH) < 0.0011 and abs(height_in - old_h / EMU_PER_INCH) < 0.0011:
        return
    new_w, new_h = _slide_emu(width_in), _slide_emu(height_in)
    if (old_w, old_h) == (new_w, new_h):
        return
    sx, sy = new_w / old_w, new_h / old_h
    for master in prs.slide_masters:
        _scale_tree(master._element.cSld.spTree, sx, sy)
        for layout in master.slide_layouts:
            if layout.part not in skip_parts:
                _scale_tree(layout._element.cSld.spTree, sx, sy)
    prs.slide_width, prs.slide_height = new_w, new_h


# -- used when a placeholder has no prompt text of its own --
SAMPLE_TEXT = {
    "title": None,  # -- layout name
    "ctrTitle": None,
    "subTitle": "Sample subtitle",
    "body": "First point\nSecond point\nThird point\n\tSecond-level point",
    "obj": "First point\nSecond point\nThird point\n\tSecond-level point",
}

# -- the label naming the layout on each sample slide; SlideTemplate.from_slide leaves out a shape
# -- with this name, so it never becomes part of a template copied from a sample slide --
SAMPLE_LABEL_NAME = "unideck sample label"
SAMPLE_LABEL_FILL, SAMPLE_LABEL_LINE, SAMPLE_LABEL_TEXT = "FFE14D", "1F2937", "1F2937"


def _prompt_lines(layout_ph) -> list[str]:
    """The layout placeholder's prompt text, a tab before each line per outline level."""
    lines = []
    for p in layout_ph._element.txBody.findall(qn("a:p")) if layout_ph._element.txBody is not None else []:
        ppr = p.find(qn("a:pPr"))
        level = int(ppr.get("lvl", "0")) if ppr is not None else 0
        lines.append("\t" * level + "".join(t.text or "" for t in p.iter(qn("a:t"))))
    return lines if any(line.strip() for line in lines) else []


def add_sample_slide(prs, layout) -> None:
    slide = prs.slides.add_slide(layout)
    layout_phs = {p.placeholder_format.idx: p for p in layout.placeholders}
    # -- name each placeholder as in the designer, so tools that read the sample slides by shape name
    # -- (e.g. unideck's SlideTemplate.from_slide(names=...)) see the names the user chose
    for ph in slide.placeholders:
        layout_ph = layout_phs.get(ph.placeholder_format.idx)
        if layout_ph is not None and layout_ph.name:
            ph._element.nvSpPr.cNvPr.name = layout_ph.name
    for ph in slide.placeholders:
        key = ph._element.ph_type
        key = next((k for k, v in PH_TYPES.items() if v == key), None)
        if key not in SAMPLE_TEXT or not ph.has_text_frame:
            continue
        layout_ph = layout_phs.get(ph.placeholder_format.idx)
        lines = _prompt_lines(layout_ph) if layout_ph is not None else []
        if not lines:
            lines = _text_lines(SAMPLE_TEXT[key] or layout.name)
        tf = ph.text_frame
        for i, raw in enumerate(lines):
            line = raw.lstrip("\t")
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.text = line
            para.level = min(len(raw) - len(line), 8)
    add_sample_label(prs, slide, layout.name)


def add_sample_label(prs, slide, layout_name: str) -> None:
    """A bright note in the top right corner naming the layout, plainly not part of the design."""
    text = f"Template: {layout_name}"
    size = Pt(12)
    margin, pad_x, pad_y = Emu(91440), Emu(91440), Emu(45720)  # 0.1 in, 0.1 in, 0.05 in
    width = min(int(len(text) * size * 0.6) + 2 * pad_x, prs.slide_width - 2 * margin)
    height = int(size * 1.3) + 2 * pad_y
    box = slide.shapes.add_textbox(prs.slide_width - width - margin, margin, width, height)
    box.name = SAMPLE_LABEL_NAME
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor.from_string(SAMPLE_LABEL_FILL)
    box.line.color.rgb = RGBColor.from_string(SAMPLE_LABEL_LINE)
    box.line.width = Pt(1)
    tf = box.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = pad_x
    tf.margin_top = tf.margin_bottom = pad_y
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = size
    run.font.bold = True
    run.font.name = "Arial"
    run.font.color.rgb = RGBColor.from_string(SAMPLE_LABEL_TEXT)


def resolve_assets(spec: dict[str, Any]) -> dict[str, Any]:
    """Return a copy of `spec` with ``asset:<id>`` image references replaced by data URLs.

    Saved design files store each image once in ``spec["assets"]``; the browser inlines them
    before calling the server, but the CLI builds straight from a saved design.
    """
    assets = spec.get("assets") or {}

    def resolve(v: Any) -> Any:
        if isinstance(v, str) and v.startswith("asset:"):
            ref = v[len("asset:"):]
            if ref not in assets:
                raise SpecError(f"missing image asset {ref!r}")
            return assets[ref]
        return v

    out = dict(spec)
    out["layouts"] = []
    for layout in spec.get("layouts") or []:
        lay = dict(layout)
        lay["bg.image"] = resolve(lay.get("bg.image"))
        lay["elements"] = [
            {**e, "picture.src": resolve(e.get("picture.src"))} if e.get("kind") == "picture" else e
            for e in layout.get("elements") or []
        ]
        out["layouts"].append(lay)
    return out


def open_presentation(data: bytes | None):
    """Open .pptx or .potx bytes (python-pptx itself only accepts the .pptx content type)."""
    if data is None:
        return Presentation()
    template_ct = CT.PML_TEMPLATE_MAIN.encode()
    try:
        zin = zipfile.ZipFile(io.BytesIO(data))
        content_types = zin.read("[Content_Types].xml")
    except (zipfile.BadZipFile, KeyError):
        raise SpecError("the base template is not a .pptx/.potx file")
    if template_ct in content_types:
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                blob = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    blob = blob.replace(template_ct, CT.PML_PRESENTATION_MAIN.encode())
                zout.writestr(item, blob)
        data = out.getvalue()
    try:
        return Presentation(io.BytesIO(data))
    except ValueError as e:
        raise SpecError(f"cannot use that file as a base template: {e}")


def _drop_slides(prs) -> None:
    """Take every slide out of ``prs`` (their parts are left out when it's saved)."""
    id_list = prs.slides._sldIdLst
    for sld_id in list(id_list):
        prs.part.drop_rel(sld_id.rId)
        id_list.remove(sld_id)


def build_with_report(spec: dict[str, Any], base_template_bytes: bytes | None = None) -> tuple[bytes, list[str]]:
    """Build the template; return (file bytes, warnings for the user)."""
    schema = load_schema()
    spec = resolve_assets(spec)
    prs = open_presentation(base_template_bytes)
    if not (spec.get("output") or {}).get("keepSlides", True):
        _drop_slides(prs)  # -- before anything counts the slides using a layout
    had_sld_id_lst = prs.part._element.find(qn("p:sldIdLst")) is not None
    env = BuildEnv(prs, base_template_bytes, schema)
    env.backgrounds = spec.get("backgrounds") or {}
    env.assets = spec.get("assets") or {}

    slide = spec.get("slide") or {}
    width, height = _num(slide.get("width")), _num(slide.get("height"))
    if width and height and not (1 <= width <= 56 and 1 <= height <= 56):
        raise SpecError("slide size must be between 1 and 56 inches")

    output = spec.get("output") or {}
    layouts_spec = spec.get("layouts") or []
    if not layouts_spec:
        raise SpecError("the template has no layouts")

    masters = list(prs.slide_masters)
    base_layouts = [(m, layout) for m in masters for layout in m.slide_layouts]

    # -- decide every target first, so clones copy the base as it was before any edit --
    claimed: set[str] = set()
    targets = []
    for sl in layouts_spec:
        src = sl.get("src")
        if env.ours(src) and src.get("part") in env.layouts:
            pn = src["part"]
            if pn not in claimed:
                claimed.add(pn)
                targets.append((sl, env.layouts[pn], pn))
            else:
                targets.append((sl, clone_layout(prs, env, pn), pn))
        else:
            if src:
                env.warnings.append(f"Layout “{sl.get('name')}” was rebuilt from its settings because its "
                                    "original isn't in the base template.")
            m_idx = int(sl.get("master") or 0)
            master = masters[m_idx] if 0 <= m_idx < len(masters) else masters[0]
            targets.append((sl, add_empty_layout(prs, master, sl, env), None))

    for sl, layout, pn in targets:
        populate(layout, sl, env, pn)
        update_layout_props(layout, sl, env.meta.get(pn) if pn else None, env)

    if spec.get("masterBackground"):
        apply_saved_background(masters[0], spec["masterBackground"], env, "The slide master")

    # -- base layouts that aren't part of the design --
    saved_base = spec.get("base") or {}
    imported_file = spec.get("importedFile") or (saved_base.get("info") or {}).get("file")
    imported_list = spec.get("imported") if spec.get("imported") is not None else saved_base.get("importedLayouts")
    imported = set(imported_list or []) if env.ours({"file": imported_file}) else set()
    keep_others = output.get("keepBuiltin", False)
    design_parts = [layout.part for _, layout, _ in targets]
    removals = []
    for master, layout in base_layouts:
        pn = str(layout.part.partname)
        if pn in claimed or (keep_others and pn not in imported):
            continue
        n = len(layout.used_by_slides)
        if n:
            if pn in imported:
                env.warnings.append(f"Kept the base layout “{layout.name}” because {n} slide(s) in the base file use it.")
            continue
        removals.append((master, layout))
    for m_idx, master in enumerate(masters):
        doomed = [layout for m, layout in removals if m is master]
        remaining = len(master.slide_layouts) - len(doomed)
        if doomed and remaining == 0:
            # -- a slide master with no layouts is unusual; keep its layouts rather than emit one --
            env.warnings.append(f"Kept the layouts of slide master {m_idx + 1}: none of them were selected, and a "
                                "master needs at least one layout.")
            continue
        for layout in doomed:
            master.slide_layouts.remove(layout)

    # -- layout order: with other base layouts kept, imported layouts stay where they were and
    # -- new/cloned ones go at the end; otherwise the design's order is used --
    for master in masters:
        lst = master._element.find(qn("p:sldLayoutIdLst"))
        if lst is None:
            continue
        entries = list(lst)
        parts = [master.part.related_part(e.get(qn("r:id"))) for e in entries]
        if keep_others:
            base_parts = {layout.part for _, layout in base_layouts}
            fixed = [e for e, part in zip(entries, parts) if part in base_parts]
            added = sorted((e for e, part in zip(entries, parts) if part not in base_parts),
                           key=lambda e: design_parts.index(parts[entries.index(e)]))
            ordered = fixed + added
        else:
            def rank(e):
                part = parts[entries.index(e)]
                return design_parts.index(part) if part in design_parts else len(design_parts) + entries.index(e)
            ordered = sorted(entries, key=rank)
        if ordered != entries:
            for e in entries:
                lst.remove(e)
            for e in ordered:
                lst.append(e)

    if width and height:
        set_slide_size(prs, width, height, skip_parts=set(design_parts))

    if output.get("samples", True):
        for _, layout, _ in targets:
            add_sample_slide(prs, layout)

    # -- python-pptx adds an empty p:sldIdLst whenever the slide list is consulted; drop it again --
    sld_id_lst = prs.part._element.find(qn("p:sldIdLst"))
    if not had_sld_id_lst and sld_id_lst is not None and len(sld_id_lst) == 0:
        prs.part._element.remove(sld_id_lst)

    if output.get("format") == "potx":
        # -- `Part.content_type` is a lazyproperty cached in the instance __dict__ --
        prs.part._content_type = CT.PML_TEMPLATE_MAIN
        prs.part.__dict__["content_type"] = CT.PML_TEMPLATE_MAIN

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue(), env.warnings


def build(spec: dict[str, Any], base_template_bytes: bytes | None = None) -> bytes:
    return build_with_report(spec, base_template_bytes)[0]


def import_template(data: bytes) -> dict[str, Any]:
    """Everything the designer needs to edit the layouts of an existing file."""
    prs = open_presentation(data)
    return reader.read_presentation(prs, data, load_schema())


def inspect_template(data: bytes) -> dict[str, Any]:
    """Describe a base template for the designer (size, masters, theme, layouts)."""
    return import_template(data)
