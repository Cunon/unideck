"""Read slide masters and layouts from a .pptx/.potx into Template Designer elements.

This is the inverse of ``builder.py``. Each top-level shape becomes one designer element with
every schema field filled in, plus a ``src`` pointer to the shape it came from::

    {"file": <sha1 of the source file>, "part": "/ppt/slideLayouts/slideLayout2.xml", "id": 7}

The builder uses that pointer to edit the original shape in place and rewrite only the fields
the user changed. Anything the model can't express (gradients, mixed run formatting, group
internals and so on) therefore survives untouched.

Shapes the model can't edit at all (groups, freeforms, tables, charts, SmartArt, media) come
through as ``preserved`` elements. They can be moved, resized and deleted, but not reformatted.
"""

from __future__ import annotations

import base64
import colorsys
import copy
import hashlib
import json
import os
from typing import Any

from lxml import etree

from pptx.opc.constants import RELATIONSHIP_TYPE as RT

HERE = os.path.dirname(os.path.abspath(__file__))
EMU_PER_INCH = 914400

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}


def q(tag: str) -> str:
    prefix, local = tag.split(":")
    return "{%s}%s" % (NS[prefix], local)


def local(el: etree._Element) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


# -- placeholder types the designer can edit; others come through as preserved --
PH_KEYS = {"title", "ctrTitle", "subTitle", "body", "obj", "pic", "tbl", "chart", "dt", "ftr", "sldNum"}
SHAPE_TAGS = {"sp", "pic", "cxnSp", "grpSp", "graphicFrame", "AlternateContent", "contentPart"}
STRAIGHT_CONNECTORS = {"line", "straightConnector1"}
FILL_TAGS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
CLR_TAGS = ("srgbClr", "schemeClr", "sysClr", "scrgbClr", "hslClr", "prstClr")


def asset_id(blob: bytes) -> str:
    return hashlib.sha1(blob).hexdigest()[:16]


def file_id(blob: bytes) -> str:
    return hashlib.sha1(blob).hexdigest()


def _in(emu: Any) -> float:
    return round(int(emu) / EMU_PER_INCH, 4)


def load_schema() -> dict[str, Any]:
    with open(os.path.join(HERE, "static", "schema.json"), encoding="utf-8") as f:
        return json.load(f)


# ------------------------------------------------------------------------------------------
# colors and theme
# ------------------------------------------------------------------------------------------


class Theme:
    """Theme colors/fonts plus the master's color map, for resolving scheme references."""

    def __init__(self, theme_xml: bytes | None, clr_map: dict[str, str]):
        self.colors: dict[str, str] = {}
        self.major = "Calibri"
        self.minor = "Calibri"
        self.root: etree._Element | None = None  # the theme XML, for background fill styles
        self.part = None  # the theme part, for images its fill styles reference
        if theme_xml:
            theme = self.root = etree.fromstring(theme_xml)
            scheme = theme.find(".//a:clrScheme", NS)
            if scheme is not None:
                for node in scheme:
                    if len(node):
                        c = node[0]
                        if local(c) == "srgbClr":
                            self.colors[local(node)] = c.get("val", "000000").upper()
                        elif local(c) == "sysClr":
                            self.colors[local(node)] = c.get("lastClr", "000000").upper()
            major = theme.find(".//a:majorFont/a:latin", NS)
            minor = theme.find(".//a:minorFont/a:latin", NS)
            if major is not None and major.get("typeface"):
                self.major = major.get("typeface")
            if minor is not None and minor.get("typeface"):
                self.minor = minor.get("typeface")
        self.clr_map = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
        self.clr_map.update(clr_map)

    def with_override(self, cSld_parent: etree._Element) -> "Theme":
        """This theme with a layout's or slide's color-map override applied, if it has one."""
        over = cSld_parent.find("p:clrMapOvr/a:overrideClrMapping", NS)
        if over is None:
            return self
        out = copy.copy(self)
        out.clr_map = {**self.clr_map, **dict(over.attrib)}
        return out

    def scheme(self, name: str) -> str | None:
        name = self.clr_map.get(name, name)
        return self.colors.get(name)

    def font(self, typeface: str | None, for_title: bool = False) -> str:
        """Map theme font references to names; '' means 'theme font' (inherit)."""
        if not typeface:
            return ""
        if typeface.startswith("+mj"):
            return "" if for_title else self.major
        if typeface.startswith("+mn"):
            return self.minor if for_title else ""
        return typeface

    def info(self) -> dict[str, Any]:
        return {
            "colors": {k: "#" + v for k, v in self.colors.items()},
            "majorFont": self.major,
            "minorFont": self.minor,
        }


def _apply_mods(hex_: str, clr: etree._Element) -> tuple[str, float | None]:
    r, g, b = (int(hex_[i : i + 2], 16) / 255 for i in (0, 2, 4))
    alpha = None
    for mod in clr:
        name, val = local(mod), mod.get("val")
        if val is None:
            continue
        v = int(val) / 100000
        if name == "alpha":
            alpha = v * 100
        elif name in ("lumMod", "lumOff"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            l = l * v if name == "lumMod" else min(1.0, l + v)
            r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), s)
        elif name == "tint":
            r, g, b = (c + (1 - c) * (1 - v) for c in (r, g, b))
        elif name == "shade":
            r, g, b = (c * v for c in (r, g, b))
    out = "".join("%02X" % max(0, min(255, round(c * 255))) for c in (r, g, b))
    return out, alpha


def read_color(parent: etree._Element | None, theme: Theme) -> tuple[str | None, float | None]:
    """Resolve the color child of `parent` (e.g. a:solidFill) to ('#RRGGBB', alpha%)."""
    if parent is None:
        return None, None
    for clr in parent:
        name = local(clr)
        if name not in CLR_TAGS:
            continue
        base = None
        if name == "srgbClr":
            base = (clr.get("val") or "000000").upper()
        elif name == "schemeClr":
            base = theme.scheme(clr.get("val", ""))
        elif name == "sysClr":
            base = (clr.get("lastClr") or "000000").upper()
        if not base:
            return None, None
        hex_, alpha = _apply_mods(base, clr)
        return "#" + hex_, alpha
    return None, None


def read_fill(parent: etree._Element | None, theme: Theme) -> tuple[str, str | None, float | None]:
    """Return (type, color, alpha%) for the fill choice inside `parent`.

    type is 'none' | 'solid' | 'source' (gradient/picture/pattern; color is an approximation)
    | 'default' (no fill element: inherited from style/master).
    """
    if parent is None:
        return "default", None, None
    for child in parent:
        name = local(child)
        if name not in FILL_TAGS:
            continue
        if name == "noFill":
            return "none", None, None
        if name == "solidFill":
            c, a = read_color(child, theme)
            return ("solid", c, a) if c else ("source", None, None)
        if name == "gradFill":
            gs = child.find("a:gsLst/a:gs", NS)
            c, a = read_color(gs, theme)
            return "source", c, a
        if name == "pattFill":
            c, a = read_color(child.find("a:fgClr", NS), theme)
            return "source", c, a
        return "source", None, None
    return "default", None, None


# ------------------------------------------------------------------------------------------
# text
# ------------------------------------------------------------------------------------------


def read_rpr(rpr: etree._Element | None, theme: Theme, for_title: bool = False) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if rpr is None:
        return out
    if rpr.get("sz"):
        out["font.size"] = round(int(rpr.get("sz")) / 100, 2)
    for attr, key in (("b", "font.bold"), ("i", "font.italic")):
        if rpr.get(attr) is not None:
            out[key] = rpr.get(attr) in ("1", "true")
    if rpr.get("u") is not None:
        out["font.underline"] = rpr.get("u") != "none"
    if rpr.get("strike") is not None:
        out["font.strike"] = rpr.get("strike") != "noStrike"
    if rpr.get("cap") in ("none", "all", "small"):
        out["font.caps"] = rpr.get("cap")
    if rpr.get("spc") is not None:
        out["font.spacing"] = round(int(rpr.get("spc")) / 100, 2)
    ftype, color, _ = read_fill(rpr, theme)
    if ftype in ("solid", "source") and color:
        out["font.color"] = color
    latin = rpr.find("a:latin", NS)
    if latin is not None:
        out["font.name"] = theme.font(latin.get("typeface"), for_title)
    return out


def read_ppr(ppr: etree._Element | None, theme: Theme) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if ppr is None:
        return out
    if ppr.get("algn") in ("l", "ctr", "r", "just"):
        out["para.align"] = ppr.get("algn")
    pct = ppr.find("a:lnSpc/a:spcPct", NS)
    if pct is not None:
        out["para.lineSpacing"] = round(int(pct.get("val")) / 100000, 3)
    for tag, key in (("spcBef", "para.spaceBefore"), ("spcAft", "para.spaceAfter")):
        pts = ppr.find(f"a:{tag}/a:spcPts", NS)
        if pts is not None:
            out[key] = round(int(pts.get("val")) / 100, 2)
    indent, marl = ppr.get("indent"), ppr.get("marL")
    if indent is not None and int(indent) < 0:
        out["bullet.indent"] = _in(-int(indent))
    elif marl is not None:
        out["bullet.indent"] = _in(marl)
    if ppr.find("a:buNone", NS) is not None:
        out["bullet.type"] = "none"
    elif ppr.find("a:buChar", NS) is not None:
        out["bullet.type"] = "char"
        out["bullet.char"] = ppr.find("a:buChar", NS).get("char") or "•"
    elif ppr.find("a:buAutoNum", NS) is not None:
        out["bullet.type"] = "number"
        out["bullet.number"] = ppr.find("a:buAutoNum", NS).get("type") or "arabicPeriod"
    color, _ = read_color(ppr.find("a:buClr", NS), theme)
    if color:
        out["bullet.color"] = color
    return out


def read_body_pr(body_pr: etree._Element | None) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if body_pr is None:
        return out
    for attr, key in (("lIns", "frame.marginL"), ("rIns", "frame.marginR"), ("tIns", "frame.marginT"),
                      ("bIns", "frame.marginB")):
        if body_pr.get(attr) is not None:
            out[key] = _in(body_pr.get(attr))
    if body_pr.get("anchor") in ("t", "ctr", "b"):
        out["frame.anchor"] = body_pr.get("anchor")
    if body_pr.get("wrap") in ("square", "none"):
        out["frame.wrap"] = body_pr.get("wrap") == "square"
    if body_pr.get("vert") in ("horz", "vert", "vert270"):
        out["frame.vert"] = body_pr.get("vert")
    for tag, val in (("noAutofit", "none"), ("normAutofit", "shrink"), ("spAutoFit", "resize")):
        if body_pr.find(f"a:{tag}", NS) is not None:
            out["frame.autofit"] = val
    return out


def read_text(tx_body: etree._Element | None) -> str:
    """Paragraph text joined by newlines; a leading tab per outline level."""
    if tx_body is None:
        return ""
    lines = []
    for p in tx_body.findall("a:p", NS):
        ppr = p.find("a:pPr", NS)
        level = int(ppr.get("lvl", "0")) if ppr is not None else 0
        parts = []
        for node in p:
            name = local(node)
            if name in ("r", "fld"):
                t = node.find("a:t", NS)
                parts.append((t.text or "") if t is not None else "")
            elif name == "br":
                parts.append(" ")  # -- soft line breaks can't be represented; keep words apart
        text = "".join(parts)
        lines.append("\t" * min(level, 4) + text)
    return "\n".join(lines)


def first_run_rpr(tx_body: etree._Element | None) -> etree._Element | None:
    if tx_body is None:
        return None
    for p in tx_body.findall("a:p", NS):
        for node in p:
            if local(node) in ("r", "fld"):
                return node.find("a:rPr", NS)
        end = p.find("a:endParaRPr", NS)
        if end is not None:
            return end
    return None


def text_props(tx_body: etree._Element | None, theme: Theme, placeholder: bool, for_title: bool) -> dict[str, Any]:
    """Font/paragraph/bullet/frame fields of a text body.

    Placeholders keep their defaults in lstStyle level 1; plain shapes in the first paragraph
    and run.
    """
    if tx_body is None:
        return {}
    out = read_body_pr(tx_body.find("a:bodyPr", NS))
    lvl1 = tx_body.find("a:lstStyle/a:lvl1pPr", NS)
    if placeholder:
        out.update(read_ppr(lvl1, theme))
        out.update(read_rpr(lvl1.find("a:defRPr", NS) if lvl1 is not None else None, theme, for_title))
    else:
        p = tx_body.find("a:p", NS)
        out.update(read_ppr(p.find("a:pPr", NS) if p is not None else None, theme))
        out.update(read_rpr(first_run_rpr(tx_body), theme, for_title))
    return out


# ------------------------------------------------------------------------------------------
# shapes
# ------------------------------------------------------------------------------------------


def blank_element(kind: str, schema: dict[str, Any]) -> dict[str, Any]:
    """Every schema field for `kind`, set to 'inherit' where the field allows it."""
    el: dict[str, Any] = {"kind": kind}
    for f in schema["fields"]:
        if not ("*" in f["kinds"] or kind in f["kinds"]):
            continue
        opts = f.get("options")
        if isinstance(opts, str):
            opts = schema[opts]
        inheritable = (
            f.get("allowEmpty")
            or f["type"] in ("tri", "font")
            or (f["type"] == "select" and opts and any(o[0] == "" for o in opts))
        )
        d = f.get("default")
        if isinstance(d, dict):
            d = d.get(kind, d.get("*"))
        el[f["key"]] = "" if inheritable else d
    el["ui.locked"] = False
    if "ui.lockAspect" in el:
        el["ui.lockAspect"] = True
    el["rotation"] = 0
    return el


def shape_id(el: etree._Element) -> int | None:
    c = el.find(".//p:cNvPr", NS)
    try:
        return int(c.get("id")) if c is not None else None
    except (TypeError, ValueError):
        return None


def _sp_pr(el: etree._Element) -> etree._Element | None:
    return el.find("p:spPr", NS)


def geometry(el: etree._Element, proxy) -> dict[str, Any] | None:
    """x/y/w/h/rotation in inches, inherited for placeholders; None when not determinable."""
    tag = local(el)
    if tag == "grpSp":
        xfrm = el.find("p:grpSpPr/a:xfrm", NS)
    elif tag == "graphicFrame":
        xfrm = el.find("p:xfrm", NS)
    else:
        xfrm = el.find("p:spPr/a:xfrm", NS)
    out: dict[str, Any] = {}
    if xfrm is not None and xfrm.find("a:off", NS) is not None and xfrm.find("a:ext", NS) is not None:
        off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
        out = {"x": _in(off.get("x")), "y": _in(off.get("y")), "w": _in(ext.get("cx")), "h": _in(ext.get("cy"))}
        out["rotation"] = round(int(xfrm.get("rot", "0")) / 60000, 2)
        out["_flipH"] = xfrm.get("flipH") in ("1", "true")
        out["_flipV"] = xfrm.get("flipV") in ("1", "true")
        return out
    if proxy is not None:
        try:
            vals = [proxy.left, proxy.top, proxy.width, proxy.height]
        except Exception:  # noqa: BLE001 - inheritance can fail on unusual files
            vals = [None]
        if all(v is not None for v in vals):
            return {"x": _in(vals[0]), "y": _in(vals[1]), "w": _in(vals[2]), "h": _in(vals[3]), "rotation": 0,
                    "_flipH": False, "_flipV": False}
    return None


def _preserved(label: str, schema, geo) -> dict[str, Any]:
    el = blank_element("preserved", schema)
    el["raw.label"] = label
    if geo is None:
        geo = {"x": 0, "y": 0, "w": 0, "h": 0, "rotation": 0}
        el["ui.locked"] = True
    el.update({k: v for k, v in geo.items() if not k.startswith("_")})
    return el


def read_shape(el: etree._Element, part, proxy, theme: Theme, schema, assets: dict[str, str],
               file_sha: str | None) -> dict[str, Any] | None:
    """Convert one top-level spTree child into a designer element (or None to skip it)."""
    tag = local(el)
    if tag not in SHAPE_TAGS:
        return None
    sid = shape_id(el)
    geo = geometry(el, proxy) if tag != "AlternateContent" else None
    c_nv_pr = el.find(".//p:cNvPr", NS)
    name = c_nv_pr.get("name", "") if c_nv_pr is not None else ""
    src = {"file": file_sha, "part": str(part.partname), "id": sid} if file_sha and sid is not None else None

    def finish(out: dict[str, Any]) -> dict[str, Any]:
        out["name"] = name
        if src:
            out["src"] = src
        return out

    if tag == "grpSp":
        n = len([c for c in el if local(c) in SHAPE_TAGS])
        return finish(_preserved(f"Group ({n} shapes)", schema, geo))
    if tag == "graphicFrame":
        uri = el.find("a:graphic/a:graphicData", NS)
        uri = uri.get("uri", "") if uri is not None else ""
        label = "Table" if uri.endswith("/table") else "Chart" if "chart" in uri else \
            "SmartArt diagram" if "diagram" in uri else "Embedded object"
        return finish(_preserved(label, schema, geo))
    if tag in ("AlternateContent", "contentPart"):
        return finish(_preserved("Special content", schema, None))

    nv_pr = el.find(".//p:nvPr", NS)
    ph = nv_pr.find("p:ph", NS) if nv_pr is not None else None
    sp_pr = _sp_pr(el)

    if tag == "cxnSp":
        prst = el.find("p:spPr/a:prstGeom", NS)
        if prst is None or prst.get("prst") not in STRAIGHT_CONNECTORS or geo is None:
            return finish(_preserved("Connector", schema, geo))
        out = blank_element("line", schema)
        out.update({k: v for k, v in geo.items() if k in ("x", "y", "w", "h")})
        out["line.flipH"], out["line.flipV"] = geo["_flipH"], geo["_flipV"]
        out.update(read_line(sp_pr, theme))
        return finish(out)

    if tag == "pic":
        if ph is not None or nv_pr.find("a:videoFile", NS) is not None or nv_pr.find("a:audioFile", NS) is not None:
            return finish(_preserved("Media" if ph is None else "Picture placeholder", schema, geo))
        blip = el.find("p:blipFill/a:blip", NS)
        rid = blip.get(q("r:embed")) if blip is not None else None
        if not rid or rid not in part.rels or geo is None:
            return finish(_preserved("Linked picture", schema, geo))
        blob = part.rels[rid].target_part.blob
        aid = asset_id(blob)
        ctype = part.rels[rid].target_part.content_type
        assets.setdefault(aid, f"data:{ctype};base64," + base64.b64encode(blob).decode())
        out = blank_element("picture", schema)
        out.update({k: v for k, v in geo.items() if not k.startswith("_")})
        out["picture.src"] = "asset:" + aid
        out["picture.alt"] = c_nv_pr.get("descr", "") if c_nv_pr is not None else ""
        src_rect = el.find("p:blipFill/a:srcRect", NS)
        for attr, key in (("l", "crop.left"), ("r", "crop.right"), ("t", "crop.top"), ("b", "crop.bottom")):
            v = src_rect.get(attr) if src_rect is not None else None
            out[key] = round(int(v) / 1000, 2) if v else 0
        out.update({k: v for k, v in read_line(sp_pr, theme).items() if not k.startswith("line.headEnd")
                    and not k.startswith("line.tailEnd")})
        return finish(out)

    # -- p:sp --
    tx_body = el.find("p:txBody", NS)
    if ph is not None:
        ph_type = ph.get("type", "obj")
        if ph_type not in PH_KEYS:
            return finish(_preserved(f"Placeholder ({ph_type})", schema, geo))
        out = blank_element("placeholder", schema)
        out["ph.type"] = ph_type
        if geo is None:
            return finish(_preserved(f"Placeholder ({ph_type})", schema, None))
        out.update({k: v for k, v in geo.items() if not k.startswith("_")})
        out["ph.prompt"] = read_text(tx_body)
        out.update(text_props(tx_body, theme, placeholder=True, for_title=ph_type in ("title", "ctrTitle")))
        out.update(read_fill_fields(sp_pr, theme))
        out.update({k: v for k, v in read_line(sp_pr, theme).items() if not k.startswith("line.headEnd")
                    and not k.startswith("line.tailEnd")})
        return finish(out)

    if sp_pr is not None and sp_pr.find("a:custGeom", NS) is not None:
        return finish(_preserved("Freeform", schema, geo))
    if geo is None:
        return finish(_preserved("Shape", schema, None))
    c_nv_sp_pr = el.find("p:nvSpPr/p:cNvSpPr", NS)
    is_textbox = c_nv_sp_pr is not None and c_nv_sp_pr.get("txBox") in ("1", "true")
    prst = sp_pr.find("a:prstGeom", NS) if sp_pr is not None else None
    if not is_textbox and prst is None:
        return finish(_preserved("Shape", schema, geo))
    kind = "textbox" if is_textbox else "shape"
    out = blank_element(kind, schema)
    out.update({k: v for k, v in geo.items() if not k.startswith("_")})
    if kind == "shape":
        out["shape.type"] = prst.get("prst", "rect")
        effect_lst = sp_pr.find("a:effectLst", NS)
        if effect_lst is not None:
            out["effects.shadow"] = "theme" if len(effect_lst) else "off"
        else:
            ref = el.find("p:style/a:effectRef", NS)
            out["effects.shadow"] = "theme" if ref is not None and ref.get("idx", "0") != "0" else "off"
    out["text.content"] = read_text(tx_body)
    out.update(text_props(tx_body, theme, placeholder=False, for_title=False))
    out.update(read_fill_fields(sp_pr, theme))
    out.update({k: v for k, v in read_line(sp_pr, theme).items() if not k.startswith("line.headEnd")
                and not k.startswith("line.tailEnd")})
    return finish(out)


def read_fill_fields(sp_pr: etree._Element | None, theme: Theme) -> dict[str, Any]:
    ftype, color, alpha = read_fill(sp_pr, theme)
    out: dict[str, Any] = {"fill.type": ftype}
    if color:
        out["fill.color"] = color
    if ftype == "solid":
        out["fill.transparency"] = round(100 - alpha, 1) if alpha is not None else 0
    return out


def read_line(sp_pr: etree._Element | None, theme: Theme) -> dict[str, Any]:
    ln = sp_pr.find("a:ln", NS) if sp_pr is not None else None
    if ln is None:
        return {"line.type": "default"}
    ltype, color, _ = read_fill(ln, theme)
    out: dict[str, Any] = {"line.type": ltype}
    if color:
        out["line.color"] = color
    if ln.get("w") is not None:
        out["line.width"] = round(int(ln.get("w")) / 12700, 2)
    dash = ln.find("a:prstDash", NS)
    if dash is not None and dash.get("val"):
        out["line.dash"] = dash.get("val")
    for tag, key in (("headEnd", "line.headEnd"), ("tailEnd", "line.tailEnd")):
        end = ln.find(f"a:{tag}", NS)
        out[key] = end.get("type", "none") if end is not None else "none"
    return out


# ------------------------------------------------------------------------------------------
# layouts, masters, whole presentation
# ------------------------------------------------------------------------------------------


def theme_for_master(master) -> Theme:
    theme_xml = None
    for rel in master.part.rels.values():
        if rel.reltype == RT.THEME:
            theme_xml = rel.target_part.blob
            theme_part = rel.target_part
    clr_map_el = master._element.find("p:clrMap", NS)
    clr_map = dict(clr_map_el.attrib) if clr_map_el is not None else {}
    theme = Theme(theme_xml, clr_map)
    if theme_xml:
        theme.part = theme_part
    return theme


def read_background(cSld: etree._Element, part, theme: Theme, assets: dict[str, str]) -> dict[str, Any]:
    """Layout background fields: bg.type master | solid | picture | source (+ display color)."""
    bg = cSld.find("p:bg", NS)
    if bg is None:
        return {"bg.type": "master"}
    bg_pr = bg.find("p:bgPr", NS)
    if bg_pr is not None:
        blip = bg_pr.find("a:blipFill/a:blip", NS)
        if blip is not None and blip.get(q("r:embed")) in part.rels:
            target = part.rels[blip.get(q("r:embed"))].target_part
            aid = asset_id(target.blob)
            assets.setdefault(aid, f"data:{target.content_type};base64," + base64.b64encode(target.blob).decode())
            return {"bg.type": "picture", "bg.image": "asset:" + aid}
        ftype, color, _ = read_fill(bg_pr, theme)
        if ftype == "solid":
            return {"bg.type": "solid", "bg.color": color}
        return {"bg.type": "source", "bg.color": color or ""}
    ref = bg.find("p:bgRef", NS)
    color, _ = read_color(ref, theme) if ref is not None else (None, None)
    return {"bg.type": "source", "bg.color": color or ""}


# ------------------------------------------------------------------------------------------
# saved backgrounds: a background's XML, kept so any layout can reuse it
# ------------------------------------------------------------------------------------------

BG_KINDS = {"solidFill": "solid", "gradFill": "gradient", "blipFill": "picture", "pattFill": "pattern",
            "noFill": "none", "grpFill": "group"}


def _embed_assets(tree: etree._Element, part, assets: dict[str, str]) -> None:
    """Replace image references (r:embed=rIdN) in `tree` with ``asset:<id>`` and collect the images.

    Anything else a background could reference (external links) can't travel with it and is dropped.
    """
    r_ns = "{%s}" % NS["r"]
    for node in tree.iter():
        if not isinstance(node.tag, str):
            continue
        for attr, val in list(node.attrib.items()):
            if not attr.startswith(r_ns):
                continue
            rel = part.rels.get(val) if part is not None else None
            if rel is None or rel.is_external or rel.reltype != RT.IMAGE:
                del node.attrib[attr]
                continue
            blob = rel.target_part.blob
            aid = asset_id(blob)
            assets.setdefault(aid, f"data:{rel.target_part.content_type};base64," + base64.b64encode(blob).decode())
            node.set(attr, "asset:" + aid)


def _freeze_colors(tree: etree._Element, theme: Theme) -> None:
    """Turn theme colors into fixed RGB colors, keeping their tint/shade/alpha adjustments."""
    for clr in list(tree.iter(q("a:schemeClr"), q("a:sysClr"))):
        if local(clr) == "schemeClr":
            hex_ = theme.scheme(clr.get("val", ""))
        else:
            hex_ = (clr.get("lastClr") or "").upper() or None
        if not hex_:
            continue
        fixed = etree.Element(q("a:srgbClr"), val=hex_)
        fixed.extend(list(clr))
        fixed.tail = clr.tail
        clr.getparent().replace(clr, fixed)


def _expand_bg_ref(bg: etree._Element, theme: Theme, assets: dict[str, str]) -> None:
    """Replace a theme background reference (p:bgRef) with the fill it stands for."""
    ref = bg.find("p:bgRef", NS)
    if ref is None:
        return
    idx = int(ref.get("idx") or 0)
    color = next((c for c in ref if local(c) in CLR_TAGS), None)
    fill = None
    if idx and theme.root is not None:
        lst, i = ("a:bgFillStyleLst", idx - 1001) if idx >= 1001 else ("a:fillStyleLst", idx - 1)
        styles = theme.root.find(f"a:themeElements/a:fmtScheme/{lst}", NS)
        if styles is not None and 0 <= i < len(styles):
            fill = copy.deepcopy(styles[i])
            _embed_assets(fill, theme.part, assets)
    if fill is None:
        fill = etree.Element(q("a:noFill"))
        if idx and color is not None:
            fill = etree.Element(q("a:solidFill"))
            fill.append(copy.deepcopy(color))
    for ph in list(fill.iter(q("a:schemeClr"))):
        if ph.get("val") == "phClr" and color is not None:
            new = copy.deepcopy(color)
            new.extend(list(ph))
            new.tail = ph.tail
            ph.getparent().replace(ph, new)
    bg_pr = etree.Element(q("p:bgPr"))
    bg_pr.append(fill)
    etree.SubElement(bg_pr, q("a:effectLst"))
    bg.replace(ref, bg_pr)


def background_css(fill: etree._Element | None, theme: Theme) -> str:
    """A CSS approximation of a background fill, for the designer's preview."""
    if fill is None:
        return ""
    name = local(fill)
    if name == "solidFill":
        return read_color(fill, theme)[0] or ""
    if name == "gradFill":
        stops = []
        for gs in fill.findall("a:gsLst/a:gs", NS):
            c, _ = read_color(gs, theme)
            if c:
                stops.append(f"{c} {int(gs.get('pos', '0')) / 1000:g}%")
        if not stops:
            return ""
        if len(stops) == 1:
            stops *= 2
        if fill.find("a:path", NS) is not None:
            return f"radial-gradient(circle, {', '.join(stops)})"
        lin = fill.find("a:lin", NS)
        ang = int(lin.get("ang", "0")) / 60000 if lin is not None else 0
        return f"linear-gradient({(ang + 90) % 360:g}deg, {', '.join(stops)})"
    if name == "pattFill":
        fg = read_color(fill.find("a:fgClr", NS), theme)[0] or "#000000"
        bg = read_color(fill.find("a:bgClr", NS), theme)[0] or "#FFFFFF"
        return f"repeating-linear-gradient(45deg, {fg} 0 2px, {bg} 2px 7px)"
    return ""


def _c14n(el: etree._Element) -> str:
    return etree.tostring(el, method="c14n", exclusive=True).decode()


def read_background_entry(owner: etree._Element, part, theme: Theme, assets: dict[str, str]):
    """(id, entry) for the background of a master, layout or slide element, or None if it has none.

    ``xml`` is the p:bg exactly as in the file, with images as ``asset:<id>``. It is exact when
    the template is built on the same file. ``frozen`` is a self-contained copy for any other
    file: a theme background style (p:bgRef) is expanded and theme colors become RGB.
    """
    bg = owner.find("p:cSld/p:bg", NS)
    if bg is None:
        return None
    theme = theme.with_override(owner)
    orig = copy.deepcopy(bg)
    _embed_assets(orig, part, assets)
    frozen = copy.deepcopy(orig)
    _expand_bg_ref(frozen, theme, assets)
    _freeze_colors(frozen, theme)
    bg_pr = frozen.find("p:bgPr", NS)
    fill = next((c for c in bg_pr if local(c) in FILL_TAGS), None) if bg_pr is not None else None
    kind = BG_KINDS.get(local(fill), "other") if fill is not None else "none"
    image = ""
    if kind == "picture":
        blip = fill.find("a:blip", NS)
        image = blip.get(q("r:embed"), "") if blip is not None else ""
    xml, frozen_xml = _c14n(orig), _c14n(frozen)
    refs = sorted({v[6:] for el in (orig, frozen) for node in el.iter() if isinstance(node.tag, str)
                   for v in node.attrib.values() if v.startswith("asset:")})
    entry = {
        "kind": kind,
        "themed": orig.find("p:bgRef", NS) is not None or orig.find(".//a:schemeClr", NS) is not None,
        "color": read_fill(bg_pr, theme)[1] or "" if bg_pr is not None else "",
        "css": background_css(fill, theme),
        "image": image,
        "xml": xml,
        "frozen": frozen_xml,
        "assets": refs,
    }
    # -- both forms: the same theme reference (p:bgRef) means different fills under different themes --
    return "bg" + hashlib.sha1((xml + "\n" + frozen_xml).encode()).hexdigest()[:12], entry


def add_background(backgrounds: dict[str, Any] | None, owner, part, theme: Theme, assets, name: str,
                   where: str, file_sha: str | None) -> str:
    """Record the background of `owner` in `backgrounds` and return its id ('' if it has none)."""
    if backgrounds is None:
        return ""
    got = read_background_entry(owner, part, theme, assets)
    if got is None:
        return ""
    bid, entry = got
    if bid in backgrounds:
        backgrounds[bid]["usedBy"].append(name)
    else:
        backgrounds[bid] = {"name": name, "where": where, "file": file_sha or "", "usedBy": [name], **entry}
    return bid


def proxies_by_id(shapes) -> dict[int, Any]:
    out = {}
    for s in shapes:
        try:
            out[s.shape_id] = s
        except Exception:  # noqa: BLE001
            pass
    return out


def read_tree(slide_like, theme: Theme, schema, assets, file_sha, skip_placeholders=False) -> list[dict[str, Any]]:
    proxies = proxies_by_id(slide_like.shapes)
    elements = []
    for child in slide_like._element.cSld.spTree:
        if skip_placeholders and child.find(".//p:nvPr/p:ph", NS) is not None:
            continue
        el = read_shape(child, slide_like.part, proxies.get(shape_id(child)), theme, schema, assets, file_sha)
        if el is not None:
            elements.append(el)
    return elements


def read_layout(layout, master_idx: int, theme: Theme, schema, assets, file_sha,
                backgrounds: dict[str, Any] | None = None) -> dict[str, Any]:
    element = layout._element
    out: dict[str, Any] = {
        "name": layout.name or "Layout",
        "showMaster": element.get("showMasterSp") not in ("0", "false"),
        "bg.color": "#FFFFFF",
        "bg.image": "",
        "master": master_idx,
        "elements": read_tree(layout, theme, schema, assets, file_sha),
        "usedBySlides": len(layout.used_by_slides),
    }
    out.update(read_background(element.cSld, layout.part, theme, assets))
    out["bg.library"] = add_background(backgrounds, element, layout.part, theme, assets, out["name"], "layout", file_sha)
    if file_sha:
        out["src"] = {"file": file_sha, "part": str(layout.part.partname)}
    return out


def master_styles(master, theme: Theme) -> dict[str, dict[str, Any]]:
    """Inherited text defaults per placeholder family, for the designer's preview."""
    el = master._element
    styles: dict[str, dict[str, Any]] = {}
    for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
        lvl1 = el.find(f"p:txStyles/p:{tag}/a:lvl1pPr", NS)
        d = read_ppr(lvl1, theme)
        d.update(read_rpr(lvl1.find("a:defRPr", NS) if lvl1 is not None else None, theme))
        styles[key] = d
    for sp in el.findall("p:cSld/p:spTree/p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is None:
            continue
        t = ph.get("type", "obj")
        fam = "title" if t in ("title", "ctrTitle") else "body" if t in ("body", "obj") else t
        base = dict(styles.get("title" if fam == "title" else "body" if fam == "body" else "other", {}))
        tx = sp.find("p:txBody", NS)
        base.update(text_props(tx, theme, placeholder=True, for_title=False))
        styles[fam] = base
    # -- resolve font names for display: '' means the family's theme font --
    for fam, d in styles.items():
        name = d.get("font.name") or ""
        d["font.name"] = name or (theme.major if fam == "title" else theme.minor)
    return styles


def read_presentation(prs, data: bytes, schema: dict[str, Any] | None = None) -> dict[str, Any]:
    schema = schema or load_schema()
    sha = file_id(data)
    assets: dict[str, str] = {}
    backgrounds: dict[str, Any] = {}
    masters, layouts = [], []
    for m_idx, master in enumerate(prs.slide_masters):
        theme = theme_for_master(master)
        bg = read_background(master._element.cSld, master.part, theme, assets)
        bg["bg.library"] = add_background(backgrounds, master._element, master.part, theme, assets,
                                          f"Slide master {m_idx + 1}", "master", sha)
        masters.append({
            "theme": theme.info(),
            "styles": master_styles(master, theme),
            "bg": bg,
            "overlay": read_tree(master, theme, schema, assets, None, skip_placeholders=True),
        })
        for layout in master.slide_layouts:
            layouts.append(read_layout(layout, m_idx, theme, schema, assets, sha, backgrounds))
    for n, slide in enumerate(prs.slides, 1):
        theme = theme_for_master(slide.slide_layout.slide_master)
        add_background(backgrounds, slide._element, slide.part, theme, assets, f"Slide {n}", "slide", sha)
    return {
        "file": sha,
        "width": round(prs.slide_width / EMU_PER_INCH, 3),
        "height": round(prs.slide_height / EMU_PER_INCH, 3),
        "slides": len(prs.slides),
        "masters": masters,
        "theme": masters[0]["theme"] if masters else {},
        "layouts": layouts,
        "backgrounds": backgrounds,
        "assets": assets,
    }


def read_part_elements(slide_like, theme: Theme, schema, file_sha) -> dict[int, dict[str, Any]]:
    """{shape id: element} for one layout, as the importer produced it (used for diffing)."""
    assets: dict[str, str] = {}
    return {e["src"]["id"]: e for e in read_tree(slide_like, theme, schema, assets, file_sha) if e.get("src")}
