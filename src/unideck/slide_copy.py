"""Slides of other presentations as slide templates: see :meth:`SlideTemplate.from_slide`.

A :class:`SlideCopy` takes one slide apart into what new slides are built
from: its background, the fixed shapes that stay as they are (the slide's
own, and those its layout and master show), and the pictures and text that
become the template's options. Whatever those took from the presentation's
layout, master and theme (inherited positions and text styles, theme colors
and fonts, shape styles) is written into them, so the copy looks the same
in any deck.
"""

from __future__ import annotations

import copy
from typing import Dict, List, Optional, Tuple

from lxml import etree
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.image import ImagePart

from .draw import _NS, _placeholder_key, _placeholders, autofit_of, master_text_style, placeholder_bases

SAMPLE_LABEL_NAME = "unideck sample label"  # as in designer/builder.py

Box = Tuple[int, int, int, int]  # left, top, width, height in EMU

_SHAPES = {"sp", "pic", "grpSp", "cxnSp", "graphicFrame"}
_FOOTERS = {"dt", "ftr", "sldNum", "hdr"}
_TITLES = {"title", "ctrTitle"}
_BULLETS = {"buChar", "buAutoNum", "buBlip"}
_HYPERLINKS = {"hlinkClick", "hlinkHover", "hlinkMouseOver"}
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_TOKEN = "unideck:"  # stands in for a relationship id until the copy is put on a slide
_RESERVED = ("deck", "notes", "placeholders")


def _ranks(*groups: str) -> Dict[str, int]:
    """Schema order of an element's children: tags in one group replace each other."""
    return {tag: i for i, group in enumerate(groups) for tag in group.split()}


_FILLS = "noFill solidFill gradFill blipFill pattFill grpFill"
_SHAPE_PROPS = _ranks("xfrm", "custGeom prstGeom", _FILLS, "ln", "effectLst effectDag", "scene3d", "sp3d", "extLst")
_BODY_PROPS = _ranks("prstTxWarp", "noAutofit normAutofit spAutoFit", "scene3d", "sp3d", "flatTx", "extLst")
_PARAGRAPH = _ranks("lnSpc", "spcBef", "spcAft", "buClrTx buClr", "buSzTx buSzPct buSzPts", "buFontTx buFont",
                    "buNone buAutoNum buChar buBlip", "tabLst", "defRPr", "extLst")
_RUN = _ranks("ln", _FILLS, "effectLst effectDag", "highlight", "uLnTx uLn", "uFillTx uFill", "latin", "ea", "cs",
              "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst")
_LINE = _ranks(_FILLS, "prstDash custDash", "round bevel miter", "headEnd", "tailEnd", "extLst")
_LEVELS = ["defPPr"] + [f"lvl{n}pPr" for n in range(1, 10)]
# A picture slot takes on the source picture's outline, shape and effects, not its fill.
_FRAME = {"custGeom", "prstGeom", "ln", "effectLst", "effectDag", "scene3d", "sp3d"}


class _Skip(Exception):
    """A shape that can't be copied (a chart, media, an embedded object)."""


class SlideCopy:
    """One slide of a presentation, ready to be rebuilt in another.

    ``names`` maps the names of shapes on the slide (as in PowerPoint's
    selection pane) to the option they become, or to None to keep them as
    they are. After it's made:

    - ``regions`` is ``(option name, role, box)`` for each picture, text
      and empty table placeholder, in reading order, with role "image",
      "text" or "table" and ``box`` in EMU and on the slide;
    - ``title`` says whether the slide has a title;
    - ``skipped`` names the shapes that couldn't be copied.
    """

    def __init__(self, prs, index: int, names: Dict[str, Optional[str]]) -> None:
        slide = prs.slides[index]
        self.size = (prs.slide_width, prs.slide_height)
        layout = slide.slide_layout
        master = layout.slide_master
        theme_part = master.part.part_related_by(RT.THEME)
        theme = etree.fromstring(theme_part.blob)
        self._theme_part = theme_part
        scheme = theme.find(".//a:clrScheme", _NS)
        self._colors = {etree.QName(el).localname: el[0] for el in (scheme if scheme is not None else []) if len(el)}
        self._fonts = {}  # "+mn-lt" and the like -> typeface
        for key, tag in (("+mj", "majorFont"), ("+mn", "minorFont")):
            for script, short in (("latin", "lt"), ("ea", "ea"), ("cs", "cs")):
                font = theme.find(f".//a:fontScheme/a:{tag}/a:{script}", _NS)
                self._fonts[f"{key}-{short}"] = font.get("typeface", "") if font is not None else ""
        self._styles = {}  # the theme's fill, line, effect and background styles, by list
        for name in ("fillStyleLst", "lnStyleLst", "effectStyleLst", "bgFillStyleLst"):
            styles = theme.find(f".//a:fmtScheme/a:{name}", _NS)
            self._styles[name] = list(styles) if styles is not None else []
        self._map = self._color_map(slide, layout, master)
        self._default_style = prs._element.find("p:defaultTextStyle", _NS)
        self._text_styles = master._element.find("p:txStyles", _NS)
        self._layout_ph = _placeholders(layout._element)
        self._master_ph = _placeholders(master._element)
        self._tokens: Dict[Tuple, str] = {}
        self._resources: List[Tuple] = []
        self.skipped: List[str] = []

        self.background = self._background(slide, layout, master)
        # (element, option name or None, is image), back to front.
        self._items: List[Tuple] = []
        if slide._element.get("showMasterSp") != "0":
            for owner in ([master] if layout._element.get("showMasterSp") != "0" else []) + [layout]:
                for el in owner._element.find("p:cSld/p:spTree", _NS):
                    if _local(el) in _SHAPES and not _placeholder_key(el) and not _hidden(el):
                        self._add_fixed(el, owner.part)
        self._take_slide(slide, names)

        self._shapes = {name: el for el, name, _ in self._items if name is not None}
        self.title = "title" in self._shapes
        self._bulleted = {name for name, el in self._shapes.items() if _bulleted(el)}
        self._frames = {name: [c for c in el.find("p:spPr", _NS) if _local(c) in _FRAME]
                        for el, name, image in self._items if image}

    # ------------------------------------------------------------ building

    def dress(self, slide, size) -> Dict[str, object]:
        """Give ``slide`` (``size`` EMU across and down) the copy's
        background and fixed shapes in place of its master's. Returns, for
        each option, the fixed shape it goes below (None: on top)."""
        sld = slide._element
        sld.set("showMasterSp", "0")
        if self.background is not None:
            c_sld = sld.find("p:cSld", _NS)
            for old in c_sld.findall("p:bg", _NS):
                c_sld.remove(old)
            bg = copy.deepcopy(self.background)
            self._link(bg, slide.part)
            c_sld.insert(0, bg)
        below, waiting = {}, []
        for el, name, _ in self._items:
            if name is not None:
                waiting.append(name)
                continue
            shape = self._instance(slide, el, size)
            _insert(slide, shape, None)
            below.update(dict.fromkeys(waiting, shape))
            waiting = []
        below.update(dict.fromkeys(waiting))
        return below

    def add_text(self, slide, name: str, size, below):
        """The text shape for option ``name``, with the original's text
        still in it, put on ``slide`` below the shape ``below``."""
        el = self._instance(slide, self._shapes[name], size)
        _insert(slide, el, below)
        return slide.shapes._shape_factory(el)

    def autofit(self, name: str) -> Optional[str]:
        """How text option ``name`` fits its text, if it was a placeholder
        whose layout or master says ("shrink", "resize" or "none"); None
        otherwise. A text box's own autofit isn't a template's: PowerPoint
        and python-pptx give one to every text box they make."""
        return self._autofit.get(name)

    def bulleted(self, name: str) -> bool:
        """Whether option ``name``'s text has bullets of its own."""
        return name in self._bulleted

    def box(self, name: str, size) -> Box:
        """Where picture option ``name`` goes on a slide ``size`` EMU across and down."""
        left, top, width, height = next(box for n, _, box in self.regions if n == name)
        sx, sy = size[0] / self.size[0], size[1] / self.size[1]
        return round(left * sx), round(top * sy), round(width * sx), round(height * sy)

    def frame(self, picture, name: str, below) -> None:
        """Give ``picture``, in option ``name``'s slot, the original
        picture's outline, shape and effects, and put it below ``below``."""
        props = picture._element.spPr
        for child in self._frames[name]:
            _put(props, copy.deepcopy(child), _SHAPE_PROPS)
        if below is not None and below.getparent() is not None:
            below.addprevious(picture._element)

    def _instance(self, slide, el, size):
        """A copy of ``el`` for ``slide``: scaled to its size, with its
        relationships made and fresh shape ids."""
        el = copy.deepcopy(el)
        sx, sy = size[0] / self.size[0], size[1] / self.size[1]
        xfrm = _xfrm(el)
        if (sx, sy) != (1, 1) and xfrm is not None:
            for child, keys in ((xfrm.find("a:off", _NS), ("x", "y")), (xfrm.find("a:ext", _NS), ("cx", "cy"))):
                for key, scale in zip(keys, (sx, sy)):
                    if child is not None and child.get(key) is not None:
                        child.set(key, str(round(int(child.get(key)) * scale)))
        self._link(el, slide.part)
        next_id = slide.shapes._next_shape_id
        for i, nv in enumerate(el.iter(qn("p:cNvPr"))):
            nv.set("id", str(next_id + i))
        return el

    def _link(self, el, part) -> None:
        """Swap the tokens in ``el`` for relationships of ``part``."""
        for node in el.iter():
            if not isinstance(node.tag, str):
                continue
            for key, value in node.attrib.items():
                if key.startswith(_R) and value.startswith(_TOKEN):
                    node.set(key, self._relate(part, self._resources[int(value[len(_TOKEN):])]))

    @staticmethod
    def _relate(part, resource) -> str:
        kind, *data = resource
        if kind == "external":
            reltype, url = data
            return part.relate_to(url, reltype, is_external=True)
        blob, content_type, ext = data
        package = part.package
        image = next((p for p in package.iter_parts() if isinstance(p, ImagePart) and p.blob == blob), None)
        if image is None:
            image = ImagePart(package.next_image_partname(ext), content_type, package, blob)
        return part.relate_to(image, RT.IMAGE)

    # -------------------------------------------------------- taking apart

    def _take_slide(self, slide, names: Dict[str, Optional[str]]) -> None:
        """Sort the slide's shapes into fixed ones and options."""
        found = [(el, _name(el)) for el in slide._element.find("p:cSld/p:spTree", _NS) if _local(el) in _SHAPES]
        # The label the template designer puts on its sample slides isn't part of the design.
        found = [(el, name) for el, name in found if name != SAMPLE_LABEL_NAME or name in names]
        unknown = set(names) - {name for _, name in found}
        if unknown:
            have = ", ".join(repr(name) for _, name in found) or "none"
            raise ValueError(f"No shape named {', '.join(map(repr, sorted(unknown)))} on the slide; its shapes are {have}")
        for option in names.values():
            if option is not None and (not isinstance(option, str) or not option.isidentifier() or option in _RESERVED):
                raise ValueError(f"{option!r} can't be an option name")

        taken = []  # (place in self._items, element, role, given name, box) for options
        for el, name in found:
            role = None if _hidden(el) else _role(el)
            if name in names:
                if names[name] is None:
                    role = None
                elif role is None:
                    if _local(el) != "sp":
                        raise ValueError(f"Shape {name!r} holds neither a picture nor text, so it can't be an option")
                    el = copy.deepcopy(el)
                    el.get_or_add_txBody()
                    role = "text"
            if role is None:
                self._add_fixed(el, slide.part)
                continue
            try:
                baked = self._bake(el, slide.part)
            except _Skip:
                self.skipped.append(name)
                continue
            box = _clipped(baked, self.size)
            if box is None:  # off the slide: nothing to fill in
                self._items.append((baked, None, False))
            else:
                self._items.append(None)  # its place in the stacking order, named below
                taken.append((len(self._items) - 1, baked, role, names.get(name), box))

        self.regions = []
        for (spot, el, role, _, box), name in option_names(taken):
            if name == "title" and role != "text":
                raise ValueError(f"A {'table' if role == 'table' else 'picture'} can't be the title")
            self._items[spot] = (el, name, role == "image")
            if name != "title":
                self.regions.append((name, role, box))
        # How each option that was a placeholder fits its text, as its layout or master said (see autofit).
        self._autofit = {name: autofit_of(el.find("p:txBody/a:bodyPr", _NS))
                         for el, name, _ in self._items if name is not None and _placeholder_key(el)}
        for el, name, _ in self._items:  # only a title keeps its placeholder, for the outline view
            if name != "title":
                _drop_placeholder(el)

    def _add_fixed(self, el, part) -> None:
        """Add shape ``el`` (of ``part``) as one that stays as it is."""
        try:
            self._items.append((self._bake(el, part), None, False))
        except _Skip:
            self.skipped.append(_name(el))

    def _background(self, slide, layout, master):
        for owner in (slide, layout, master):
            bg = owner._element.find("p:cSld/p:bg", _NS)
            if bg is None:
                continue
            bg = copy.deepcopy(bg)
            ref = bg.find("p:bgRef", _NS)
            if ref is not None:  # a theme background style: write it out
                props = bg.makeelement(qn("p:bgPr"), {})
                fill = self._style_fill(int(ref.get("idx", "0")), ref[0] if len(ref) else None)
                props.append(fill if fill is not None else props.makeelement(qn("a:noFill"), {}))
                props.append(props.makeelement(qn("a:effectLst"), {}))
                bg.replace(ref, props)
            self._resolve(bg)
            try:
                self._take_rels(bg, owner.part)
            except _Skip:
                return None
            return bg
        return None

    # -------------------------------------------------------------- baking

    def _bake(self, el, part):
        """A copy of shape ``el`` (of ``part``) that no longer depends on
        the presentation's layouts, master or theme. Raises :class:`_Skip`
        for what can't be copied."""
        el = copy.deepcopy(el)
        # Add-in tags live in parts of their own, and connectors' ends name shape ids that change.
        for junk in el.findall(".//p:custDataLst", _NS) + el.findall(".//a:stCxn", _NS) + el.findall(".//a:endCxn", _NS):
            junk.getparent().remove(junk)
        ph = _placeholder_key(el)
        for shape in list(el.iter(qn("p:sp"), qn("p:pic"), qn("p:cxnSp"))):
            font = self._bake_style(shape)
            if shape is el and ph:
                self._inherit(shape, ph, font)
            else:
                self._bake_text(shape, [], None, font)
        self._resolve(el)
        self._take_rels(el, part)
        return el

    def _inherit(self, el, ph, font) -> None:
        """Write what placeholder ``el`` takes from its layout and master
        (position, outline, text styles) into it."""
        bases = placeholder_bases(ph, self._layout_ph, self._master_ph)
        props = el.find("p:spPr", _NS)
        chain = [props] + [b.find("p:spPr", _NS) for b in bases]
        merged = _merge([p for p in chain if p is not None], _SHAPE_PROPS)
        if props is not None:
            el.replace(props, merged)
        kind = _placeholder_key(bases[0])[0] if bases else ph[0]
        self._bake_text(el, bases, kind, font)
        if kind in _TITLES:  # stays a placeholder: nothing may come from the new deck's
            if not any(_local(c) in _FILLS.split() for c in merged):
                _put(merged, merged.makeelement(qn("a:noFill"), {}), _SHAPE_PROPS)
            if merged.find("a:ln", _NS) is None:
                ln = merged.makeelement(qn("a:ln"), {})
                ln.append(ln.makeelement(qn("a:noFill"), {}))
                _put(merged, ln, _SHAPE_PROPS)
            body_pr = el.find("p:txBody/a:bodyPr", _NS)
            for key, default in (("anchor", "t"), ("lIns", "91440"), ("tIns", "45720"), ("rIns", "91440"),
                                 ("bIns", "45720"), ("wrap", "square")):
                if body_pr is not None and body_pr.get(key) is None:
                    body_pr.set(key, default)
            mark = el.find("./*/p:nvPr/p:ph", _NS)
            mark.attrib.clear()
            mark.set("type", kind)

    def _bake_text(self, el, bases, kind: Optional[str], font) -> None:
        """Write the text properties and list styles shape ``el`` inherits
        (from ``bases``, its master's style for placeholders of type
        ``kind``, its theme font ``font`` and the presentation's defaults)
        into its own."""
        body = el.find("p:txBody", _NS)
        if body is None:
            return
        bodies = [body] + [b.find("p:txBody", _NS) for b in bases]
        bodies = [b for b in bodies if b is not None]
        body_props = [b.find("a:bodyPr", _NS) for b in bodies]
        body_props = [b for b in body_props if b is not None]
        merged = _merge(body_props, _BODY_PROPS) if body_props else body.makeelement(qn("a:bodyPr"), {})
        styles = [body.find("a:lstStyle", _NS), font] + [b.find("a:lstStyle", _NS) for b in bodies[1:]]
        if kind is not None and self._text_styles is not None:
            styles.append(self._text_styles.find(f"p:{master_text_style(kind)}", _NS))
        styles = [s for s in styles + [self._default_style] if s is not None]
        lst = body.makeelement(qn("a:lstStyle"), {})
        for level in _LEVELS:
            found = [s.find(f"a:{level}", _NS) for s in styles]
            found = [f for f in found if f is not None]
            if found:
                lst.append(_merge(found, _PARAGRAPH))
        for old in body.findall("a:bodyPr", _NS) + body.findall("a:lstStyle", _NS):
            body.remove(old)
        body.insert(0, merged)
        body.insert(1, lst)

    def _bake_style(self, el):
        """Write what shape ``el``'s theme style gives it (fill, outline,
        effects) into its own properties and drop the style. Returns the
        font and text color it gives, as a list style, or None."""
        style = el.find("p:style", _NS)
        props = el.find("p:spPr", _NS)
        if style is None or props is None:
            return None
        el.remove(style)
        refs = {_local(r): r for r in style}
        has = {_local(c) for c in props}

        def color(ref):
            return ref[0] if ref is not None and len(ref) else None

        ref = refs.get("fillRef")
        if ref is not None and not has & set(_FILLS.split()):
            fill = self._style_fill(int(ref.get("idx", "0")), color(ref))
            if fill is not None:
                _put(props, fill, _SHAPE_PROPS)
        ref = refs.get("lnRef")
        idx = int(ref.get("idx", "0")) if ref is not None else 0
        if 0 < idx <= len(self._styles["lnStyleLst"]):
            line = self._styled(self._styles["lnStyleLst"][idx - 1], color(ref))
            own = props.find("a:ln", _NS)
            _put(props, _merge([own, line], _LINE) if own is not None else line, _SHAPE_PROPS)
        ref = refs.get("effectRef")
        idx = int(ref.get("idx", "0")) if ref is not None else 0
        if 0 < idx <= len(self._styles["effectStyleLst"]) and not has & {"effectLst", "effectDag"}:
            effects = self._styles["effectStyleLst"][idx - 1].find("a:effectLst", _NS)
            if effects is not None and len(effects):
                _put(props, self._styled(effects, color(ref)), _SHAPE_PROPS)
        ref = refs.get("fontRef")
        if ref is None:
            return None
        run = el.makeelement(qn("a:defRPr"), {})
        if color(ref) is not None:
            fill = run.makeelement(qn("a:solidFill"), {})
            fill.append(copy.deepcopy(color(ref)))
            run.append(fill)
        typeface = {"major": "+mj-lt", "minor": "+mn-lt"}.get(ref.get("idx"))
        if typeface:
            run.append(run.makeelement(qn("a:latin"), {"typeface": typeface}))
        lst = el.makeelement(qn("a:lstStyle"), {})
        for level in _LEVELS[1:]:
            lst.append(lst.makeelement(qn(f"a:{level}"), {}))
            lst[-1].append(copy.deepcopy(run))
        return lst

    def _style_fill(self, idx: int, color):
        """The theme's fill style ``idx`` in ``color`` (1-999: shape fills,
        1001 on: background fills), or None for no fill."""
        styles = self._styles["bgFillStyleLst"] if idx > 1000 else self._styles["fillStyleLst"]
        n = idx - 1001 if idx > 1000 else idx - 1
        return self._styled(styles[n], color) if 0 <= n < len(styles) and idx != 1000 else None

    def _styled(self, el, color):
        """A copy of theme style element ``el`` with its placeholder color
        (phClr) as ``color``."""
        el = copy.deepcopy(el)
        for ph in list(el.iter(qn("a:schemeClr"))):
            if ph.get("val") == "phClr":
                new = copy.deepcopy(color) if color is not None else ph.makeelement(qn("a:srgbClr"), {"val": "000000"})
                new.extend(list(ph))
                ph.getparent().replace(ph, new)
        self._take_rels(el, self._theme_part)
        return el

    def _resolve(self, el) -> None:
        """Turn the theme colors and fonts in ``el`` into plain ones."""
        for clr in list(el.iter(qn("a:schemeClr"))):
            val = clr.get("val")
            base = self._colors.get(self._map.get(val, val))
            rgb = (base.get("val") if _local(base) == "srgbClr" else base.get("lastClr")) if base is not None else None
            new = clr.makeelement(qn("a:srgbClr"), {"val": rgb or "000000"})
            if base is not None:
                new.extend(copy.deepcopy(c) for c in base)
            new.extend(list(clr))
            clr.getparent().replace(clr, new)
        for node in list(el.iter()):
            face = node.get("typeface") if isinstance(node.tag, str) else None
            if face and face.startswith("+"):
                if self._fonts.get(face):
                    node.set("typeface", self._fonts[face])
                elif _local(node) in ("ea", "cs"):
                    node.getparent().remove(node)

    def _take_rels(self, el, part) -> None:
        """Swap the relationship ids in ``el`` (of ``part``) for tokens.
        Links to other slides are dropped; charts, media and other parts
        raise :class:`_Skip`."""
        rels = part.rels
        for node in list(el.iter()):
            if not isinstance(node.tag, str):
                continue
            for key, rid in list(node.attrib.items()):
                if not key.startswith(_R) or not rid or rid.startswith(_TOKEN):
                    continue
                if rid not in rels:
                    del node.attrib[key]
                    continue
                rel = rels[rid]
                if rel.is_external:
                    resource = ("external", rel.reltype, rel.target_ref)
                elif rel.reltype == RT.IMAGE:
                    target = rel.target_part
                    resource = ("image", target.blob, target.content_type, target.partname.ext)
                elif _local(node) in _HYPERLINKS:
                    node.getparent().remove(node)
                    break
                else:
                    raise _Skip()
                node.set(key, self._token((part.partname, rid), resource))

    def _token(self, key, resource) -> str:
        if key not in self._tokens:
            self._resources.append(resource)
            self._tokens[key] = f"{_TOKEN}{len(self._resources) - 1}"
        return self._tokens[key]

    @staticmethod
    def _color_map(slide, layout, master) -> Dict[str, str]:
        for owner in (slide, layout):
            override = owner._element.find("p:clrMapOvr/a:overrideClrMapping", _NS)
            if override is not None:
                return dict(override.attrib)
        clr_map = master._element.find("p:clrMap", _NS)
        return dict(clr_map.attrib) if clr_map is not None else {}


# --------------------------------------------------------------------- helpers


def _local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _name(el) -> str:
    nv = el.find("./*/p:cNvPr", _NS)
    return nv.get("name", "") if nv is not None else ""


def _hidden(el) -> bool:
    nv = el.find("./*/p:cNvPr", _NS)
    return nv is not None and nv.get("hidden") in ("1", "true")


def _role(el) -> Optional[str]:
    """What a shape on the slide becomes by default: "image", "text",
    "table" or None (it stays as it is). Empty picture and chart
    placeholders take an image, empty table placeholders a table."""
    tag, ph = _local(el), _placeholder_key(el)
    if tag == "pic" or tag == "sp" and ph and ph[0] in ("pic", "chart"):
        return "image"
    if tag == "sp" and ph and ph[0] == "tbl":
        return "table"
    if tag == "sp" and ph and ph[0] not in _FOOTERS:
        return "text"
    body = el.find("p:txBody", _NS)
    if tag == "sp" and body is not None and "".join(body.itertext()).strip():
        return "text"
    return None


def _xfrm(el):
    for path in ("p:spPr/a:xfrm", "p:grpSpPr/a:xfrm", "p:xfrm"):
        xfrm = el.find(path, _NS)
        if xfrm is not None:
            return xfrm
    return None


def _clipped(el, size) -> Optional[Box]:
    """Shape ``el``'s box, cut to the slide, or None if none of it is on the slide."""
    xfrm = _xfrm(el)
    off = xfrm.find("a:off", _NS) if xfrm is not None else None
    ext = xfrm.find("a:ext", _NS) if xfrm is not None else None
    if off is None or ext is None:
        return None
    x, y = int(off.get("x", "0")), int(off.get("y", "0"))
    left, top = max(x, 0), max(y, 0)
    right, bottom = min(x + int(ext.get("cx", "0")), size[0]), min(y + int(ext.get("cy", "0")), size[1])
    if right <= left or bottom <= top:
        return None
    return left, top, right - left, bottom - top


def options(slide, exclude=()) -> List[Tuple[str, str, object]]:
    """``(option name, role, shape)`` for each top-level shape of a
    python-pptx ``slide`` that :meth:`SlideTemplate.from_slide` would make
    an option, named as it would name them, in reading order, but for the
    shapes whose ids are in ``exclude`` and the designer's sample label.
    Roles are "image" and "text"."""
    taken = []
    for shape in slide.shapes:
        el = shape._element
        role = None if _hidden(el) or shape.shape_id in exclude or shape.name == SAMPLE_LABEL_NAME else _role(el)
        if role is not None:
            box = tuple(getattr(shape, side) or 0 for side in ("left", "top", "width", "height"))
            taken.append((shape, el, role, None, box))
    return [(name, role, shape) for (shape, _, role, _, _), name in option_names(taken)]


def option_names(taken):
    """Name the options ``taken``, tuples ending in (element, role, name
    given or None, box): given names first, then the title and subtitle
    placeholders, then "image", "image_2", ..., "text", "text_2", ... and
    "table", "table_2", ... in reading order. Returns ``(tuple, name)``
    pairs in reading order."""
    given = [t[-2] for t in taken if t[-2] is not None]
    twice = sorted({n for n in given if given.count(n) > 1})
    if twice:
        raise ValueError(f"Two shapes would both be option {twice[0]!r}")
    used, counts, named = set(given), {"image": 0, "text": 0, "table": 0}, []
    for item in _reading_order(taken):
        el, role, name, _ = item[-4:]
        ph = _placeholder_key(el)
        if name is None and role == "text" and ph:
            default = "title" if ph[0] in _TITLES else "subtitle" if ph[0] == "subTitle" else None
            name = default if default not in used else None
        while name is None:
            counts[role] += 1
            candidate = role if counts[role] == 1 else f"{role}_{counts[role]}"
            name = candidate if candidate not in used else None
        used.add(name)
        named.append((item, name))
    return named


def _reading_order(taken):
    """``taken`` (tuples ending in a box) top to bottom in rows, each left
    to right. A shape whose middle is level with the top shape of a row
    is in that row, so a picture fitted lower in its area still reads
    alongside the text beside it."""
    rows = []
    for item in sorted(taken, key=lambda t: t[-1][1]):
        _, top, _, height = item[-1]
        first = rows[-1][0][-1] if rows else None
        if first is not None and first[1] <= top + height / 2 <= first[1] + first[3]:
            rows[-1].append(item)
        else:
            rows.append([item])
    return [item for row in rows for item in sorted(row, key=lambda t: t[-1][0])]


def _bulleted(el) -> bool:
    """Whether text shape ``el``'s list style gives its levels bullets
    (as a body placeholder's does), and its first line doesn't turn them off."""
    body = el.find("p:txBody", _NS)
    if body is None:
        return False
    first = body.find("a:p/a:pPr", _NS)
    if first is not None and any(_local(c) in _BULLETS | {"buNone"} for c in first):
        return False
    level = body.find("a:lstStyle/a:lvl1pPr", _NS)
    return level is not None and any(_local(c) in _BULLETS for c in level)


def _drop_placeholder(el) -> None:
    mark = el.find("./*/p:nvPr/p:ph", _NS)
    if mark is not None:
        mark.getparent().remove(mark)


def _merge(elements, ranks: Dict[str, int]):
    """One element with the attributes and children of ``elements``, each
    taken from the first that has it, as down a chain of inherited styles
    (most specific first). Children of one rank (fills, say) replace each
    other, and ``defRPr`` children are merged in turn."""
    out = elements[0].makeelement(elements[0].tag, {})
    for el in reversed(elements):
        out.attrib.update(el.attrib)
    groups: Dict[Tuple, list] = {}
    for el in elements:
        for child in el:
            name = _local(child)
            if name:
                groups.setdefault((ranks[name], "") if name in ranks else (len(ranks), name), []).append(child)
    for key in sorted(groups):
        first = groups[key][0]
        out.append(_merge(groups[key], _RUN) if _local(first) == "defRPr" else copy.deepcopy(first))
    return out


def _put(parent, child, ranks: Dict[str, int]) -> None:
    """Put ``child`` in ``parent`` where ``ranks`` orders it, in place of
    any child of the same rank."""
    rank = ranks[_local(child)]
    for old in [c for c in parent if ranks.get(_local(c)) == rank]:
        parent.remove(old)
    later = next((c for c in parent if ranks.get(_local(c), len(ranks)) > rank), None)
    if later is not None:
        later.addprevious(child)
    else:
        parent.append(child)


def _insert(slide, el, below) -> None:
    """Put shape ``el`` on ``slide``, below shape ``below`` if it's still there, else on top."""
    if below is not None and below.getparent() is not None:
        below.addprevious(el)
    else:
        slide.shapes._spTree.insert_element_before(el, "p:extLst")
