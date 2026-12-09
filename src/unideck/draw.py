"""Draw slides with Pillow alone: the preview renderer used when LibreOffice
isn't installed.

It understands what unideck puts on slides and the common parts of
templates: backgrounds, the pictures and shapes on slide masters and
layouts, placeholder positions and inherited text styles, theme colors and
fonts, solid and gradient fills, custom shapes and tables. Charts, shape
rotation, effects such as shadows, and finer text features (columns,
letter spacing, vertical text) are simplified or skipped, so a picture
from here is a close approximation, not an exact rendering.
"""

from __future__ import annotations

import colorsys
import io
import math
import os
import re
import sys
from functools import lru_cache
from importlib.util import find_spec
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from lxml import etree
from PIL import Image, ImageChops, ImageDraw, ImageFont
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

from .render import RenderError

RGBA = Tuple[int, int, int, int]

_NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
_SUPERSAMPLE = 2  # draw at twice the size and scale down, for smooth edges
_EMU_PER_PT = 12700
_FILLS = {"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"}
_BULLETS = {"buNone", "buChar", "buAutoNum", "buBlip"}
_NO_TABLE_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # PowerPoint's "No Style, No Grid"
_MEDIUM_2_ACCENT_1 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"  # "Medium Style 2 - Accent 1", python-pptx's default
_LINE_SHAPES = {"line", "straightConnector1", "bentConnector2", "bentConnector3", "curvedConnector3"}
# Preset dashes as (dash, gap, ...) lengths in line widths, as PowerPoint draws them.
_DASHES = {
    "sysDot": (1, 1), "sysDash": (3, 1), "dash": (4, 3), "dashDot": (4, 3, 1, 3), "lgDash": (8, 3),
    "lgDashDot": (8, 3, 1, 3), "lgDashDotDot": (8, 3, 1, 3, 1, 3), "sysDashDot": (3, 1, 1, 1),
    "sysDashDotDot": (3, 1, 1, 1, 1, 1),
}
_PRESET_COLORS = {"black": (0, 0, 0), "white": (255, 255, 255), "red": (255, 0, 0), "green": (0, 128, 0),
                  "blue": (0, 0, 255), "yellow": (255, 255, 0), "gray": (128, 128, 128)}
# A layout placeholder of this type inherits from the master's placeholder of that type.
_MASTER_TYPE = {"ctrTitle": "title", "subTitle": "body", "obj": "body", "pic": "body", "chart": "body",
                "tbl": "body", "dgm": "body", "media": "body", "clipArt": "body"}
# Symbol-font bullet characters, as the Unicode character they look like.
_SYMBOL_BULLETS = {"§": "▪", "Ø": "➢", "ü": "✓", "q": "❑", "v": "❖", "n": "■", "l": "●", "o": "○"}


def draw_slide(prs, slide, width: int, *, number: int = 1) -> Image.Image:
    """Draw ``slide`` of ``prs`` as an RGB image ``width`` pixels wide.

    ``number`` is shown by slide-number fields.
    """
    image = _Drawer(prs, slide, width * _SUPERSAMPLE, number).draw()
    height = round(width * prs.slide_height / prs.slide_width)
    return image.resize((width, height), Image.LANCZOS)


# ----------------------------------------------------------------------- slide


class _Drawer:
    def __init__(self, prs, slide, width: int, number: int) -> None:
        self.slide = slide
        self.layout = slide.slide_layout
        self.master = self.layout.slide_master
        self.number = number
        self.scale = width / prs.slide_width  # pixels per EMU
        self.size = (width, round(prs.slide_height * self.scale))
        self.theme = _Theme(self.master)
        self.default_style = prs._element.find("p:defaultTextStyle", _NS)
        self.text_styles = self.master._element.find("p:txStyles", _NS)
        self.layout_ph = _placeholders(self.layout._element)
        self.master_ph = _placeholders(self.master._element)

    def draw(self) -> Image.Image:
        self.img = Image.new("RGB", self.size, "white")
        self.pen = ImageDraw.Draw(self.img, "RGBA")
        self._background()
        if self.slide._element.get("showMasterSp") != "0":
            if self.layout._element.get("showMasterSp") != "0":
                self._tree(self.master._element.find("p:cSld/p:spTree", _NS), self.master.part, _Transform(self.scale), on_slide=False)
            self._tree(self.layout._element.find("p:cSld/p:spTree", _NS), self.layout.part, _Transform(self.scale), on_slide=False)
        self._tree(self.slide._element.find("p:cSld/p:spTree", _NS), self.slide.part, _Transform(self.scale), on_slide=True)
        return self.img

    def _background(self) -> None:
        for owner in (self.slide, self.layout, self.master):
            bg = owner._element.find("p:cSld/p:bg", _NS)
            if bg is None:
                continue
            box = (0, 0) + self.img.size
            props = bg.find("p:bgPr", _NS)
            if props is not None:
                fill = _fill_of(props)
                if fill is not None:
                    self._paint(fill, box, owner.part)
            else:  # a:bgRef: a theme background style; use its color
                ref = bg.find("p:bgRef", _NS)
                color = self.theme.color(ref[0]) if ref is not None and len(ref) else None
                if color:
                    self.pen.rectangle(box, fill=color)
            return

    # -------------------------------------------------------------- shapes

    def _tree(self, tree, part, tf: "_Transform", on_slide: bool) -> None:
        for el in tree:
            tag = etree.QName(el).localname
            if tag not in ("sp", "pic", "grpSp", "cxnSp", "graphicFrame"):
                continue
            nv = el.find("./*/p:cNvPr", _NS)
            if nv is not None and nv.get("hidden") in ("1", "true"):
                continue
            ph = _placeholder_key(el)
            if ph and not on_slide:
                continue  # layout and master placeholders only shape slides' placeholders
            bases = self._bases(ph) if ph else []
            if tag == "grpSp":
                xfrm = el.find("p:grpSpPr/a:xfrm", _NS)
                self._tree(el, part, tf.group(xfrm) if xfrm is not None else tf, on_slide)
                continue
            props = [p for p in [_props(el)] + [_props(b) for b in bases] if p is not None]
            xfrm = _xfrm(el, props)
            if xfrm is None:
                continue
            box, flip_h, flip_v = tf.box(xfrm)
            if tag == "pic":
                self._picture(el, props, box, flip_h, flip_v, part)
            elif tag == "graphicFrame":
                self._frame(el, box, part)
            else:
                self._shape(el, props, box, flip_h, flip_v, part)
                if tag == "sp":
                    self._text(el, ph, bases, box)

    def _bases(self, ph) -> list:
        return placeholder_bases(ph, self.layout_ph, self.master_ph)

    def _shape(self, el, props, box, flip_h, flip_v, part) -> None:
        style = el.find("p:style", _NS)
        geom = next((g for p in props for g in p if etree.QName(g).localname in ("prstGeom", "custGeom")), None)
        preset = geom.get("prst") if geom is not None and etree.QName(geom).localname == "prstGeom" else None
        line = self._line(props, style)
        if etree.QName(el).localname == "cxnSp" or preset in _LINE_SHAPES:
            if line:
                x0, y0, x1, y1 = box
                if flip_h:
                    x0, x1 = x1, x0
                if flip_v:
                    y0, y1 = y1, y0
                self._polyline([(x0, y0), (x1, y1)], *line)
            return

        outline = _outline(geom, box)
        fill = next((f for f in map(_fill_of, props) if f is not None), None)
        if fill is not None:
            self._paint(fill, box, part, outline)
        elif style is not None:
            self._paint_ref(style.find("a:fillRef", _NS), box, outline)
        if line:
            self._stroke(outline, box, *line)

    def _picture(self, el, props, box, flip_h, flip_v, part) -> None:
        image = self._blip(el.find("p:blipFill", _NS), part)
        w, h = max(1, box[2] - box[0]), max(1, box[3] - box[1])
        geom = next((g for p in props for g in p if etree.QName(g).localname in ("prstGeom", "custGeom")), None)
        outline = _outline(geom, box)
        if image is None:  # a format Pillow can't read (e.g. EMF) or a linked file
            self.pen.rectangle(box, fill=(229, 231, 235, 255), outline=(156, 163, 175, 255))
        else:
            if flip_h:
                image = image.transpose(Image.FLIP_LEFT_RIGHT)
            if flip_v:
                image = image.transpose(Image.FLIP_TOP_BOTTOM)
            self._composite(image.resize((w, h), Image.LANCZOS), box, outline)
        line = self._line(props, el.find("p:style", _NS))
        if line:
            self._stroke(outline, box, *line)

    def _frame(self, el, box, part) -> None:
        """Tables, drawn cell by cell; charts and diagrams: a labeled gray box."""
        data = el.find("a:graphic/a:graphicData", _NS)
        tbl = data.find("a:tbl", _NS) if data is not None else None
        if tbl is not None:
            self._table(tbl, box, part)
            return
        uri = data.get("uri", "") if data is not None else ""
        kind = next((k for k in ("table", "chart", "diagram") if k in uri), "object")
        self.pen.rectangle(box, fill=(243, 244, 246, 255), outline=(156, 163, 175, 255), width=2)
        font = _font(_font_path("", False, False), max(10, (box[3] - box[1]) // 10))
        self.pen.text(((box[0] + box[2]) / 2, (box[1] + box[3]) / 2), kind, font=font,
                      fill=(107, 114, 128, 255), anchor="mm")

    # -------------------------------------------------------------- tables

    def _table(self, tbl, box, part) -> None:
        """A table: each cell's fill, then its text, then the lines. Of
        PowerPoint's table styles, python-pptx's default is drawn as it
        looks; others get a light grid where cells have no lines of their own."""
        xs, ys, cells = self._table_layout(tbl, box)
        style = (tbl.findtext("a:tblPr/a:tableStyleId", "", _NS) or "").strip()
        styled = bool(style) and style != _NO_TABLE_STYLE
        medium = style == _MEDIUM_2_ACCENT_1
        for r, c, tc, span_c, span_r in cells:
            rect = (round(xs[c]), round(ys[r]), round(xs[c + span_c]), round(ys[r + span_r]))
            tc_pr = tc.find("a:tcPr", _NS)
            fill = _fill_of(tc_pr) if tc_pr is not None else None
            header = medium and r == 0 and tbl.find("a:tblPr", _NS).get("firstRow") in ("1", "true")
            if fill is not None:
                self._paint(fill, rect, part)
            elif medium:
                self.pen.rectangle((rect[0], rect[1], rect[2] - 1, rect[3] - 1), fill=self._medium_fill(tbl, r))
            layout, (left, top, right, bottom), anchor = self._cell_layout(
                tc, rect, (255, 255, 255, 255) if header else None)
            height = layout.height()
            y = top if anchor == "t" else bottom - height if anchor == "b" else top + (bottom - top - height) / 2
            layout.draw(self.pen, left, right, y)
        for r, c, tc, span_c, span_r in cells:
            x0, y0, x1, y1 = xs[c], ys[r], xs[c + span_c], ys[r + span_r]
            tc_pr = tc.find("a:tcPr", _NS)
            for side, points in (("lnL", ((x0, y0), (x0, y1))), ("lnR", ((x1, y0), (x1, y1))),
                                 ("lnT", ((x0, y0), (x1, y0))), ("lnB", ((x0, y1), (x1, y1)))):
                ln = tc_pr.find(f"a:{side}", _NS) if tc_pr is not None else None
                line = self._cell_line(ln) if ln is not None else None
                if line is None and ln is None and medium:
                    line = ((255, 255, 255, 255), max(1, round(12700 * self.scale)))
                elif line is None and ln is None and styled:
                    line = ((209, 213, 219, 255), 1)  # a table style's lines, which aren't read: a light grid
                if line is not None:
                    self.pen.line(points, fill=line[0], width=line[1])

    def _medium_fill(self, tbl, row: int) -> RGBA:
        """A cell's fill in "Medium Style 2 - Accent 1": the accent color in
        the header, and tints of it (40% in banded rows, 20% elsewhere)."""
        tbl_pr = tbl.find("a:tblPr", _NS)
        first = tbl_pr.get("firstRow") in ("1", "true")
        accent = self.theme.color_named("accent1")
        if first and row == 0:
            return accent
        banded = tbl_pr.get("bandRow") in ("1", "true") and (row - first) % 2 == 0
        tint = 0.4 if banded else 0.2
        lin = [_linear(v / 255) for v in accent[:3]]
        return tuple(round(_srgb(c + (1 - c) * (1 - tint)) * 255) for c in lin) + (255,)

    def _cell_line(self, ln) -> Optional[Tuple[RGBA, int]]:
        fill = _fill_of(ln)
        if fill is None or etree.QName(fill).localname != "solidFill" or not len(fill):
            return None
        return self.theme.color(fill[0]), max(1, round(int(ln.get("w", "12700")) * self.scale))

    def _table_layout(self, tbl, box):
        """``(column edges, row edges, cells)`` of a table drawn in ``box``,
        in pixels. Rows are as tall as their text needs, or their own height
        if that's more. Cells are ``(row, column, a:tc, columns spanned,
        rows spanned)``, leaving out those a merged cell covers."""
        widths = [int(col.get("w", "0")) for col in tbl.findall("a:tblGrid/a:gridCol", _NS)]
        sx = (box[2] - box[0]) / sum(widths) if sum(widths) else self.scale
        xs = [float(box[0])]
        for width in widths:
            xs.append(xs[-1] + width * sx)
        rows = tbl.findall("a:tr", _NS)
        cells, heights = [], []
        for r, tr in enumerate(rows):
            height = int(tr.get("h", "0")) * self.scale
            for c, tc in enumerate(tr.findall("a:tc", _NS)[:len(widths)]):
                if tc.get("hMerge") in ("1", "true") or tc.get("vMerge") in ("1", "true"):
                    continue
                span_c = min(int(tc.get("gridSpan", "1")), len(widths) - c)
                span_r = min(int(tc.get("rowSpan", "1")), len(rows) - r)
                cells.append((r, c, tc, span_c, span_r))
                if span_r == 1:
                    rect = (xs[c], 0, xs[c + span_c], 0)
                    layout, (_, top, _, _), _ = self._cell_layout(tc, rect)
                    margins = top - rect[1] + self._cell_margin(tc, "marB", 45720)
                    height = max(height, layout.height() + margins)
            heights.append(height)
        ys = [float(box[1])]
        for height in heights:
            ys.append(ys[-1] + height)
        return xs, ys, cells

    def _cell_margin(self, tc, side: str, default: int) -> float:
        tc_pr = tc.find("a:tcPr", _NS)
        return int(tc_pr.get(side, default) if tc_pr is not None else default) * self.scale

    def _cell_layout(self, tc, rect, color=None):
        """``(layout, text area, anchor)`` for the text of table cell ``tc``
        filling ``rect``; ``color`` is a table style's text color, if any."""
        left = rect[0] + self._cell_margin(tc, "marL", 91440)
        right = rect[2] - self._cell_margin(tc, "marR", 91440)
        top = rect[1] + self._cell_margin(tc, "marT", 45720)
        bottom = rect[3] - self._cell_margin(tc, "marB", 45720)
        body = tc.find("a:txBody", _NS)
        styles = [body.find("a:lstStyle", _NS)] if body is not None else []
        # The master's style for other text, below a table style's text color.
        other = self.text_styles.find("p:otherStyle", _NS) if self.text_styles is not None else None
        layout = _TextLayout(self, [s for s in styles if s is not None],
                             other if other is not None else self.default_style, color, 1.0, 0.0, max(right - left, 1))
        for p in (body.findall("a:p", _NS) if body is not None else []):
            layout.add_paragraph(p)
        tc_pr = tc.find("a:tcPr", _NS)
        anchor = tc_pr.get("anchor", "t") if tc_pr is not None else "t"
        return layout, (left, top, right, bottom), anchor

    # ------------------------------------------------------------- filling

    def _paint(self, fill, box, part, outline=None) -> None:
        w, h = max(1, box[2] - box[0]), max(1, box[3] - box[1])
        kind = etree.QName(fill).localname
        if kind == "solidFill" and len(fill):
            color = self.theme.color(fill[0])
            if outline is None and (color is None or color[3] == 255):  # drawn straight on: no transparency
                self.pen.rectangle((box[0], box[1], box[2] - 1, box[3] - 1), fill=color)
                return
            layer = Image.new("RGBA", (w, h), color)
        elif kind == "pattFill":
            fg = fill.find("a:fgClr", _NS)
            if fg is None or not len(fg):
                return
            layer = Image.new("RGBA", (w, h), self.theme.color(fg[0]))
        elif kind == "gradFill":
            layer = self._gradient(fill, (w, h))
        elif kind == "blipFill":
            layer = self._blip(fill, part)
            layer = layer.resize((w, h), Image.LANCZOS) if layer is not None else None
        else:
            return
        if layer is not None:
            self._composite(layer, box, outline)

    def _paint_ref(self, ref, box, outline) -> None:
        """A shape style's fill reference: approximated by its color."""
        if ref is None or ref.get("idx", "0") == "0" or not len(ref):
            return
        color = self.theme.color(ref[0])
        layer = Image.new("RGBA", (max(1, box[2] - box[0]), max(1, box[3] - box[1])), color)
        self._composite(layer, box, outline)

    def _composite(self, layer: Image.Image, box, outline=None) -> None:
        alpha = layer.getchannel("A") if layer.mode == "RGBA" else Image.new("L", layer.size, 255)
        if outline is not None:
            alpha = ImageChops.multiply(alpha, _mask(outline, box, layer.size))
        self.img.paste(layer.convert("RGB"), box[:2], alpha)

    def _gradient(self, grad, size) -> Optional[Image.Image]:
        stops = sorted(
            (int(gs.get("pos", "0")) / 100000, self.theme.color(gs[0]))
            for gs in grad.findall("a:gsLst/a:gs", _NS) if len(gs)
        )
        if not stops:
            return None
        if grad.find("a:path", _NS) is not None:  # radial: the first stop at the center
            ramp = Image.radial_gradient("L").resize(size)
        else:
            lin = grad.find("a:lin", _NS)
            ramp = _linear_ramp(size, int(lin.get("ang", "0")) / 60000 if lin is not None else 0)
        return Image.merge("RGBA", [ramp.point(lut) for lut in _stop_luts(stops)])

    def _blip(self, blip_fill, part) -> Optional[Image.Image]:
        """The picture of a blip fill as RGBA, cropped and with color effects applied."""
        blip = blip_fill.find("a:blip", _NS) if blip_fill is not None else None
        rid = blip.get(qn("r:embed")) if blip is not None else None
        try:
            with Image.open(io.BytesIO(part.related_part(rid).blob)) as im:
                image = im.convert("RGBA")
        except Exception:
            return None
        crop = blip_fill.find("a:srcRect", _NS)
        if crop is not None:
            w, h = image.size
            l, t, r, b = (int(crop.get(k, "0")) / 100000 for k in ("l", "t", "r", "b"))
            box = (round(l * w), round(t * h), round(w - r * w), round(h - b * h))
            if box[2] > box[0] and box[3] > box[1]:
                image = image.crop(box)
        for effect in blip:
            name = etree.QName(effect).localname
            if name == "lum":
                image = _lum(image, int(effect.get("bright", "0")) / 100000, int(effect.get("contrast", "0")) / 100000)
            elif name == "grayscl":
                image = Image.merge("RGBA", [image.convert("L")] * 3 + [image.getchannel("A")])
            elif name == "alphaModFix":
                amount = int(effect.get("amt", "100000")) / 100000
                image.putalpha(image.getchannel("A").point(lambda v: round(v * amount)))
        return image

    def _line(self, props, style) -> Optional[Tuple[RGBA, int, Optional[Tuple[int, ...]]]]:
        """Outline color, width (pixels) and dash pattern (None for solid) of
        a shape, or None for no outline."""
        ln = next((p.find("a:ln", _NS) for p in props if p.find("a:ln", _NS) is not None), None)
        width = int(ln.get("w", "9525")) if ln is not None and ln.get("w") else None
        fill = _fill_of(ln) if ln is not None else None
        if fill is not None:
            kind = etree.QName(fill).localname
            if kind == "solidFill" and len(fill):
                color = self.theme.color(fill[0])
            elif kind == "gradFill":
                stop = fill.find("a:gsLst/a:gs", _NS)
                color = self.theme.color(stop[0]) if stop is not None and len(stop) else None
            else:
                return None
        else:
            ref = style.find("a:lnRef", _NS) if style is not None else None
            if ref is None or ref.get("idx", "0") == "0" or not len(ref):
                return None
            color = self.theme.color(ref[0])
            width = width or 6350 * (1 + 2 * int(ref.get("idx")))
        if not color or not width:
            return None
        dash = ln.find("a:prstDash", _NS) if ln is not None else None
        return color, max(1, round(width * self.scale)), _DASHES.get(dash.get("val")) if dash is not None else None

    def _stroke(self, outline, box, color, width, dash=None) -> None:
        kind, data = outline
        x0, y0, x1, y1 = box[0], box[1], box[2] - 1, box[3] - 1
        if kind == "rect" and dash:
            half = width // 2  # inside the box, as a solid outline is drawn
            x0, y0, x1, y1 = x0 + half, y0 + half, x1 - half, y1 - half
            self._polyline([(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)], color, width, dash)
        elif kind == "rect":
            self.pen.rectangle((x0, y0, x1, y1), outline=color, width=width)
        elif kind == "round":
            self.pen.rounded_rectangle((x0, y0, x1, y1), radius=data, outline=color, width=width)
        elif kind == "ellipse":
            self.pen.ellipse((x0, y0, x1, y1), outline=color, width=width)
        else:
            for points, closed in data:
                pts = [(x0 + x, y0 + y) for x, y in points]
                if closed:
                    pts.append(pts[0])
                if len(pts) > 1:
                    self._polyline(pts, color, width, dash)

    def _polyline(self, points, color, width, dash=None) -> None:
        """A line through ``points``, dashed by the ``dash`` pattern if given."""
        for piece in _dashed(points, [n * width for n in dash]) if dash else [points]:
            self.pen.line(piece, fill=color, width=width, joint="curve")

    # ---------------------------------------------------------------- text

    def _text(self, el, ph, bases, box) -> None:
        laid = self._lay_out_text(el, ph, bases, box)
        if laid is None:
            return
        layout, (left, top, right, bottom), anchor = laid
        height = layout.height()
        y = top if anchor == "t" else bottom - height if anchor == "b" else top + (bottom - top - height) / 2
        layout.draw(self.pen, left, right, y)

    def _lay_out_text(self, el, ph, bases, box, fit: Optional[Tuple[float, float]] = None):
        """``(layout, text area, anchor)`` for the text of shape ``el``, or
        None if it has none. ``fit`` is a ``(font scale, line spacing cut)``
        to use instead of the shape's own autofit."""
        body = el.find("p:txBody", _NS)
        if body is None or not "".join(body.itertext()).strip():
            return None
        bodies = [body] + [b.find("p:txBody", _NS) for b in bases]
        bodies = [b for b in bodies if b is not None]
        body_pr = [b.find("a:bodyPr", _NS) for b in bodies]
        body_pr = [b for b in body_pr if b is not None]

        def body_attr(name, default):
            return next((b.get(name) for b in body_pr if b.get(name) is not None), default)

        insets = [int(body_attr(k, d)) * self.scale for k, d in
                  (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720))]
        left, top = box[0] + insets[0], box[1] + insets[1]
        right, bottom = box[2] - insets[2], box[3] - insets[3]
        wrap = body_attr("wrap", "square") != "none"
        autofit = body.find("a:bodyPr/a:normAutofit", _NS)
        font_scale = int(autofit.get("fontScale", "100000")) / 100000 if autofit is not None else 1.0
        spacing_cut = int(autofit.get("lnSpcReduction", "0")) / 100000 if autofit is not None else 0.0
        if fit is not None:
            font_scale, spacing_cut = fit

        styles = [b.find("a:lstStyle", _NS) for b in bodies]
        kind = ph[0] if ph else None
        if kind is not None and bases:
            kind = _placeholder_key(bases[0])[0]
        if kind is not None and self.text_styles is not None:
            styles.append(self.text_styles.find(f"p:{master_text_style(kind)}", _NS))
        styles = [s for s in styles if s is not None]

        # The font color in a shape's style outranks the presentation-wide text style.
        font_ref = el.find("p:style/a:fontRef", _NS)
        color = self.theme.color(font_ref[0]) if font_ref is not None and len(font_ref) else None
        layout = _TextLayout(self, styles, self.default_style, color,
                             font_scale, spacing_cut, right - left if wrap else None)
        for p in body.findall("a:p", _NS):
            layout.add_paragraph(p)
        return layout, (left, top, right, bottom), body_attr("anchor", "t")


class TextMeasure:
    """Measures the text of shapes on one slide as the built-in renderer
    lays it out, to tell whether it fits its box."""

    _WIDTH = 2560  # pixels across the slide: fine enough for font sizes to the point

    def __init__(self, prs, slide) -> None:
        self.d = _Drawer(prs, slide, self._WIDTH, 1)

    def overflow(self, el, font_scale: float = 1.0, spacing_cut: float = 0.0) -> float:
        """How much taller than the room in its box the text of shape ``el``
        is, as a fraction of that room (0 if it fits), at ``font_scale``
        and with line spacing cut by ``spacing_cut``."""
        ph = _placeholder_key(el)
        bases = self.d._bases(ph) if ph else []
        xfrm = _xfrm(el, [p for p in [_props(el)] + [_props(b) for b in bases] if p is not None])
        if xfrm is None:
            return 0.0
        box = _Transform(self.d.scale).box(xfrm)[0]
        if box[2] <= box[0] or box[3] <= box[1]:
            return 0.0  # a box with no size has no room to compare with
        laid = self.d._lay_out_text(el, ph, bases, box, (font_scale, spacing_cut))
        if laid is None:
            return 0.0
        layout, (_, top, _, bottom), _ = laid
        room = max(bottom - top, 1)
        return max(0.0, layout.height() / room - 1)

    def placeholder_autofit(self, el) -> Optional[str]:
        """How placeholder ``el``'s layout (or, failing that, its master)
        has its text fit: "shrink" (shrink text on overflow), "resize"
        (resize the shape to fit its text), "none", or None if neither
        says, or ``el`` isn't a placeholder."""
        ph = _placeholder_key(el)
        for base in self.d._bases(ph) if ph else []:
            fit = autofit_of(base.find("p:txBody/a:bodyPr", _NS))
            if fit is not None:
                return fit
        return None

    def table_rows(self, frame) -> List[int]:
        """The height (EMU) each row of the table in ``frame`` (a
        graphicFrame) needs: its text's, or its own height if that's more."""
        xfrm = frame.find("p:xfrm", _NS)
        tbl = frame.find("a:graphic/a:graphicData/a:tbl", _NS)
        if xfrm is None or tbl is None:
            return []
        box = _Transform(self.d.scale).box(xfrm)[0]
        _, ys, _ = self.d._table_layout(tbl, box)
        return [round((b - a) / self.d.scale) for a, b in zip(ys, ys[1:])]


class _TextLayout:
    """Paragraphs of one text body, wrapped into lines."""

    def __init__(self, drawer: _Drawer, styles, weak_style, shape_color, font_scale, spacing_cut,
                 wrap_width) -> None:
        self.d = drawer
        self.styles = styles  # list styles, most specific first
        self.weak_style = weak_style  # the presentation's, outranked by shape_color
        self.shape_color = shape_color
        self.font_scale = font_scale
        self.spacing_cut = spacing_cut
        self.wrap_width = wrap_width
        self.lines: List[dict] = []
        self.counters: Dict[int, int] = {}

    def add_paragraph(self, p) -> None:
        d = self.d
        p_pr = p.find("a:pPr", _NS)
        level = int(p_pr.get("lvl", "0")) if p_pr is not None else 0
        chain = ([p_pr] if p_pr is not None else []) + [
            s.find(f"a:lvl{level + 1}pPr", _NS) for s in self.styles]
        chain = [c for c in chain if c is not None]
        weak = self.weak_style.find(f"a:lvl{level + 1}pPr", _NS) if self.weak_style is not None else None
        if weak is not None:
            chain.append(weak)

        def attr(name, default):
            return next((c.get(name) for c in chain if c.get(name) is not None), default)


        def child(tag):
            return next((c.find(tag, _NS) for c in chain if c.find(tag, _NS) is not None), None)

        defaults = [c.find("a:defRPr", _NS) for c in chain]
        weak_default = defaults[-1] if weak is not None else None
        defaults = [c for c in defaults if c is not None]
        runs = []  # (text, font, color, underline)
        for r in p:
            name = etree.QName(r).localname
            if name in ("r", "fld"):
                text = r.findtext("a:t", "", _NS).replace("\t", "    ")
                if name == "fld" and r.get("type") == "slidenum":
                    text = str(d.number)
                r_pr = r.find("a:rPr", _NS)
                props = ([r_pr] if r_pr is not None else []) + defaults
                runs.append((self._case(text, props),) + self._run_style(props, weak_default))
            elif name == "br":
                runs.append(("\n", None, None, False))
        end = p.find("a:endParaRPr", _NS)
        end_style = self._run_style(([end] if end is not None else []) + defaults, weak_default)

        margin = int(attr("marL", "0")) * d.scale
        indent = int(attr("indent", "0")) * d.scale
        first_font = next((r[1] for r in runs if r[1] is not None), end_style[0])
        first_color = next((r[2] for r in runs if r[1] is not None), end_style[1])
        bullet = self._bullet(chain, level, first_font, first_color) if any(r[0].strip() for r in runs) else None
        # A bullet hangs at marL + indent, with the text at marL; with no
        # hanging indent the text follows the bullet.
        first_x = margin + indent
        if bullet is not None:
            first_x = margin if indent < 0 else first_x + bullet[1].getlength(bullet[0] + " ")
        size = first_font.size

        spacing = child("a:lnSpc")
        before, after = child("a:spcBef"), child("a:spcAft")
        lines = self._wrap(runs, first_x, margin) or [{"x": first_x, "segments": []}]
        for i, line in enumerate(lines):
            fonts = [s[1] for s in line["segments"]] or [end_style[0]]
            ascent = max(f.getmetrics()[0] for f in fonts)
            descent = max(f.getmetrics()[1] for f in fonts)
            if spacing is not None and spacing.find("a:spcPts", _NS) is not None:
                height = int(spacing.find("a:spcPts", _NS).get("val")) / 100 * _EMU_PER_PT * d.scale
            else:
                pct = int(spacing.find("a:spcPct", _NS).get("val")) / 100000 if spacing is not None and \
                    spacing.find("a:spcPct", _NS) is not None else 1.0
                height = (ascent + descent) * pct * (1 - self.spacing_cut)
            line.update(height=height, descent=descent, align=attr("algn", "l"), bullet=bullet if i == 0 else None,
                        bullet_x=margin + indent,
                        before=self._space(before, size) if i == 0 and self.lines else 0,
                        after=self._space(after, size) if i == len(lines) - 1 else 0)
        self.lines.extend(lines)

    def _run_style(self, props, weak) -> tuple:
        """``(font, color, underline)`` from run properties, most specific
        first; ``weak`` (one of them, or None) ranks below the shape's color."""
        d = self.d

        def attr(name, default):
            return next((r.get(name) for r in props if r.get(name) is not None), default)

        size = int(attr("sz", "1800")) / 100 * self.font_scale
        bold = attr("b", "0") in ("1", "true")
        italic = attr("i", "0") in ("1", "true")
        latin = next((r.find("a:latin", _NS) for r in props if r.find("a:latin", _NS) is not None), None)
        family = d.theme.font(latin.get("typeface") if latin is not None else "+mn-lt")
        font = _font(_font_path(family, bold, italic), max(1, round(size * _EMU_PER_PT * d.scale)))
        fill = next((f for r in props if r is not weak for f in [_fill_of(r)] if f is not None), None)
        color = d.theme.color_named("tx1")
        if fill is None and self.shape_color:
            color = self.shape_color
        elif fill is None:
            fill = _fill_of(weak)
        if fill is not None:
            kind = etree.QName(fill).localname
            if kind == "noFill":
                color = None
            elif kind == "solidFill" and len(fill):
                color = d.theme.color(fill[0])
            elif kind == "gradFill":
                stop = fill.find("a:gsLst/a:gs", _NS)
                color = d.theme.color(stop[0]) if stop is not None and len(stop) else color
        return font, color, attr("u", "none") != "none"

    @staticmethod
    def _case(text, props) -> str:
        cap = next((r.get("cap") for r in props if r.get("cap") is not None), "none")
        return text.upper() if cap == "all" else text

    def _bullet(self, chain, level, font, color) -> Optional[tuple]:
        kind = next((c for p in chain for c in p if etree.QName(c).localname in _BULLETS), None)
        name = etree.QName(kind).localname if kind is not None else "buNone"
        if name == "buAutoNum":
            # Numbering continues past deeper paragraphs, as in PowerPoint;
            # a startAt on the paragraph itself (not a list style) sets it.
            for deeper in [k for k in self.counters if k > level]:
                del self.counters[deeper]
            own = etree.QName(kind.getparent()).localname == "pPr"
            if own and kind.get("startAt") is not None:
                n = int(kind.get("startAt"))
            else:
                n = self.counters.get(level, int(kind.get("startAt", "1")) - 1) + 1
            self.counters[level] = n
            text = _autonumber(kind.get("type", "arabicPeriod"), n)
        else:
            # A paragraph without numbering ends the lists at its level and deeper.
            for k in [k for k in self.counters if k >= level]:
                del self.counters[k]
            if name != "buChar":
                return None
            text = kind.get("char", "•")
            bu_font = next((c.find("a:buFont", _NS) for c in chain if c.find("a:buFont", _NS) is not None), None)
            if bu_font is not None and re.match(r"wingdings|symbol|webdings", bu_font.get("typeface", ""), re.I):
                text = _SYMBOL_BULLETS.get(text, "•")

        size = font.size
        pct = next((c.find("a:buSzPct", _NS) for c in chain if c.find("a:buSzPct", _NS) is not None), None)
        pts = next((c.find("a:buSzPts", _NS) for c in chain if c.find("a:buSzPts", _NS) is not None), None)
        if pts is not None:
            size = round(int(pts.get("val")) / 100 * _EMU_PER_PT * self.d.scale)
        elif pct is not None:
            size = round(size * int(pct.get("val")) / 100000)
        clr = next((c.find("a:buClr", _NS) for c in chain if c.find("a:buClr", _NS) is not None), None)
        if clr is not None and len(clr):
            color = self.d.theme.color(clr[0])
        return text, _with_glyphs(font.font_variant(size=max(1, size)), text), color

    def _space(self, el, size) -> float:
        if el is None:
            return 0
        pts, pct = el.find("a:spcPts", _NS), el.find("a:spcPct", _NS)
        if pts is not None:
            return int(pts.get("val")) / 100 * _EMU_PER_PT * self.d.scale
        if pct is not None:
            return int(pct.get("val")) / 100000 * size * 1.2
        return 0

    def _wrap(self, runs, first_x, x) -> List[dict]:
        """Break runs into lines no wider than the wrap width."""
        lines, line, used = [], [], 0.0
        start = first_x

        def finish():
            nonlocal line, used, start
            lines.append({"x": start, "segments": line})
            line, used, start = [], 0.0, x

        for text, font, color, underline in runs:
            if text == "\n":
                finish()
                continue
            for piece in re.findall(r"\S+\s*|\s+", text):
                width = font.getlength(piece)
                limit = None if self.wrap_width is None else self.wrap_width - start
                if limit is not None and line and used + font.getlength(piece.rstrip()) > limit:
                    finish()
                    limit = self.wrap_width - start
                    if not piece.strip():
                        continue
                # A word too long for a whole line is broken between characters.
                while limit is not None and not line and font.getlength(piece.rstrip()) > limit and len(piece) > 1:
                    cut = max(1, next((i for i in range(1, len(piece) + 1)
                                       if font.getlength(piece[:i]) > limit), len(piece)) - 1)
                    lines.append({"x": start, "segments": [(piece[:cut], font, color, underline, font.getlength(piece[:cut]))]})
                    piece, start = piece[cut:], x
                    limit = self.wrap_width - start
                    width = font.getlength(piece)
                line.append((piece, font, color, underline, width))
                used += width
        if line:
            finish()
        return lines

    def height(self) -> float:
        return sum(l["before"] + l["height"] + l["after"] for l in self.lines)

    def draw(self, pen, left, right, y) -> None:
        for line in self.lines:
            y += line["before"]
            baseline = y + line["height"] - line["descent"]
            segments = line["segments"]
            width = sum(s[4] for s in segments)
            if segments:
                width -= segments[-1][4] - segments[-1][1].getlength(segments[-1][0].rstrip())
            x = left + line["x"]
            if line["align"] == "ctr":
                x += (right - x - width) / 2
            elif line["align"] == "r":
                x = right - width
            if line["bullet"]:
                text, font, color = line["bullet"]
                if color:
                    pen.text((left + line["bullet_x"], baseline), text, font=font, fill=color, anchor="ls")
            for text, font, color, underline, w in segments:
                if color and text.strip():
                    pen.text((x, baseline), text, font=font, fill=color, anchor="ls")
                    if underline:
                        thick = max(1, font.size // 14)
                        pen.line([(x, baseline + thick * 2), (x + w, baseline + thick * 2)], fill=color, width=thick)
                x += w
            y += line["height"] + line["after"]


# -------------------------------------------------------------- theme, colors


class _Theme:
    """The colors and fonts of a slide master's theme."""

    def __init__(self, master) -> None:
        theme = etree.fromstring(master.part.part_related_by(RT.THEME).blob)
        self.colors: Dict[str, Tuple[int, int, int]] = {}
        scheme = theme.find(".//a:clrScheme", _NS)
        for el in scheme if scheme is not None else []:
            if len(el):
                value = el[0].get("val") if etree.QName(el[0]).localname == "srgbClr" else el[0].get("lastClr")
                self.colors[etree.QName(el).localname] = _hex(value or "000000")
        self.fonts = {}  # "+mj"/"+mn" (as in "+mn-lt") -> typeface
        for key, tag in (("+mj", "majorFont"), ("+mn", "minorFont")):
            latin = theme.find(f".//a:fontScheme/a:{tag}/a:latin", _NS)
            self.fonts[key] = latin.get("typeface", "") if latin is not None else ""
        clr_map = master._element.find("p:clrMap", _NS)
        self.map = dict(clr_map.attrib) if clr_map is not None else {}

    def font(self, typeface: str) -> str:
        return self.fonts.get(typeface[:3], typeface) if typeface.startswith("+") else typeface

    def color_named(self, name: str) -> RGBA:
        return self.colors.get(self.map.get(name, name), (0, 0, 0)) + (255,)

    def color(self, el) -> Optional[RGBA]:
        """The color of a DrawingML color element (a:srgbClr, a:schemeClr, ...)."""
        kind = etree.QName(el).localname
        if kind == "srgbClr":
            rgb = _hex(el.get("val", "000000"))
        elif kind == "schemeClr":
            rgb = self.color_named(el.get("val", "tx1"))[:3]
        elif kind == "sysClr":
            rgb = _hex(el.get("lastClr", "000000"))
        elif kind == "scrgbClr":  # linear-light percentages
            rgb = tuple(round(255 * _srgb(int(el.get(k, "0")) / 100000)) for k in "rgb")
        elif kind == "prstClr":
            rgb = _PRESET_COLORS.get(el.get("val"), (0, 0, 0))
        elif kind == "hslClr":
            h, s, l = (int(el.get(k, "0")) for k in ("hue", "sat", "lum"))
            rgb = tuple(round(255 * c) for c in colorsys.hls_to_rgb(h / 21600000, l / 100000, s / 100000))
        else:
            return None
        return _modify(rgb, el)


def _modify(rgb, el) -> RGBA:
    """Apply a color element's modifiers (lumMod, tint, alpha, ...)."""
    r, g, b = (c / 255 for c in rgb)
    a = 1.0
    for mod in el:
        name = etree.QName(mod).localname
        v = int(mod.get("val", "0")) / 100000
        if name in ("lumMod", "lumOff", "satMod"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            if name == "lumMod":
                l *= v
            elif name == "lumOff":
                l += v
            else:
                s *= v
            r, g, b = colorsys.hls_to_rgb(h, min(max(l, 0), 1), min(max(s, 0), 1))
        elif name in ("tint", "shade"):  # applied in linear light
            lin = [_linear(c) for c in (r, g, b)]
            lin = [c + (1 - c) * (1 - v) if name == "tint" else c * v for c in lin]
            r, g, b = (_srgb(c) for c in lin)
        elif name == "alpha":
            a = v
    return tuple(round(min(max(c, 0), 1) * 255) for c in (r, g, b, a))


def _hex(value: str) -> Tuple[int, int, int]:
    value = value.lstrip("#")[:6].rjust(6, "0")
    return int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16)


def _linear(srgb: float) -> float:
    return srgb / 12.92 if srgb <= 0.04045 else ((srgb + 0.055) / 1.055) ** 2.4


def _srgb(linear: float) -> float:
    linear = min(max(linear, 0.0), 1.0)
    return 12.92 * linear if linear <= 0.0031308 else 1.055 * linear ** (1 / 2.4) - 0.055


# --------------------------------------------------------------------- helpers


class _Transform:
    """Maps shape coordinates (EMU) to pixels, through any group transforms."""

    def __init__(self, scale: float, ax=None, bx=0.0, ay=None, by=0.0) -> None:
        self.ax = scale if ax is None else ax
        self.ay = scale if ay is None else ay
        self.bx, self.by = bx, by

    def group(self, xfrm) -> "_Transform":
        off, ext = xfrm.find("a:off", _NS), xfrm.find("a:ext", _NS)
        ch_off, ch_ext = xfrm.find("a:chOff", _NS), xfrm.find("a:chExt", _NS)
        if None in (off, ext, ch_off, ch_ext):
            return self
        sx = int(ext.get("cx")) / int(ch_ext.get("cx")) if int(ch_ext.get("cx")) else 1.0
        sy = int(ext.get("cy")) / int(ch_ext.get("cy")) if int(ch_ext.get("cy")) else 1.0
        # child x -> parent x: off + (x - chOff) * s
        bx = int(off.get("x")) - int(ch_off.get("x")) * sx
        by = int(off.get("y")) - int(ch_off.get("y")) * sy
        return _Transform(0, self.ax * sx, self.ax * bx + self.bx, self.ay * sy, self.ay * by + self.by)

    def box(self, xfrm) -> Tuple[Tuple[int, int, int, int], bool, bool]:
        off, ext = xfrm.find("a:off", _NS), xfrm.find("a:ext", _NS)
        x, y = (int(off.get("x", "0")), int(off.get("y", "0"))) if off is not None else (0, 0)
        cx, cy = (int(ext.get("cx", "0")), int(ext.get("cy", "0"))) if ext is not None else (0, 0)
        box = (round(self.ax * x + self.bx), round(self.ay * y + self.by),
               round(self.ax * (x + cx) + self.bx), round(self.ay * (y + cy) + self.by))
        return box, xfrm.get("flipH") in ("1", "true"), xfrm.get("flipV") in ("1", "true")


def _xfrm(el, props):
    """The position of shape ``el``: its own, or the first of ``props``
    (its own and inherited shape properties) that has one."""
    if etree.QName(el).localname == "graphicFrame":
        return el.find("p:xfrm", _NS)
    return next((p.find("a:xfrm", _NS) for p in props if p.find("a:xfrm", _NS) is not None), None)


def _props(el):
    """A shape's spPr (or a group's grpSpPr)."""
    return el.find("p:spPr", _NS)


def _dashed(points, pattern) -> List[list]:
    """The dashes of a line through ``points``, as point lists, for a
    ``pattern`` of dash and gap lengths repeated along it."""
    dashes, current, step, left = [], [points[0]], 0, pattern[0]
    for (ax, ay), (bx, by) in zip(points, points[1:]):
        length, done = math.hypot(bx - ax, by - ay), 0.0
        while length - done > left:
            done += left
            point = (ax + (bx - ax) * done / length, ay + (by - ay) * done / length)
            if step % 2 == 0:  # a dash ends here
                dashes.append(current + [point])
            current = [point]
            step = (step + 1) % len(pattern)
            left = pattern[step]
        left -= length - done
        current.append((bx, by))
    if step % 2 == 0 and len(current) > 1:
        dashes.append(current)
    return dashes


def _fill_of(el):
    """The fill element (a:solidFill, a:gradFill, ...) directly in ``el``."""
    if el is None:
        return None
    return next((c for c in el if etree.QName(c).localname in _FILLS), None)


def _placeholder_key(el):
    """``(type, idx)`` of a placeholder shape (idx None if unset), or None."""
    ph = el.find("./*/p:nvPr/p:ph", _NS)
    if ph is None:
        return None
    idx = ph.get("idx")
    return ph.get("type", "obj"), int(idx) if idx is not None else None


def autofit_of(body_pr) -> Optional[str]:
    """The autofit a text body's ``a:bodyPr`` sets: "shrink", "resize",
    "none", or None if it sets none."""
    if body_pr is None:
        return None
    for tag, fit in (("normAutofit", "shrink"), ("spAutoFit", "resize"), ("noAutofit", "none")):
        if body_pr.find(f"a:{tag}", _NS) is not None:
            return fit
    return None


def placeholder_bases(ph, layout_ph, master_ph) -> list:
    """The layout and master placeholders a slide placeholder ``(type,
    idx)`` inherits from, given each one's :func:`_placeholders`."""
    kind, idx = ph
    layout = layout_ph[1].get(idx) if idx is not None else None
    if layout is None:
        layout = layout_ph[0].get(kind)
    if layout is not None:
        kind = _placeholder_key(layout)[0]
    master = master_ph[0].get(_MASTER_TYPE.get(kind, kind))
    return [b for b in (layout, master) if b is not None]


def master_text_style(kind: str) -> str:
    """The master's text style (in p:txStyles) for placeholders of type ``kind``."""
    return {"title": "titleStyle", "ctrTitle": "titleStyle", "dt": "otherStyle", "ftr": "otherStyle",
            "sldNum": "otherStyle", "hdr": "otherStyle"}.get(kind, "bodyStyle")


def _placeholders(part_element):
    """Placeholders of a layout or master, by type and by idx."""
    by_type, by_idx = {}, {}
    tree = part_element.find("p:cSld/p:spTree", _NS)
    for el in tree.iter(qn("p:sp"), qn("p:pic"), qn("p:graphicFrame")):
        key = _placeholder_key(el)
        if key:
            by_type.setdefault(key[0], el)
            by_idx.setdefault(key[1] if key[1] is not None else 0, el)
    return by_type, by_idx


def _outline(geom, box):
    """The shape outline for a geometry element: ("rect"|"round"|"ellipse"|"path", data)."""
    w, h = max(1, box[2] - box[0]), max(1, box[3] - box[1])
    if geom is None:
        return "rect", None
    if etree.QName(geom).localname == "custGeom":
        paths = _custom_paths(geom, w, h)
        return ("path", paths) if paths else ("rect", None)
    preset = geom.get("prst", "rect")
    if preset == "roundRect":
        adj = _adjust(geom, "adj", 16667)
        return "round", round(min(w, h) * adj / 100000)
    if preset in ("ellipse", "flowChartConnector"):
        return "ellipse", None
    shapes = {
        "triangle": [(0.5, 0), (1, 1), (0, 1)],
        "rtTriangle": [(0, 0), (1, 1), (0, 1)],
        "diamond": [(0.5, 0), (1, 0.5), (0.5, 1), (0, 0.5)],
        "parallelogram": [(0.25, 0), (1, 0), (0.75, 1), (0, 1)],
        "rightArrow": [(0, 0.25), (0.7, 0.25), (0.7, 0), (1, 0.5), (0.7, 1), (0.7, 0.75), (0, 0.75)],
        "leftArrow": [(1, 0.25), (0.3, 0.25), (0.3, 0), (0, 0.5), (0.3, 1), (0.3, 0.75), (1, 0.75)],
        "chevron": [(0, 0), (0.75, 0), (1, 0.5), (0.75, 1), (0, 1), (0.25, 0.5)],
        "homePlate": [(0, 0), (0.8, 0), (1, 0.5), (0.8, 1), (0, 1)],
    }
    if preset in shapes:
        return "path", [([(fx * w, fy * h) for fx, fy in shapes[preset]], True)]
    return "rect", None


def _adjust(geom, name, default) -> int:
    for gd in geom.findall("a:avLst/a:gd", _NS):
        if gd.get("name") == name:
            match = re.match(r"val\s+(-?\d+)", gd.get("fmla", ""))
            if match:
                return int(match.group(1))
    return default


def _mask(outline, box, size) -> Image.Image:
    kind, data = outline
    mask = Image.new("L", size, 0)
    pen = ImageDraw.Draw(mask)
    rect = (0, 0, size[0] - 1, size[1] - 1)
    if kind == "round":
        pen.rounded_rectangle(rect, radius=data, fill=255)
    elif kind == "ellipse":
        pen.ellipse(rect, fill=255)
    elif kind == "path":
        for points, _closed in data:
            if len(points) > 2:
                pen.polygon(points, fill=255)
    else:
        pen.rectangle(rect, fill=255)
    return mask


# Custom geometry: guide formulas and paths, scaled to a w x h pixel box.

def _custom_paths(geom, w: float, h: float) -> list:
    """Each path of a custom geometry as ``(points, closed)`` in pixels."""
    result = []
    for path in geom.findall("a:pathLst/a:path", _NS):
        if path.get("fill") == "none" and path.get("stroke") == "0":
            continue
        pw, ph = int(path.get("w", "0")) or w, int(path.get("h", "0")) or h
        guides = _guides(geom, pw, ph)
        sx, sy = w / pw, h / ph

        def pt(el):
            return _guide_value(el.get("x"), guides) * sx, _guide_value(el.get("y"), guides) * sy

        points, current = [], (0.0, 0.0)
        for cmd in path:
            name = etree.QName(cmd).localname
            pts = [pt(p) for p in cmd.findall("a:pt", _NS)]
            if name == "moveTo" and pts:
                if len(points) > 1:
                    result.append((points, False))
                points = [pts[0]]
            elif name == "lnTo" and pts:
                points.append(pts[0])
            elif name in ("cubicBezTo", "quadBezTo") and pts:
                start = points[-1] if points else current
                points.extend(_bezier([start] + pts))
            elif name == "arcTo":
                start = points[-1] if points else current
                points.extend(_arc(start, cmd, guides, sx, sy))
            elif name == "close" and points:
                result.append((points, True))
                points = []
            if points:
                current = points[-1]
        if len(points) > 1:
            result.append((points, False))
    return result


def _guides(geom, w, h) -> dict:
    v = {"w": w, "h": h, "l": 0, "t": 0, "r": w, "b": h, "hc": w / 2, "vc": h / 2,
         "ss": min(w, h), "ls": max(w, h), "cd2": 10800000, "cd4": 5400000, "cd8": 2700000,
         "3cd4": 16200000, "3cd8": 8100000, "5cd8": 13500000, "7cd8": 18900000}
    for n in (2, 3, 4, 5, 6, 8, 10, 12, 16, 32):
        v[f"wd{n}"], v[f"hd{n}"], v[f"ssd{n}"] = w / n, h / n, min(w, h) / n
    for gd in geom.findall("a:avLst/a:gd", _NS) + geom.findall("a:gdLst/a:gd", _NS):
        try:
            v[gd.get("name")] = _formula(gd.get("fmla", ""), v)
        except (ValueError, KeyError, ZeroDivisionError, IndexError):
            v[gd.get("name")] = 0
    return v


def _guide_value(token, guides) -> float:
    if token is None:
        return 0.0
    try:
        return float(token)
    except ValueError:
        return float(guides.get(token, 0))


def _formula(fmla: str, v: dict) -> float:
    op, *args = fmla.split()
    x = [_guide_value(a, v) for a in args]
    deg = math.pi / 10800000  # 60000ths of a degree to radians
    ops = {
        "val": lambda: x[0],
        "*/": lambda: x[0] * x[1] / x[2],
        "+-": lambda: x[0] + x[1] - x[2],
        "+/": lambda: (x[0] + x[1]) / x[2],
        "?:": lambda: x[1] if x[0] > 0 else x[2],
        "abs": lambda: abs(x[0]),
        "at2": lambda: math.atan2(x[1], x[0]) / deg,
        "cat2": lambda: x[0] * math.cos(math.atan2(x[2], x[1])),
        "sat2": lambda: x[0] * math.sin(math.atan2(x[2], x[1])),
        "cos": lambda: x[0] * math.cos(x[1] * deg),
        "sin": lambda: x[0] * math.sin(x[1] * deg),
        "tan": lambda: x[0] * math.tan(x[1] * deg),
        "max": lambda: max(x[0], x[1]),
        "min": lambda: min(x[0], x[1]),
        "mod": lambda: math.sqrt(x[0] ** 2 + x[1] ** 2 + x[2] ** 2),
        "pin": lambda: min(max(x[1], x[0]), x[2]),
        "sqrt": lambda: math.sqrt(x[0]),
    }
    return ops[op]()


def _bezier(points, steps: int = 16) -> list:
    out = []
    for i in range(1, steps + 1):
        t = i / steps
        pts = list(points)
        while len(pts) > 1:  # de Casteljau
            pts = [((1 - t) * a[0] + t * b[0], (1 - t) * a[1] + t * b[1]) for a, b in zip(pts, pts[1:])]
        out.append(pts[0])
    return out


def _arc(start, cmd, guides, sx, sy, steps: int = 24) -> list:
    wr = _guide_value(cmd.get("wR"), guides) * sx
    hr = _guide_value(cmd.get("hR"), guides) * sy
    st = math.radians(_guide_value(cmd.get("stAng"), guides) / 60000)
    sw = math.radians(_guide_value(cmd.get("swAng"), guides) / 60000)
    cx, cy = start[0] - wr * math.cos(st), start[1] - hr * math.sin(st)
    return [(cx + wr * math.cos(st + sw * i / steps), cy + hr * math.sin(st + sw * i / steps))
            for i in range(1, steps + 1)]


def _linear_ramp(size, degrees: float) -> Image.Image:
    """An L image rising 0 -> 255 along ``degrees`` (clockwise from left-to-right)."""
    w, h = size
    theta = math.radians(degrees)
    span = max(1.0, abs(w * math.cos(theta)) + abs(h * math.sin(theta)))
    d = math.ceil(math.hypot(w, h)) + 2
    row = bytes(min(255, max(0, round((x - (d - span) / 2) / span * 255))) for x in range(d))
    ramp = Image.frombytes("L", (d, 1), row).resize((d, d), Image.NEAREST)
    if degrees % 360:
        ramp = ramp.rotate(-degrees, resample=Image.BILINEAR)
    left, top = (d - w) // 2, (d - h) // 2
    return ramp.crop((left, top, left + w, top + h))


def _stop_luts(stops) -> List[List[int]]:
    """Per-channel lookup tables mapping 0-255 positions to gradient colors."""
    luts = [[], [], [], []]
    for i in range(256):
        t = i / 255
        if t <= stops[0][0]:
            color = stops[0][1]
        elif t >= stops[-1][0]:
            color = stops[-1][1]
        else:
            (p0, c0), (p1, c1) = next((a, b) for a, b in zip(stops, stops[1:]) if a[0] <= t <= b[0])
            f = (t - p0) / (p1 - p0) if p1 > p0 else 0
            color = tuple(a + (b - a) * f for a, b in zip(c0, c1))
        for lut, channel in zip(luts, color):
            lut.append(round(channel))
    return luts


def _lum(image: Image.Image, bright: float, contrast: float) -> Image.Image:
    """PowerPoint's brightness/contrast picture adjustment (e.g. "washout")."""
    factor = 1 + contrast if contrast <= 0 else 1 / max(1e-3, 1 - contrast)

    def adjust(v):
        x = (v / 255 - 0.5) * factor + 0.5
        x = x * (1 - bright) + bright if bright >= 0 else x * (1 + bright)
        return round(min(max(x, 0), 1) * 255)

    lut = [adjust(v) for v in range(256)]
    r, g, b, a = image.split()
    return Image.merge("RGBA", [r.point(lut), g.point(lut), b.point(lut), a])


def _autonumber(kind: str, n: int) -> str:
    if kind.startswith("alphaLc"):
        label = _letters(n).lower()
    elif kind.startswith("alphaUc"):
        label = _letters(n)
    elif kind.startswith("romanLc"):
        label = _roman(n).lower()
    elif kind.startswith("romanUc"):
        label = _roman(n)
    else:
        label = str(n)
    if kind.endswith("ParenBoth"):
        return f"({label})"
    if kind.endswith("ParenR"):
        return f"{label})"
    if kind.endswith("Period"):
        return f"{label}."
    return label


def _letters(n: int) -> str:
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _roman(n: int) -> str:
    out = ""
    for value, numeral in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
                           (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= value:
            out += numeral
            n -= value
    return out


# ----------------------------------------------------------------------- fonts

# Metric-compatible or look-alike fonts to try when a font isn't installed.
_SUBSTITUTES = {
    "calibri": ["carlito"],
    "calibri light": ["carlito"],
    "cambria": ["caladea"],
    "arial": ["liberation sans", "arimo", "helvetica", "helvetica neue"],
    "helvetica": ["liberation sans", "arimo", "arial"],
    "helvetica neue": ["liberation sans", "arimo", "arial"],
    "arial narrow": ["liberation sans narrow"],
    "times new roman": ["liberation serif", "tinos", "times"],
    "courier new": ["liberation mono", "cousine", "courier"],
    "consolas": ["inconsolata", "liberation mono", "dejavu sans mono", "menlo", "courier new"],
    "segoe ui": ["noto sans", "open sans"],
}
# Fonts with wide symbol coverage, for bullets the text's font can't draw.
_SYMBOL_FONTS = ["dejavu sans", "noto sans symbols2", "noto sans symbols", "symbola", "segoe ui symbol",
                 "apple symbols", "arial unicode ms"]
_SANS = ["liberation sans", "arimo", "arial", "helvetica", "dejavu sans", "noto sans", "verdana", "segoe ui"]
_SERIF = ["liberation serif", "tinos", "times new roman", "times", "dejavu serif", "noto serif", "georgia"]
_SERIF_HINT = re.compile(r"times|serif|cambria|georgia|garamond|palatino|antiqua|caladea|minion|baskerville", re.I)
_STYLES = {
    (False, False): ["regular", "book", "normal", "roman", "medium"],
    (True, False): ["bold"],
    (False, True): ["italic", "oblique"],
    (True, True): ["bold italic", "bold oblique"],
}


def _font_dirs() -> List[Path]:
    home = Path.home()
    if sys.platform == "darwin":
        dirs = [Path("/System/Library/Fonts"), Path("/Library/Fonts"), home / "Library/Fonts"]
    elif sys.platform == "win32":
        dirs = [Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
                Path(os.environ.get("LOCALAPPDATA", home)) / "Microsoft/Windows/Fonts"]
    else:
        dirs = [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"),
                home / ".local/share/fonts", home / ".fonts"]
    spec = find_spec("matplotlib")  # ships DejaVu fonts; used if nothing else is found
    if spec and spec.submodule_search_locations:
        dirs.append(Path(spec.submodule_search_locations[0]) / "mpl-data/fonts/ttf")
    return dirs


@lru_cache(maxsize=1)
def _font_index() -> Dict[str, Dict[str, str]]:
    """Installed fonts: lowercase family -> lowercase style -> file."""
    index: Dict[str, Dict[str, str]] = {}
    for folder in _font_dirs():
        if not folder.is_dir():
            continue
        for path in sorted(folder.rglob("*")):
            if path.suffix.lower() not in (".ttf", ".otf", ".ttc"):
                continue
            try:
                family, style = ImageFont.truetype(str(path), 12).getname()
            except Exception:
                continue
            if family:
                index.setdefault(family.lower(), {}).setdefault((style or "regular").lower(), str(path))
    return index


@lru_cache(maxsize=None)
def _font_path(family: str, bold: bool, italic: bool) -> Optional[str]:
    """The file of the closest installed match for a font, or None."""
    index = _font_index()
    name = family.lower()
    fallbacks = _SERIF if _SERIF_HINT.search(name) else _SANS
    for candidate in [name] + _SUBSTITUTES.get(name, []) + fallbacks:
        styles = index.get(candidate)
        if styles:
            for style in _STYLES[(bold, italic)] + _STYLES[(False, False)]:
                if style in styles:
                    return styles[style]
            return next(iter(styles.values()))
    return next((next(iter(s.values())) for s in index.values()), None)


def _with_glyphs(font: ImageFont.FreeTypeFont, text: str) -> ImageFont.FreeTypeFont:
    """``font``, or if it lacks a glyph ``text`` needs, the first installed
    symbol font that has them all, at the same size."""
    path = getattr(font, "path", None)
    if path is None or all(_has_glyph(path, c) for c in text if not c.isspace()):
        return font
    for family in _SYMBOL_FONTS:
        styles = _font_index().get(family, {})
        alt = styles.get("regular") or styles.get("book") or next(iter(styles.values()), None)
        if alt and all(_has_glyph(alt, c) for c in text if not c.isspace()):
            return _font(alt, font.size)
    return font


@lru_cache(maxsize=512)
def _has_glyph(path: str, char: str) -> bool:
    """Whether the font at ``path`` draws ``char`` (rather than its
    missing-glyph box, which every unmapped character shares)."""
    font = _font(path, 48)
    mask, missing = font.getmask(char), font.getmask("\U0010FFFD")
    return mask.size != missing.size or bytes(mask) != bytes(missing)


@lru_cache(maxsize=512)
def _font(path: Optional[str], size: int) -> ImageFont.FreeTypeFont:
    if path is not None:
        return ImageFont.truetype(path, size)
    try:
        return ImageFont.load_default(size)  # a scalable font, in Pillow >= 10.1
    except TypeError:
        raise RenderError("No TrueType fonts found to draw slide text with") from None
