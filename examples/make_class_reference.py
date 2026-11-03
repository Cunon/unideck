"""Build examples/unideck_Class_Reference.pptx: every unideck class and its controls, with diagrams.

The slides are unideck custom templates (TextBox / TableSlot regions); the diagrams are native,
editable PowerPoint shapes drawn on each slide's python-pptx object (slide.pptx).
"""
import re
import sys
import tempfile
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from unideck import Deck, SlideTemplate, Span, Table, TableSlot, TextBox, TextStyle, Theme

OUT = Path(sys.argv[1] if len(sys.argv) > 1 and not sys.argv[1].startswith("--")
           else Path(__file__).with_name("unideck_Class_Reference.pptx"))
WORK = Path(tempfile.mkdtemp(prefix="unideck_ref_"))

# ---------------------------------------------------------------- palette
NAVY, INK, MUTED, RULE, PAPER, WHITE = "0F172A", "1F2937", "6B7280", "CBD5E1", "F1F5F9", "FFFFFF"
FAM = {  # family: (strong, pale, label)
    "core":    ("2563EB", "DBEAFE", "BUILD"),
    "layout":  ("0D9488", "CCFBF1", "LAY OUT"),
    "format":  ("7C3AED", "EDE9FE", "FORMAT"),
    "content": ("D97706", "FEF3C7", "CONTENT"),
    "look":    ("16A34A", "DCFCE7", "STYLE"),
    "util":    ("475569", "E2E8F0", "DIAGNOSE"),
}
RED = "DC2626"
FONT, MONO = "Calibri", "Consolas"

# ---------------------------------------------------------------- drawing helpers
_TOKEN = re.compile(r"(`[^`]+`|\*\*[^*]+\*\*)")
_ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_ANCHOR = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}


def write(shp, text, size=12, color=INK, align="center", anchor="middle", bold=False, font=FONT,
          code_color=None, margin=0.06, italic=False):
    """Text with `code` (monospace) and **bold** spans, one paragraph per line."""
    lines, open_ = [], False  # a `code` span that runs onto the next line is closed and reopened
    for ln in text.split("\n"):
        ln = "`" + ln if open_ else ln
        open_ = ln.count("`") % 2 == 1
        lines.append(ln + "`" if open_ else ln)
    text = "\n".join(lines)
    tf = shp.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(margin + 0.02)
    tf.margin_top = tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = _ANCHOR[anchor]
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = _ALIGN[align]
        for part in _TOKEN.split(line):
            if not part:
                continue
            run = p.add_run()
            f = run.font
            f.size, f.bold, f.italic, f.name = Pt(size), bold, italic, font
            f.color.rgb = RGBColor.from_string(color)
            if part.startswith("`") and part.endswith("`") and len(part) > 1:
                part, f.name = part[1:-1], MONO
                f.size = Pt(size * 0.92)
                if code_color:
                    f.color.rgb = RGBColor.from_string(code_color)
            elif part.startswith("**") and part.endswith("**") and len(part) > 4:
                part, f.bold = part[2:-2], True
            run.text = part
    return shp


def shape(sl, x, y, w, h, fill=None, line=None, lw=1.0, dash=False, kind=MSO_SHAPE.ROUNDED_RECTANGLE,
          radius=0.12, alpha=None):
    s = sl.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    s.shadow.inherit = False
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor.from_string(fill)
        if alpha is not None:
            clr = s.fill._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
            etree.SubElement(clr, qn("a:alpha"), val=str(int(alpha * 100000)))
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = RGBColor.from_string(line)
        s.line.width = Pt(lw)
        if dash:
            s.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        s.line.fill.background()
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE and radius is not None:
        s.adjustments[0] = radius
    return s


def box(sl, x, y, w, h, text="", fill=None, line=None, size=12, color=INK, align="center", anchor="middle",
        bold=False, kind=MSO_SHAPE.ROUNDED_RECTANGLE, lw=1.0, dash=False, code_color=None, radius=0.12,
        margin=0.06, font=FONT, italic=False):
    s = shape(sl, x, y, w, h, fill, line, lw, dash, kind, radius)
    if text:
        write(s, text, size, color, align, anchor, bold, font, code_color, margin, italic)
    return s


def label(sl, x, y, w, h, text, size=11, color=INK, align="left", anchor="middle", bold=False, **kw):
    return box(sl, x, y, w, h, text, size=size, color=color, align=align, anchor=anchor, bold=bold,
               kind=MSO_SHAPE.RECTANGLE, margin=kw.pop("margin", 0.02), **kw)


def line(sl, x1, y1, x2, y2, color=MUTED, lw=1.25, head="end", dash=False):
    c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = RGBColor.from_string(color)
    c.line.width = Pt(lw)
    if dash:
        c.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    ln = c.line._get_or_add_ln()
    if head == "both":
        etree.SubElement(ln, qn("a:headEnd"), type="triangle", w="med", len="med")
    if head in ("end", "both"):
        etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med")
    return c


def badge(sl, x, y, n, color, d=0.3):
    """A numbered circle for a callout."""
    return box(sl, x - d / 2, y - d / 2, d, d, str(n), fill=color, size=11, color=WHITE, bold=True,
               kind=MSO_SHAPE.OVAL, margin=0)


def pill(sl, family):
    strong, _, text = FAM[family]
    box(sl, 10.93, 0.52, 1.9, 0.38, text, fill=strong, size=11, color=WHITE, bold=True, radius=0.5)


def chips(sl, x, y, w, names, family, size=11, h=0.36, gap=0.1, vgap=0.1):
    """Flow monospace chips left to right inside width w; returns the bottom y."""
    strong, pale, _ = FAM[family]
    cx, cy = x, y
    for name in names:
        cw = 0.22 + 0.088 * len(name) * size / 11
        if cx + cw > x + w + 1e-6:
            cx, cy = x, cy + h + vgap
        box(sl, cx, cy, cw, h, f"`{name}`", fill=pale, line=strong, size=size, color=INK, lw=0.75,
            radius=0.3, margin=0.02)
        cx += cw + gap
    return cy + h


# ---------------------------------------------------------------- layout maths (mirrors unideck's)
CONTENT = (0.5, 1.55, 12.333, 5.45)  # the area below a slide title, inches


def region(l, t, w, h, gap=0.3):
    X, Y, W, H = CONTENT
    Wg, Hg = W + gap, H + gap
    left, top = X + l * Wg, Y + t * Hg
    return left, top, X + (l + w) * Wg - gap - left, Y + (t + h) * Hg - gap - top


# ---------------------------------------------------------------- deck, theme, templates
theme = Theme(
    font=FONT, title_size=30, body_size=15, caption_size=12, table_size=12,
    title_color=NAVY, text_color=INK, muted_color=MUTED, accent_color=FAM["core"][0],
    bullet_chars=("▸", "–"), paragraph_spacing=0.45,
    styles={
        "note": TextStyle(size=12, italic=True, color=MUTED),
        "kicker": TextStyle(size=14, bold=True, color="93C5FD"),
        "headline": TextStyle(size=40, bold=True, color=WHITE),
        "deck_sub": TextStyle(size=18, color=RULE),
        "hot": TextStyle(color=RED, bold=True),
        "code": TextStyle(font=MONO, color="1E3A8A"),
    },
)
deck = Deck(OUT, theme=theme, overflow="shrink")

cover = SlideTemplate("cover", [TextBox("panel", 0, 0, 0.46, 1, anchor="middle")], gap=0)
diagram = SlideTemplate("diagram", [TextBox("caption", 0, 0.92, 1, 0.08, style="note", anchor="bottom")], gap=0.1)


def table_right(name, frac, note=None):
    """Diagram on the left, a table (and optional note) on the right."""
    regions = [TableSlot("table", frac, 0, 1 - frac, 1 - (note or 0))]
    if note:
        regions.append(TextBox("note", frac, 1 - note, 1 - frac, note, style="note", anchor="bottom"))
    return SlideTemplate(name, regions)


deck_page = SlideTemplate("deck_page", [TableSlot("table", 0, 0, 0.58, 1)])
geometry = SlideTemplate("geometry", [TableSlot("table", 0.55, 0, 0.45, 0.42),
                                      TextBox("note", 0.55, 0.44, 0.45, 0.56)])
shape_page = table_right("shape_page", 0.53, 0.2)
table_page = SlideTemplate("table_page", [TableSlot("table", 0.53, 0, 0.47, 0.6),
                                          TableSlot("cells", 0.53, 0.62, 0.47, 0.38)])
text_page = SlideTemplate("text_page", [TableSlot("table", 0.6, 0, 0.4, 0.7),
                                        TextBox("note", 0.6, 0.72, 0.4, 0.28, style="note")])
theme_page = table_right("theme_page", 0.57, 0.22)
full_table = SlideTemplate("full_table", [TableSlot("table", 0, 0, 1, 1)])
for t in (cover, diagram, deck_page, geometry, shape_page, table_page, text_page, theme_page, full_table):
    deck.add_slide_template(t)


def style_table(t, fractions, size=None):
    t.header_fill = NAVY
    t.band_color = "F8FAFC"
    if size:
        t.font_size = size
    total = t.width
    t.column_widths = [f * total for f in fractions]


def code(text):
    return Span(text, font=MONO, color="1E3A8A")


# ================================================================ 1. cover
s = deck.add_slide("cover", panel="""
[UNIDECK · CLASS REFERENCE]{.kicker}
[Every class, and the controls it gives you]{.headline}
[What each object is for, where you get it, and every option and attribute it takes]{.deck_sub}
""")
p = s.text_boxes["panel"]
p.left, p.top, p.width, p.height = 0, 0, 5.6, 7.5
p.fill_color = NAVY
p.margin_left = p.margin_right = 0.6
sl = s.pptx
families = [
    ("core", ["Deck", "Slide"]),
    ("layout", ["SlideTemplate", "ImageSlot", "TextBox", "TableSlot"]),
    ("format", ["TextBoxShape", "ImageShape", "TableShape", "Cells"]),
    ("content", ["Table", "Span", "Rich", "Numbered", "md", "render_image"]),
    ("look", ["Theme", "TextStyle"]),
    ("util", ["help()", "TextOverflowWarning", "RenderError"]),
]
y = 0.8
for fam, names in families:
    strong, pale, text = FAM[fam]
    bottom = chips(sl, 7.65, y + 0.12, 5.25, names, fam, size=11, h=0.38)
    box(sl, 6.05, y, 1.45, bottom - y + 0.12, text, fill=strong, size=12, color=WHITE, bold=True, radius=0.15)
    y = bottom + 0.47
label(sl, 6.05, 6.55, 6.8, 0.35, "Twenty public names in six families: the colors carry through the deck.",
      size=11, color=MUTED, italic=True)

# ================================================================ 2. architecture
s = deck.add_slide("diagram", title="How the pieces fit together",
                   caption="Left to right: what you describe is passed to the Deck; each Slide hands back "
                           "views that read and change what is on it.")
sl = s.pptx
for x, w, n, text, fam in [(0.5, 3.2, 1, "DESCRIBE what you want", "layout"),
                           (5.0, 3.3, 2, "BUILD the deck", "core"),
                           (9.45, 3.38, 3, "FORMAT what's on it", "format")]:
    badge(sl, x + 0.15, 1.78, n, FAM[fam][0], d=0.32)
    label(sl, x + 0.38, 1.6, w - 0.4, 0.36, f"**{text}**", size=13, color=FAM[fam][0])
L, LP = FAM["look"][0], FAM["look"][1]
box(sl, 0.5, 2.1, 3.2, 0.95, "**Theme**  with  **TextStyle**s\nfonts · sizes · colors · bullets · named styles",
    fill=LP, line=L, size=12)
lay, layp = FAM["layout"][:2]
box(sl, 0.5, 3.2, 3.2, 1.5, "**SlideTemplate**(name, regions, gap)", fill=layp, line=lay, size=12, anchor="top",
    margin=0.1)
for i, n in enumerate(["ImageSlot", "TextBox", "TableSlot"]):
    box(sl, 0.62 + i * 1.0, 3.85, 0.94, 0.5, f"`{n}`", fill=WHITE, line=lay, size=10, radius=0.2, margin=0.01)
label(sl, 0.6, 4.38, 3.0, 0.28, "regions placed as fractions of the slide", size=10, color=MUTED, align="center")
con, conp = FAM["content"][:2]
box(sl, 0.5, 4.85, 3.2, 1.65, "**Content** for the regions\n`Table` · `Span` · `Rich` · `Numbered` · `md`\n"
    "figures · arrays · PIL · files\n(`render_image` turns them into PNG)", fill=conp, line=con, size=12)
cb, cbp = FAM["core"][:2]
box(sl, 5.0, 2.1, 3.3, 2.0, "**Deck**(path, theme=, template=, …)\n\n`add_slide` · `add_slide_template`\n"
    "`add_image_pairs` · `save`\n`show` · `render` · `help`", fill=cbp, line=cb, size=12)
box(sl, 5.0, 4.85, 3.3, 1.65, "**Slide**\n\n`set_text` · `set_image` · `set_table`\n`clear_image` · `show` · `help`",
    fill=cbp, line=cb, size=12)
line(sl, 6.65, 4.1, 6.65, 4.85, cb, 2)
label(sl, 6.75, 4.25, 1.7, 0.45, "`add_slide(template, **options)`", size=10, color=cb)
line(sl, 3.7, 2.55, 5.0, 2.55, L, 1.75)
label(sl, 3.75, 2.2, 1.2, 0.3, "`theme=`", size=10, color=L, align="center")
line(sl, 3.7, 3.85, 5.0, 3.6, lay, 1.75)
label(sl, 3.72, 3.95, 1.3, 0.45, "`add_slide_\ntemplate(t)`", size=9, color=lay, align="center")
line(sl, 3.7, 5.65, 5.0, 5.65, con, 1.75)
label(sl, 3.75, 5.3, 1.2, 0.3, "`**options`", size=10, color=con, align="center")
fm, fmp = FAM["format"][:2]
for y0, name, how in [(2.1, "TextBoxShape", 'slide.text_boxes["text"]'),
                      (3.15, "ImageShape", 'slide.images["image"]'),
                      (4.2, "TableShape", 'slide.tables["stats"]')]:
    box(sl, 9.45, y0, 3.38, 0.88, f"**{name}**\n`{how}`", fill=fmp, line=fm, size=12)
    line(sl, 8.3, 5.4, 9.45, y0 + 0.44, fm, 1.5)
box(sl, 9.45, 5.6, 3.38, 0.9, "**Cells**\n`t.header` `t.body` `t.row(i)` `t.column(j)` `t.cell(i, j)`", fill=fmp,
    line=fm, size=11)
line(sl, 11.14, 5.08, 11.14, 5.6, fm, 1.5)

# ================================================================ 3. workflow
s = deck.add_slide("diagram", title="The workflow, start to finish",
                   caption="Steps 2 and 3 are only for layouts of your own: the built-in templates (\"title\", "
                           "\"image\", \"text\", …) are ready to use.")
sl = s.pptx
steps = [
    ("1  Style", "look", "Theme · TextStyle",
     'theme = Theme(\n  font="Calibri",\n  accent_color=\n    "2563EB",\n  styles={"hot":\n    TextStyle(\n     color=\n     "DC2626")})\ndeck = Deck(\n  "out.pptx",\n  theme=theme)'),
    ("2  Lay out", "layout", "SlideTemplate · regions",
     't = SlideTemplate(\n "split", [\n ImageSlot("chart",\n   0, 0, .6, 1),\n TextBox("text",\n   .6, 0, .4, .5),\n TableSlot("stats",\n   .6, .5, .4, .5)])'),
    ("3  Register", "core", "Deck",
     "deck.add_slide_\n  template(t)\n# -> 7\n\ndeck.slide_templates\n# {1: 'title', …\n#  7: 'split'}"),
    ("4  Fill", "core", "Deck → Slide",
     's = deck.add_slide(\n  "split",\n  title="EGT",\n  chart=fig,\n  text="- Peak 713",\n  stats=df,\n  notes="say…")'),
    ("5  Refine", "format", "shape views",
     'tb = s.text_boxes[\n  "text"]\ntb.fill_color =\n  "F1F5F9"\ns.images[\n  "chart"].fit =\n  "cover"\nt = s.tables[\n  "stats"]\nt.cell(1, 1).bold =\n  True'),
    ("6  Ship", "core", "Deck · Slide",
     "s   # preview\ndeck.show()\ndeck.save()\n\ndeck.help(\"split\")\nslide.help()"),
]
for i, (head, fam, classes, snippet) in enumerate(steps):
    x = 0.5 + i * 2.07
    strong, pale, _ = FAM[fam]
    box(sl, x, 1.7, 2.1, 0.62, f"**{head}**", fill=strong, size=14, color=WHITE, kind=MSO_SHAPE.CHEVRON if i
        else MSO_SHAPE.PENTAGON, radius=None)
    box(sl, x + 0.03, 2.5, 2.0, 3.25, snippet, fill="F8FAFC", line=RULE, size=10, align="left", anchor="top",
        font=MONO, color="1E3A8A", margin=0.08, radius=0.05)
    box(sl, x + 0.05, 5.95, 1.96, 0.42, classes, fill=pale, line=strong, size=10, radius=0.4, lw=0.75)

# ================================================================ 4. Deck
rows = [
    ["Option", "Default", "Controls"],
    [code("path"), code("None"), "where save() writes"],
    [code("template"), code("None"), "a .pptx whose masters and layouts to use"],
    [code("title_layout"), "auto", "layout (name or index) for title slides"],
    [code("content_layout"), "auto", "layout for every other slide"],
    [code("theme"), code("Theme()"), "fonts, sizes, colors, named styles"],
    [code("widescreen"), code("True"), "16:9; False gives 4:3"],
    [code("dpi"), code("200"), "resolution figures are rendered at"],
    [code("close_figures"), code("False"), "close matplotlib figures once placed"],
    [code("render_engine"), code('"auto"'), '"libreoffice" or "builtin" previews'],
    [code("slide_templates"), code("()"), "your templates, registered up front"],
    [code("markdown"), code("True"), "read plain strings as Markdown"],
    [code("template_text"), code("False"), "body text into the layout's placeholder"],
    [code("overflow"), code('"warn"'), '"shrink" or "ignore" text too tall'],
]
s = deck.add_slide("deck_page", title="Deck: the presentation", table=Table(rows, header=True))
style_table(s.tables["table"], [0.3, 0.19, 0.51])
sl = s.pptx
pill(sl, "core")
cb, cbp = FAM["core"][:2]
x0, w = 7.83, 5.0
box(sl, x0, 1.55, w, 0.8, "**Deck**(path, **options)\n`Deck.from_presentation(prs, path, keep_slides=True)`",
    fill=cb, size=12, color=WHITE, code_color="DBEAFE")
cols = [
    ("Methods", x0, ["add_slide(t, **opts) → Slide", "add_slide_template(t) → n", "add_image_pairs(images)",
                     "save(path=None)", "render(slides) → images", "show(slides, columns=3)", "help(topic)"]),
    ("Attributes", x0 + 2.55, ["slides → [Slide]", "slide_templates → {n: name}", "theme → Theme",
                              "prs → python-pptx", "path"]),
]
for head, x, items in cols:
    line(sl, x + 1.2, 2.35, x + 1.2, 2.6, cb, 1.25, head=None)
    box(sl, x, 2.6, 2.45, 0.38, f"**{head}**", fill=cbp, line=cb, size=12, radius=0.3)
    y = 3.12
    for item in items:
        box(sl, x + 0.17, y, 2.28, 0.4, f"`{item}`", fill=WHITE, line=RULE, size=9.5, align="left", radius=0.2,
            margin=0.03)
        line(sl, x + 0.07, y + 0.2, x + 0.17, y + 0.2, cb, 1, head=None)
        y += 0.5
    line(sl, x + 0.07, 2.98, x + 0.07, y - 0.3, cb, 1, head=None)
box(sl, x0 + 2.72, 5.65, 2.28, 1.3, "**settable**\n`render_engine`  `overflow`\n`markdown`  `dpi`\n"
    "`close_figures`\n`template_text`", fill=cbp, line=cb, size=10, radius=0.1, dash=True)
line(sl, x0 + 2.62, 5.48, x0 + 2.62, 6.3, cb, 1, head=None)
line(sl, x0 + 2.62, 6.3, x0 + 2.72, 6.3, cb, 1, head=None)

# ================================================================ 5. Slide
s = deck.add_slide("diagram", title="Slide: one slide you can keep editing",
                   caption="deck.add_slide(...) returns it, deck.slides[i] finds it again, and a Jupyter cell "
                           "ending in a slide shows a preview of it.")
sl = s.pptx
pill(sl, "core")
fm, fmp = FAM["format"][:2]
mx, my, mw, mh = 4.45, 2.0, 4.43, 2.5
shape(sl, mx, my, mw, mh, WHITE, RULE, 1.5, kind=MSO_SHAPE.RECTANGLE)
regions = {"title": (4.6, 2.1, 4.13, 0.38), "image": (4.6, 2.62, 2.3, 1.08), "text": (7.0, 2.62, 1.73, 1.08),
           "table": (4.6, 3.82, 4.13, 0.55)}
box(sl, *regions["title"], '`text_boxes["title"]`', fill=fmp, line=fm, size=10, radius=0.1, dash=True)
box(sl, *regions["image"], '`images["image"]`\nslot 0', fill="F5F3FF", line=fm, size=10, radius=0.05, dash=True)
box(sl, *regions["text"], '`text_boxes[\n"text"]`', fill=fmp, line=fm, size=10, radius=0.05, dash=True)
box(sl, *regions["table"], '`tables["stats"]`', fill="F5F3FF", line=fm, size=10, radius=0.05, dash=True)
label(sl, 1.4, 1.55, 2.5, 0.35, "**Read: what's on it**", size=13, color=fm)
reads = [(2.29, "`text_boxes` → {name: TextBoxShape}", regions["title"]),
         (3.16, "`images` → [ImageShape], by slot", regions["image"]),
         (4.095, "`tables` → {name: TableShape}", regions["table"])]
for y, text, r in reads:
    box(sl, 0.5, y - 0.25, 3.45, 0.5, text, fill=fmp, line=fm, size=11, align="left", radius=0.2)
    line(sl, 3.95, y, r[0], y, fm, 1.25)
cb, cbp = FAM["core"][:2]
for i, text in enumerate(["`slide_template` → its template's name", "`slots` · `pictures` → image slots",
                          "`pptx` → the python-pptx slide (and any of its attributes)"]):
    box(sl, 0.5, 4.75 + i * 0.6, 3.45, 0.5, text, fill=WHITE, line=RULE, size=10.5, align="left", radius=0.2)
label(sl, 9.4, 1.55, 3.4, 0.35, "**Change it: methods**", size=13, color=cb)
methods = ["`set_text(title=, text=, notes=, …)`", "`set_image(image=, left_image=, …, alt_text=)`",
           '`clear_image("image")`', "`set_table(stats=new_df)`", "`show()` · `render()` → picture",
           "`help()` → options and values"]
for i, text in enumerate(methods):
    box(sl, 9.43, 2.04 + i * 0.6, 3.4, 0.5, text, fill=cbp, line=cb, size=10.5, align="left", radius=0.2)
line(sl, 9.3, 2.29, 9.3, 5.29, cb, 1.5, head=None)
line(sl, 9.3, 3.25, 8.88, 3.25, cb, 1.5)
box(sl, 4.45, 4.75, 4.43, 1.6, "Text set later keeps its formatting, and a new picture takes the slot's place, "
    "fit, crop and border.\n\nA title or caption the slide was made **without** can't be added later: "
    "its space went to the other regions.", fill=PAPER, size=11, align="left", radius=0.06, margin=0.15)

# ================================================================ 6. SlideTemplate geometry
rows = [
    ["Class", "Arguments", "Its slide option takes"],
    [code("SlideTemplate"), "name, regions, gap=0.3", "title=, notes=, one option per region"],
    [code("ImageSlot"), "name, left, top, width, height", "any image: figure, file, array, PIL…"],
    [code("TextBox"), "… + style=\"body\", size, align, anchor=\"top\"", "text: Markdown, list, Span, Rich"],
    [code("TableSlot"), "name, left, top, width, height", "table data or a Table"],
]
s = deck.add_slide("geometry", title="SlideTemplate: your own layouts", table=Table(rows, header=True), note="""
- Positions are fractions (0 to 1) of the area below the title, or of the slide inside its 0.5 in margins when there's no title
- Every region option may be left out: an empty image slot is filled later with `slide.set_image`
- `deck.add_slide_template(t)` numbers it 7, 8, …
- `SlideTemplate.from_slide` copies a slide you already have (next slide)
""")
style_table(s.tables["table"], [0.27, 0.38, 0.35], size=11)
s.text_boxes["note"].font_size = 13
sl = s.pptx
pill(sl, "layout")
lay, layp = FAM["layout"][:2]
k = 6.4 / 13.333
ox, oy = 0.55, 1.85
shape(sl, ox, oy, 6.4, 7.5 * k, WHITE, RULE, 1.5, kind=MSO_SHAPE.RECTANGLE)
shape(sl, ox + 0.5 * k, oy + 0.5 * k, (13.333 - 1) * k, 6.5 * k, None, "94A3B8", 0.75, True, MSO_SHAPE.RECTANGLE)
box(sl, ox + 0.5 * k, oy + 0.35 * k, 12.333 * k, 0.9 * k, "**title**  (drawn when you pass title=)", fill=PAPER,
    size=10, color=MUTED, align="left", kind=MSO_SHAPE.RECTANGLE)
cx, cy, cw, ch = ox + 0.5 * k, oy + 1.55 * k, 12.333 * k, 5.45 * k
shape(sl, cx, cy, cw, ch, "F8FAFC", lay, 1.25, True, MSO_SHAPE.RECTANGLE)
g = 0.3 * k
for name, (l, t, w_, h_), text in [("chart", (0, 0, 0.6, 1), 'ImageSlot("chart",\n0, 0, 0.6, 1)'),
                                   ("text", (0.6, 0, 0.4, 0.5), 'TextBox("text",\n0.6, 0, 0.4, 0.5)'),
                                   ("stats", (0.6, 0.5, 0.4, 0.5), 'TableSlot("stats",\n0.6, 0.5, 0.4, 0.5)')]:
    rx, ry = cx + l * (cw + g), cy + t * (ch + g)
    rw, rh = (cw + g) * w_ - g, (ch + g) * h_ - g
    box(sl, rx, ry, rw, rh, f"`{text}`", fill=layp, line=lay, size=9, radius=0.05)
for frac, text in [(0, "0"), (0.6, "0.6"), (1, "1")]:
    label(sl, cx + frac * (cw + g) - 0.25 - (g if frac == 1 else 0) / 2, cy + ch + 0.02, 0.5, 0.22, text,
          size=9, color=lay, align="center")
for frac, text in [(0, "0"), (0.5, "0.5"), (1, "1")]:
    label(sl, ox - 0.08, cy + frac * (ch + g) - 0.11 - (g if frac == 1 else 0) / 2, 0.36, 0.22, text,
          size=8, color=lay, align="center")
gx = cx + 0.6 * (cw + g) - g
line(sl, gx, cy + ch * 0.75, gx + g, cy + ch * 0.75, RED, 1, head="both")
label(sl, gx - 0.45, cy + ch * 0.75 + 0.05, 1.0, 0.22, "gap", size=9, color=RED, align="center")
label(sl, ox + 6.4 - 1.6, oy + 0.0, 1.55, 0.22, "0.5 in margin", size=8, color=MUTED, align="right")
box(sl, 0.5, 5.75, 6.75, 1.2,
    'SlideTemplate("split", [\n    ImageSlot("chart", 0, 0, 0.6, 1),\n    TextBox("text", 0.6, 0, 0.4, 0.5),\n'
    '    TableSlot("stats", 0.6, 0.5, 0.4, 0.5),\n], gap=0.3)', fill="F8FAFC", line=RULE, size=10, font=MONO,
    color="1E3A8A", align="left", radius=0.05, margin=0.1)

# ================================================================ 7. from_slide
s = deck.add_slide("diagram", title="SlideTemplate.from_slide: reuse a slide",
                   caption="from_slide(presentation, slide=0, *, name=None, names=None): presentation is a path, "
                           "file object, python-pptx Presentation or Deck; slides count from 0.")
sl = s.pptx
pill(sl, "layout")


def mock(x, y, filled):
    w, h = 3.6, 2.03
    shape(sl, x, y, w, h, WHITE, RULE, 1.5, kind=MSO_SHAPE.RECTANGLE)
    shape(sl, x, y + h - 0.18, w, 0.18, "1E3A8A", kind=MSO_SHAPE.RECTANGLE)
    box(sl, x + w - 0.95, y + 0.1, 0.82, 0.28, "logo" if filled else "Picture 7", fill="E2E8F0", size=8,
        color=MUTED, radius=0.3, margin=0.01)
    label(sl, x + 0.15, y + 0.08, 2.6, 0.35, "EGT review" if filled else "Q3 review", size=13, bold=True)
    if filled:
        bx, by = x + 0.2, y + 0.6
        shape(sl, bx, by, 1.75, 1.05, "F8FAFC", RULE, 0.5, kind=MSO_SHAPE.RECTANGLE)
        for i, hgt in enumerate([0.45, 0.62, 0.8, 0.95]):
            shape(sl, bx + 0.15 + i * 0.4, by + 1.0 - hgt, 0.28, hgt - 0.02, FAM["core"][0], kind=MSO_SHAPE.RECTANGLE)
        label(sl, x + 2.1, y + 0.58, 1.35, 0.55, "Stable across\nall runs", size=10)
        label(sl, x + 2.1, y + 1.18, 1.35, 0.5, "▸ Peak 713 °C\n▸ Engine D", size=9)
    else:
        box(sl, x + 0.2, y + 0.6, 1.75, 1.05, "Picture 3", fill="E2E8F0", size=10, color=MUTED, radius=0.03)
        box(sl, x + 2.1, y + 0.6, 1.35, 0.5, "TextBox 4", fill=WHITE, line=RULE, size=10, color=MUTED, radius=0.03)
        box(sl, x + 2.1, y + 1.18, 1.35, 0.5, "TextBox 6", fill=WHITE, line=RULE, size=10, color=MUTED,
            radius=0.03)


lay, layp = FAM["layout"][:2]
label(sl, 0.5, 1.55, 3.6, 0.35, "**Your slide**  (review.pptx, slide 2)", size=12, color=MUTED)
mock(0.5, 1.95, False)
label(sl, 9.23, 1.55, 3.6, 0.35, "**A new slide** from the template", size=12, color=MUTED)
mock(9.23, 1.95, True)
box(sl, 4.85, 1.95, 3.63, 2.03, "", fill=layp, line=lay, radius=0.06)
label(sl, 4.95, 2.0, 3.4, 0.32, "**Template options**", size=12, color=lay)
for i, (opt, src) in enumerate([("title", "title placeholder"), ("image", "Picture 3"),
                                ("summary", 'TextBox 4  (renamed)'), ("text_2", "TextBox 6")]):
    label(sl, 5.0, 2.37 + i * 0.38, 3.4, 0.34, f"`{opt}`  ←  {src}", size=11)
line(sl, 4.12, 2.95, 4.83, 2.95, lay, 2)
line(sl, 8.5, 2.95, 9.21, 2.95, lay, 2)
for x, head, body, fam in [
    (0.5, "Kept as it is", "background · shapes from the layout and master · logos · lines · tables. Theme "
     "colors and fonts are written out, so it looks the same in any deck.", "core"),
    (4.85, "Becomes options", "pictures → `image`, `image_2`, … · text → `text`, `text_2`, … in reading order "
     "(top to bottom, then left to right). Text keeps its font, size, color and bullets.", "layout"),
    (9.23, "Left out, with a warning", "charts, video and embedded objects. Pictures and text inside a group "
     "stay as they are.", "util"),
]:
    strong, pale, _ = FAM[fam]
    box(sl, x, 4.2, 3.6, 1.2, f"**{head}**\n{body}", fill=pale, size=11, align="left", anchor="top", radius=0.06,
        margin=0.1)
box(sl, 0.5, 5.55, 12.33, 1.05,
    't = SlideTemplate.from_slide("review.pptx", 2, name="review",\n'
    '                             names={"TextBox 4": "summary", "Picture 7": None})   # None keeps the logo as is\n'
    'deck.add_slide("review", title="EGT review", image=fig, summary="Stable across all runs", text_2="- Peak 713 °C")',
    fill="F8FAFC", line=RULE, size=10.5, font=MONO, color="1E3A8A", align="left", radius=0.04, margin=0.1)

# ================================================================ 8. TextBoxShape
rows = [
    ["Attribute", "Values"],
    [code("font, font_size, font_color"), "typeface · points · hex"],
    [code("bold, italic, underline"), "True / False"],
    [code("align"), '"left"  "center"  "right"'],
    [code("anchor"), '"top"  "middle"  "bottom"'],
    [code("line_spacing"), "multiple of single, e.g. 1.15"],
    [code("space_before, space_after"), "points, every paragraph"],
    [code("margin, margin_left/top/right/bottom"), "inches"],
    [code("fill_color, fill_transparency"), "hex or None · 0 to 1"],
    [code("border_color/_width/_linestyle"), 'hex · points · "dash", "dot", …'],
    [code("left, top, width, height"), "inches; text rewraps"],
    [code("name, text, shape, formatting"), "read only"],
]
s = deck.add_slide("shape_page", title="TextBoxShape: format a text box", table=Table(rows, header=True),
                   note='Get it with slide.text_boxes["text"]. Reading gives None where the runs differ; '
                        "setting applies to every run and paragraph, sub-bullets included.")
style_table(s.tables["table"], [0.6, 0.4], size=11)
sl = s.pptx
pill(sl, "format")
fm, fmp = FAM["format"][:2]
bx, by, bw, bh = 1.0, 2.0, 5.2, 2.7
shape(sl, bx, by, bw, bh, fmp, fm, 2.25, kind=MSO_SHAPE.RECTANGLE)
ix, iy, iw, ih = bx + 0.7, by + 0.45, bw - 1.4, bh - 0.9
shape(sl, ix, iy, iw, ih, None, "94A3B8", 1, True, MSO_SHAPE.RECTANGLE)
t = label(sl, ix, iy, iw, ih, "", anchor="top")
tf = t.text_frame
tf.margin_left = tf.margin_right = tf.margin_top = Inches(0.05)
for i, (parts, sz) in enumerate([([("Peak EGT ", False, INK), ("713 °C", True, RED)], 18),
                                 ([("▸  Engine D runs hottest", False, INK)], 15),
                                 ([("▸  Settles within 60 s", False, INK)], 15)]):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    p.space_before = Pt(0 if i == 0 else 9)
    for text, bold, color in parts:
        r = p.add_run()
        r.text = text
        r.font.size, r.font.bold, r.font.name = Pt(sz), bold, FONT
        r.font.color.rgb = RGBColor.from_string(color)
label(sl, bx + 1.5, by + 0.08, 2.2, 0.3, "margin_top", size=9, color=MUTED, align="center")
label(sl, bx + 1.5, by + bh - 0.38, 2.2, 0.3, "margin_bottom", size=9, color=MUTED, align="center")
for xc, text in [(bx + 0.35, "margin_left"), (bx + bw - 0.35, "margin_right")]:
    lb = label(sl, xc - 0.8, by + bh / 2 - 0.15, 1.6, 0.3, text, size=9, color=MUTED, align="center")
    lb.rotation = 270
callouts = [
    (bx, by, 1, "`left`, `top`, `width`, `height`: where the box is, inches"),
    (bx + bw, by, 2, "`border_color` · `border_width` · `border_linestyle`"),
    (bx + 0.35, by + bh - 0.3, 3, "`fill_color` · `fill_transparency` (the fill only)"),
    (bx + bw - 0.35, by + 0.22, 4, "`margin` and `margin_left` … `margin_bottom`, inches"),
    (ix + iw - 0.3, iy + 0.25, 5, "`font` · `font_size` · `font_color` · `bold` · `italic` · `underline`"),
    (ix + iw - 0.3, iy + 0.95, 6, "`line_spacing` · `space_before` · `space_after`"),
]
for i, (x, y, n, text) in enumerate(callouts):
    badge(sl, x, y, n, fm)
    badge(sl, 0.68, 5.0 + i * 0.32, n, fm, d=0.24)
    label(sl, 0.85, 4.86 + i * 0.32, 4.4, 0.28, text, size=10.5)
gx, gy = 5.55, 5.1
label(sl, gx - 0.05, 4.8, 1.75, 0.27, "**align** →", size=10, color=fm, align="center")
label(sl, gx - 0.8, gy + 0.3, 0.78, 0.9, "**anchor**\n↓", size=10, color=fm, align="center")
for r_, a in enumerate(["top", "middle", "bottom"]):
    for c_, al in enumerate(["left", "center", "right"]):
        cell = shape(sl, gx + c_ * 0.55, gy + r_ * 0.5, 0.55, 0.5, WHITE, RULE, 0.75, kind=MSO_SHAPE.RECTANGLE)
        d = 0.12
        dx = {"left": 0.06, "center": 0.275 - d / 2, "right": 0.55 - 0.06 - d}[al]
        dy = {"top": 0.06, "middle": 0.25 - d / 2, "bottom": 0.5 - 0.06 - d}[a]
        shape(sl, gx + c_ * 0.55 + dx, gy + r_ * 0.5 + dy, d, d, fm, kind=MSO_SHAPE.OVAL)

# ================================================================ 9. ImageShape
img = Image.new("RGB", (600, 300))
dr = ImageDraw.Draw(img)
for yy in range(300):
    dr.line([(0, yy), (600, yy)], fill=(int(120 + yy * 0.3), int(170 + yy * 0.2), 235))
dr.ellipse([440, 40, 520, 120], fill=(253, 224, 71))
dr.polygon([(0, 300), (0, 200), (120, 130), (260, 210), (380, 150), (600, 230), (600, 300)], fill=(22, 163, 74))
dr.polygon([(0, 300), (0, 250), (200, 210), (420, 260), (600, 240), (600, 300)], fill=(21, 128, 61))
dr.rectangle([0, 0, 599, 299], outline=(15, 23, 42), width=3)
scene = WORK / "scene.png"
img.save(scene)

rows = [
    ["Attribute", "Values"],
    [code("fit"), '"contain" (default) · "cover" · "stretch"'],
    [code("crop_left/top/right/bottom"), "fraction cut off, 0 to under 1"],
    [code("transparency"), "0 (opaque) to 1 (invisible)"],
    [code("border_color/_width/_linestyle"), "hex · points · dash style"],
    [code("left, top, width, height"), "the slot's, inches; refits the picture"],
    [code("alt_text"), "description for screen readers"],
    [code("slot, name, shape, formatting"), "read only"],
]
s = deck.add_slide("shape_page", title="ImageShape: format a picture slot", table=Table(rows, header=True),
                   note="Get it with slide.images['image']. Fit, crop, transparency and border belong to the slot: "
                        "slide.set_image(image=new, alt_text=…) keeps them; slide.clear_image('image') empties it.")
style_table(s.tables["table"], [0.5, 0.5], size=11)
sl = s.pptx
pill(sl, "format")
fm, fmp = FAM["format"][:2]
sw, sh = 1.85, 1.4
for i, (mode, note) in enumerate([("contain", "fits inside, centered"), ("cover", "fills; overflow cropped evenly"),
                                  ("stretch", "fills, distorted")]):
    x, y = 0.5 + i * 2.2, 2.0
    label(sl, x, 1.6, sw, 0.32, f'`fit="{mode}"`', size=11, color=fm, align="center")
    if mode == "contain":
        sl.shapes.add_picture(str(scene), Inches(x), Inches(y + (sh - sw / 2) / 2), Inches(sw), Inches(sw / 2))
    elif mode == "cover":
        pic = sl.shapes.add_picture(str(scene), Inches(x), Inches(y), Inches(sw), Inches(sh))
        over = (2 * sh - sw) / (2 * sh) / 2
        pic.crop_left = pic.crop_right = over
    else:
        sl.shapes.add_picture(str(scene), Inches(x), Inches(y), Inches(sw), Inches(sh))
    shape(sl, x, y, sw, sh, None, fm, 1.5, True, MSO_SHAPE.RECTANGLE)
    label(sl, x - 0.1, y + sh + 0.05, sw + 0.2, 0.3, note, size=10, color=MUTED, align="center")
label(sl, 0.5, 4.0, 6.3, 0.32, "**Crop first, then fit:** the part you keep gets bigger", size=12, color=fm)
px, py, pw, ph = 0.5, 4.45, 2.8, 1.4
sl.shapes.add_picture(str(scene), Inches(px), Inches(py), Inches(pw), Inches(ph))
shape(sl, px, py, pw * 0.4, ph, "0F172A", kind=MSO_SHAPE.RECTANGLE, alpha=0.55)
shape(sl, px + pw * 0.4, py, pw * 0.6, ph * 0.25, "0F172A", kind=MSO_SHAPE.RECTANGLE, alpha=0.55)
label(sl, px + 0.05, py + ph * 0.42, pw * 0.4 - 0.1, 0.5, "`crop_left\n= 0.4`", size=9, color=WHITE, align="center")
label(sl, px + pw * 0.4, py + 0.02, pw * 0.6, 0.3, "`crop_top = 0.25`", size=9, color=WHITE, align="center")
line(sl, px + pw + 0.1, py + ph / 2, px + pw + 0.6, py + ph / 2, fm, 2)
slx, sly, slw, slh = 4.05, 4.4, 2.7, 1.5
shape(sl, slx, sly, slw, slh, "F8FAFC", fm, 1.5, True, MSO_SHAPE.RECTANGLE)
kept_ar = (0.6 * 600) / (0.75 * 300)
kh = slw / kept_ar
pic = sl.shapes.add_picture(str(scene), Inches(slx), Inches(sly + (slh - kh) / 2), Inches(slw), Inches(kh))
pic.crop_left, pic.crop_top = 0.4, 0.25
label(sl, slx, sly + slh + 0.03, slw, 0.3, '`fit="contain"` in the same slot', size=10, color=MUTED, align="center")
label(sl, 0.5, 6.2, 6.3, 0.5, "The whole image stays in the file, so PowerPoint's Crop tool can bring it back.",
      size=10.5, color=MUTED)

# ================================================================ 10. TableShape & Cells
rows = [
    ["Attribute", "Values"],
    [code("header_fill, header_font_color"), "hex"],
    [code("band_color"), "hex; None: no bands"],
    [code("grid"), '"horizontal" · "all" · "outer" · "none"'],
    [code("grid_color, grid_width"), "hex · points"],
    [code("font, font_size"), "every cell"],
    [code("column_widths"), "[inches, …]"],
    [code("left, top, width"), "inches; width rescales columns"],
    [code("height, rows, columns, values"), "read only"],
]
cells = [
    ["Selector", "Cells it picks"],
    [code("t.header"), "row 0"],
    [code("t.body"), "every row after the header"],
    [code("t.row(i), t.column(j)"), "one row or column; negatives count from the end"],
    [code("t.cell(i, j)"), "one cell"],
    [code("t.cells"), "every cell"],
]
s = deck.add_slide("table_page", title="TableShape and Cells: format a table",
                   table=Table(rows, header=True), cells=Table(cells, header=True))
style_table(s.tables["table"], [0.55, 0.45], size=11)
style_table(s.tables["cells"], [0.38, 0.62], size=11)
s.tables["cells"].header_fill = FAM["format"][0]
sl = s.pptx
pill(sl, "format")
fm, fmp = FAM["format"][:2]
tx, ty, cw_, rh_ = 1.6, 2.15, 0.93, 0.4
data = [["Engine", "Peak", "Oil", "Torque", "Status"], ["A", "686", "97.8", "251", "Pass"],
        ["B", "696", "100.2", "258", "Pass"], ["C", "706", "104.0", "263", "Watch"],
        ["D", "713", "105.7", "270", "Watch"], ["E", "690", "99.1", "255", "Pass"]]
for r_, row in enumerate(data):
    for c_, val in enumerate(row):
        fill = NAVY if r_ == 0 else ("F1F5F9" if r_ % 2 == 0 else WHITE)
        box(sl, tx + c_ * cw_, ty + r_ * rh_, cw_, rh_, val, fill=fill, line=RULE, lw=0.5, size=10,
            color=WHITE if r_ == 0 else INK, bold=r_ == 0, kind=MSO_SHAPE.RECTANGLE, margin=0.02)
T = len(data[0]) * cw_
shape(sl, tx - 0.03, ty + 2 * rh_ - 0.03, T + 0.06, rh_ + 0.06, None, "D97706", 2.25, kind=MSO_SHAPE.RECTANGLE)
shape(sl, tx + 4 * cw_ - 0.05, ty - 0.05, cw_ + 0.1, len(data) * rh_ + 0.1, None, "16A34A", 2.25,
      kind=MSO_SHAPE.RECTANGLE)
shape(sl, tx + cw_, ty + 3 * rh_, cw_, rh_, None, RED, 2.5, kind=MSO_SHAPE.RECTANGLE)
label(sl, 0.45, ty, 1.05, rh_, "`t.header`", size=10, color=NAVY, align="right")
label(sl, 0.45, ty + 2 * rh_, 1.05, rh_, "`t.row(2)`", size=10, color="D97706", align="right")
line(sl, 1.5, ty + rh_ + 0.03, 1.5, ty + len(data) * rh_ - 0.03, fm, 1.5, head=None)
label(sl, 0.45, ty + 4 * rh_, 1.0, rh_, "`t.body`", size=10, color=fm, align="right")
label(sl, tx + 3.6 * cw_, ty - 0.45, 1.6, 0.32, "`t.column(-1)`", size=10, color="16A34A", align="center")
label(sl, tx + 0.6 * cw_, ty + len(data) * rh_ + 0.12, 1.6, 0.3, "`t.cell(3, 1)`", size=10, color=RED,
      align="center")
line(sl, tx + 1.5 * cw_, ty + len(data) * rh_ + 0.12, tx + 1.5 * cw_, ty + 4 * rh_ - 0.02, RED, 1.25)
box(sl, 0.5, 5.15, 6.3, 1.3, "**Every selector takes:** `font` · `font_size` · `font_color` · `bold` · `italic` · "
    "`underline` · `align` · `anchor` · `fill_color` · `margin`\n\n"
    'e.g.  `t.column(-1).align = "center"`   `t.cell(3, 1).font_color = "DC2626"`',
    fill=fmp, line=fm, size=11, align="left", radius=0.06, margin=0.12)
label(sl, 0.5, 6.55, 6.3, 0.45, "Get it with slide.tables[\"stats\"]. slide.set_table(stats=new_df) puts new data "
      "in, formatted as before.", size=10.5, color=MUTED, italic=True)

# ================================================================ 11. Table data
s = deck.add_slide("diagram", title="Table: data in, formatted cells out",
                   caption="Cells take Markdown, Span and Rich like text boxes · number columns are right-aligned · "
                           "None, NaN and pd.NA leave a cell blank.")
sl = s.pptx
pill(sl, "content")
con, conp = FAM["content"][:2]
label(sl, 0.5, 1.55, 3.4, 0.35, "**Any of these**", size=13, color=con)
inputs = [("pandas DataFrame / Series", "column names → header"),
          ("dict of columns", '`{"Engine": ["A", "B"], …}`'),
          ("list of rows", '`[["Engine", "Peak"], ["A", 684]]`'),
          ("list of dicts", "one dict per row"),
          ("2-D numpy array", "no header unless `header=True`")]
for i, (head, sub) in enumerate(inputs):
    y = 1.98 + i * 0.86
    box(sl, 0.5, y, 3.5, 0.72, f"**{head}**\n{sub}", fill=conp, line=con, size=11, radius=0.15)
    line(sl, 4.0, y + 0.36, 4.75, 4.15, con, 1.25)
box(sl, 4.75, 2.45, 3.55, 3.4, "", fill=WHITE, line=con, lw=2, radius=0.06)
label(sl, 4.85, 2.5, 3.4, 0.6, "**Table**(data, *, header=None,\nindex=None, number_format=None)", size=12)
for i, text in enumerate(["`header=`  False drops it · True makes an array's first row the header",
                          "`index=`  a DataFrame's index as the first column (auto: not if it's 0, 1, 2, …)",
                          '`number_format=`  ".1f" · a function · {column: format}',
                          "`.rows` · `.columns` · `Table.of(data)`"]):
    box(sl, 4.9, 3.18 + i * 0.66, 3.25, 0.58, text, fill=conp, size=10, align="left", radius=0.1)
cb, cbp = FAM["core"][:2]
lay, layp = FAM["layout"][:2]
fm, fmp = FAM["format"][:2]
label(sl, 9.2, 1.55, 3.6, 0.35, "**Goes into**", size=13, color=lay)
dests = [('`TableSlot("stats", …)`\nregion → `stats=data`', layp, lay),
         ('the built-in "table" slide\n`table=data`', cbp, cb),
         ("`slide.set_table(stats=new)`\nkeeps the formatting", cbp, cb)]
for i, (text, fill, ln) in enumerate(dests):
    y = 1.98 + i * 0.95
    box(sl, 9.2, y, 3.63, 0.8, text, fill=fill, line=ln, size=11, radius=0.15)
    line(sl, 8.3, 4.15, 9.2, y + 0.4, con, 1.25)
box(sl, 9.2, 5.05, 3.63, 0.8, '**TableShape**\n`slide.tables["stats"]`', fill=fmp, line=fm, size=11, radius=0.15)
line(sl, 11.0, 4.6, 11.0, 5.05, fm, 1.5)

# ================================================================ 12. Images
s = deck.add_slide("diagram", title="Images: anything picture-like goes in",
                   caption="Pictures are scaled to fit their slot without distortion and centered "
                           "(ImageShape.fit changes that).")
sl = s.pptx
pill(sl, "content")
label(sl, 0.5, 1.55, 3.6, 0.35, "**Any of these**", size=13, color=con)
inputs = ["file path (`str` / `Path`) · `bytes` · file object", "matplotlib `Figure` · `Axes` · axes array",
          "anything with `.savefig` (seaborn grids)", "plotly figure (needs kaleido)", "PIL image",
          "numpy `HxW` · `HxWx3` · `HxWx4`\n(floats in 0–1 scaled to 0–255)", "any object with `_repr_png_`"]
y = 1.95
for text in inputs:
    h = 0.75 if "\n" in text else 0.52
    box(sl, 0.5, y, 3.75, h, text, fill=conp, line=con, size=10.5, radius=0.2)
    line(sl, 4.25, y + h / 2, 4.85, 4.2, con, 1.25)
    y += h + 0.1
box(sl, 4.85, 2.9, 3.4, 2.6, "", fill=WHITE, line=con, lw=2, radius=0.06)
label(sl, 4.95, 2.95, 3.2, 0.6, "**render_image**(obj, *, dpi=200,\nclose_figures=False)", size=12)
for i, text in enumerate(["→ (PNG bytes, (width, height))", "`Deck(dpi=…)` sets the resolution",
                          "`Deck(close_figures=True)` frees matplotlib figures once placed"]):
    box(sl, 5.0, 3.62 + i * 0.6, 3.1, 0.52, text, fill=conp, size=10, align="left", radius=0.1)
label(sl, 9.2, 1.55, 3.6, 0.35, "**Goes into**", size=13, color=lay)
dests = [('`ImageSlot("chart", …)`\nregion → `chart=fig`', layp, lay),
         ("`slide.set_image(image=fig)`", cbp, cb),
         ("`deck.add_image_pairs(figs,\ntitles=, takeaways=)`", cbp, cb)]
for i, (text, fill, ln) in enumerate(dests):
    y = 1.98 + i * 0.95
    box(sl, 9.2, y, 3.63, 0.8, text, fill=fill, line=ln, size=11, radius=0.15)
    line(sl, 8.25, 4.2, 9.2, y + 0.4, con, 1.25)
box(sl, 9.2, 5.05, 3.63, 0.8, '**ImageShape**\n`slide.images["image"]`', fill=fmp, line=fm, size=11, radius=0.15)
line(sl, 11.0, 4.6, 11.0, 5.05, fm, 1.5)

# ================================================================ 13. Text
md_rows = [
    ["You write", "You get"],
    [code("**bold**"), "**bold**"],
    [code("*italic*"), "*italic*"],
    [code("***both***"), "***both***"],
    [code("`code`"), "`code`"],
    [code("[text](https://…)"), "[a link](https://example.org)"],
    [code("[text]{.hot}"), "[the theme style \"hot\"]{.hot}"],
    [code("- item / indented"), "bullet / sub-bullet"],
    [code("1. item"), "numbered item"],
    [code("# line"), "**a bold line**"],
    [code("\\*"), "a literal *"],
]
s = deck.add_slide("text_page", title="Text: strings, lists, Span, Rich, Numbered", table=Table(md_rows, header=True),
                   note="Span(text, style=, bold=, italic=, underline=, color=, size=, font=, link=): fields it "
                        "leaves out come from the text around it. md(text) reads Markdown when "
                        "Deck(markdown=False).")
style_table(s.tables["table"], [0.5, 0.5], size=12)
sl = s.pptx
pill(sl, "content")
pairs = [
    ('"Peak **713 °C** on *engine D*"', [[("Peak ", {}), ("713 °C", {"bold": True}), (" on ", {}),
                                         ("engine D", {"italic": True})]], 0.62),
    ('"""\n- Stable\n  - all engines\n- Quiet\n"""', [[("▸ Stable", {})], [("     – all engines", {"size": 11})],
                                                   [("▸ Quiet", {})]], 1.12),
    ('["Stable", ["all engines"], "Quiet"]', [[("▸ Stable", {})], [("     – all engines", {"size": 11})],
                                             [("▸ Quiet", {})]], 0.92),
    ('Rich("EGT ", Span("713 °C",\n     bold=True, color="DC2626"))', [[("EGT ", {}), ("713 °C",
                                                                       {"bold": True, "color": RED})]], 0.7),
    ('Numbered(["Collect", "Clean",\n          ["drop NaNs"]])', [[("1. Collect", {})], [("2. Clean", {})],
                                                              [("     a. drop NaNs", {"size": 11})]], 0.98),
]
label(sl, 0.5, 1.55, 3.9, 0.32, "**A text option takes…**", size=12, color=con)
label(sl, 4.9, 1.55, 2.9, 0.32, "**…and shows**", size=12, color=con)
y = 1.92
for src, result, h in pairs:
    box(sl, 0.5, y, 3.95, h, src, fill="F8FAFC", line=RULE, size=10, font=MONO, color="1E3A8A", align="left",
        radius=0.06, margin=0.08)
    line(sl, 4.47, y + h / 2, 4.88, y + h / 2, con, 1.5)
    rb = box(sl, 4.9, y, 2.88, h, "", fill=WHITE, line=con, radius=0.06)
    tf = rb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.12)
    for i, runs in enumerate(result):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        for text, o in runs:
            r = p.add_run()
            r.text = text
            r.font.size = Pt(o.get("size", 13))
            r.font.bold, r.font.italic, r.font.name = o.get("bold", False), o.get("italic", False), FONT
            r.font.color.rgb = RGBColor.from_string(o.get("color", INK))
    y += h + 0.13

# ================================================================ 14. Theme & TextStyle
rows = [
    ["Field", "Default"],
    [code("font"), '"Calibri"; None: the template\'s'],
    [code("title_font, title_bold"), "None (= font) · True"],
    [code("title_size, title_slide_size"), "32 · 44"],
    [code("subtitle_size, body_size"), "22 · 18"],
    [code("caption_size, table_size"), "14 · 14"],
    [code("title_color, text_color"), "1F2937 · 374151"],
    [code("muted_color, accent_color"), "6B7280 · 2563EB"],
    [code("background_color"), "None (white)"],
    [code("line_spacing, paragraph_spacing"), "1.0 · 0.4 × text size"],
    [code("bullet_chars, bullet_indent"), '("•", "–") · 0.3 in'],
    [code("sub_bullet_step"), "2 pt smaller per level"],
    [code("styles"), "{name: TextStyle}"],
]
s = deck.add_slide("theme_page", title="Theme and TextStyle: the look", table=Table(rows, header=True),
                   note="TextStyle(font, size, color, bold, italic, underline, align): fields left as None come "
                        "from the style it changes, or the body size and text color.")
style_table(s.tables["table"], [0.6, 0.4], size=11)
sl = s.pptx
pill(sl, "look")
L, LP = FAM["look"][:2]
W = 6.85
box(sl, 0.5, 1.6, W, 0.75, "**Theme**(font=, title_size=, body_size=, …, accent_color=, styles={…})\n"
    "`Deck(theme=…)` · fields feed the built-in styles", fill=L, size=12, color=WHITE, code_color="DCFCE7")
line(sl, 0.5 + W / 2, 2.35, 0.5 + W / 2, 2.62, L, 1.75)
box(sl, 0.5, 2.62, W, 1.72, "", fill=LP, line=L, radius=0.06)
label(sl, 0.62, 2.66, W - 0.2, 0.32, "**Named styles**, each one a `TextStyle`", size=11)
built = ["title", "title_slide", "subtitle", "body", "caption", "takeaway", "code", "table", "table_header"]
for i, n in enumerate(built):
    x = 0.65 + (i % 5) * 1.31
    yy = 3.03 + (i // 5) * 0.45
    box(sl, x, yy, 1.22, 0.36, f"`{n}`", fill=WHITE, line=L, size=10, radius=0.3, margin=0.01)
box(sl, 0.65, 3.93, W - 0.3, 0.33, '+ your own:  `styles={"hot": TextStyle(color="DC2626", bold=True)}`', fill=WHITE,
    line=L, size=10, radius=0.3, dash=True, margin=0.01)
line(sl, 0.5 + W / 2, 4.34, 0.5 + W / 2, 4.6, L, 1.75)
label(sl, 0.5, 4.58, 2, 0.3, "**Used by**", size=11, color=L)
ux = 0.5
for text, uw in [('`TextBox(style="note")`', 2.0), ('`text_style="hot"`', 1.55), ('`Span(…, style="hot")`', 1.9),
                 ("`[text]{.hot}`", 1.27)]:
    box(sl, ux, 4.9, uw, 0.45, text, fill=WHITE, line=L, size=9.5, radius=0.3, margin=0.01)
    ux += uw + 0.06
label(sl, 0.5, 5.52, W, 0.3, "**Later wins** when they set the same thing", size=11, color=L)
ladder = ["Theme field", "named style", "TextBox size= / align=", "Span in a line", "shape view, set after"]
for i, text in enumerate(ladder):
    k_ = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
    shade = ["DCFCE7", "BBF7D0", "86EFAC", "4ADE80", "16A34A"][i]
    box(sl, 0.5 + i * 1.37, 5.85, 1.45, 0.8, text, fill=shade, size=9.5, color=WHITE if i == 4 else INK,
        kind=k_, radius=None, margin=0.02, bold=i == 4)

# ================================================================ 15. previews, overflow, help
s = deck.add_slide("diagram", title="Previews, overflow and help",
                   caption="Previews: install LibreOffice for exact ones (UNIDECK_SOFFICE points at soffice); "
                           "fonts missing from your computer are substituted.")
sl = s.pptx
pill(sl, "util")
U, UP = FAM["util"][:2]
cols = [(0.5, "Previews"), (4.73, "Text too tall for its box"), (8.96, "Help")]
for x, head in cols:
    box(sl, x, 1.6, 3.87, 0.45, f"**{head}**", fill=U, size=13, color=WHITE, radius=0.2)
x = 0.5
box(sl, x, 2.25, 3.87, 0.62, "`slide.show()` · `deck.show(columns=3)`\n`deck.render()` → PIL images", fill=UP,
    size=10.5, radius=0.15)
line(sl, x + 1.93, 2.87, x + 1.93, 3.1, U, 1.5)
box(sl, x + 0.68, 3.1, 2.5, 0.95, '`engine="auto"`\nLibreOffice installed?', fill=WHITE, line=U, size=10.5,
    kind=MSO_SHAPE.DIAMOND, radius=None)
line(sl, x + 0.68, 3.575, x + 0.45, 4.35, U, 1.5)
line(sl, x + 3.18, 3.575, x + 3.42, 4.35, U, 1.5)
label(sl, x, 3.75, 0.5, 0.3, "yes", size=10, color=U)
label(sl, x + 3.4, 3.75, 0.5, 0.3, "no", size=10, color=U)
box(sl, x, 4.35, 1.85, 1.15, '`"libreoffice"`\nexact\n~1 s per call', fill=FAM["look"][1], line=FAM["look"][0],
    size=10.5, radius=0.1)
box(sl, x + 2.02, 4.35, 1.85, 1.15, '`"builtin"`\nPillow, close\n~0.05 s per slide', fill=FAM["content"][1],
    line=FAM["content"][0], size=10.5, radius=0.1)
box(sl, x, 5.7, 3.87, 0.82, "Choose per call (`engine=`) or per deck (`render_engine=`). A failed render raises "
    "`RenderError`.", fill=PAPER, size=10, align="left", radius=0.08, margin=0.1)
x = 4.73
box(sl, x, 2.25, 3.87, 0.62, "unideck measures each box's text as it adds it", fill=UP, size=10.5, radius=0.15)
line(sl, x + 1.93, 2.87, x + 1.93, 3.1, U, 1.5)
box(sl, x + 0.18, 3.1, 3.5, 0.62, "`Deck(overflow=…)`  or  `deck.overflow`", fill=WHITE, line=U, size=10.5,
    radius=0.15)
line(sl, x + 0.3, 3.72, x + 0.3, 5.26, U, 1.25, head=None)
for i, (opt, effect, fam) in enumerate([('"warn"', "default: warns with `TextOverflowWarning`", "content"),
                                        ('"shrink"', "PowerPoint autofit, already shrunk, down to half size",
                                         "look"),
                                        ('"ignore"', "no check", "util")]):
    yy = 3.92 + i * 0.58
    line(sl, x + 0.3, yy + 0.25, x + 0.45, yy + 0.25, U, 1.25)
    box(sl, x + 0.45, yy, 1.0, 0.5, f"`{opt}`", fill=FAM[fam][1], line=FAM[fam][0], size=10, radius=0.2,
        margin=0.02)
    label(sl, x + 1.52, yy, 2.35, 0.5, effect, size=10)
box(sl, x, 5.7, 3.87, 0.82, "Tables too tall for their space follow the same setting. Measured with installed "
    "fonts, so leave a little room.", fill=PAPER, size=10, align="left", radius=0.08, margin=0.1)
x = 8.96
helps = [("`unideck.help()`", "overview, before you have a deck"),
         ("`deck.help()`", "every method, by category"),
         ('`deck.help("add_slide")`', "one method's signature and docs"),
         ('`deck.help("Slide.set_image")`', "a Slide method"),
         ('`deck.help("image_text")` / `(7)`', "one template's options"),
         ('`deck.help("Slides")`', "one category"),
         ("`slide.help()`", "this slide's options and values")]
for i, (call, what) in enumerate(helps):
    y = 2.25 + i * 0.6
    box(sl, x, y, 3.87, 0.52, f"{call}\n{what}", fill=UP if i % 2 == 0 else WHITE, line=RULE, size=9.5,
        align="left", radius=0.12, margin=0.08)

# ================================================================ 16. cheat sheet
rows = [["Name", "Family", "Where you get it", "Key controls"],
        [code("Deck"), "build", "Deck(path, …) · Deck.from_presentation", "add_slide · add_slide_template · save · show"],
        [code("Slide"), "build", "deck.add_slide(…) · deck.slides[i]", "set_text · set_image · set_table · text_boxes · images · tables"],
        [code("SlideTemplate"), "lay out", "SlideTemplate(name, regions, gap) · from_slide", "regions · gap · name"],
        [code("ImageSlot"), "lay out", "a SlideTemplate region", "name · left · top · width · height"],
        [code("TextBox"), "lay out", "a SlideTemplate region", "position, plus style · size · align · anchor"],
        [code("TableSlot"), "lay out", "a SlideTemplate region", "name · left · top · width · height"],
        [code("TextBoxShape"), "format", "slide.text_boxes[name]", "font… · align · anchor · spacing · margin · fill · border · position"],
        [code("ImageShape"), "format", "slide.images[name]", "fit · crop_* · transparency · border · position · alt_text"],
        [code("TableShape"), "format", "slide.tables[name]", "header_fill · band_color · grid… · font · column_widths · position"],
        [code("Cells"), "format", "t.cell · t.row · t.column · t.header · t.body", "font… · align · anchor · fill_color · margin"],
        [code("Table"), "content", "Table(data, header=, index=, number_format=)", "how data becomes cells"],
        [code("Span"), "content", "Span(text, …)", "style · bold · italic · underline · color · size · font · link"],
        [code("Rich"), "content", "Rich(*parts)", "strings and Spans as one line"],
        [code("Numbered"), "content", "Numbered(items, start=1)", "numbered list, nested levels"],
        [code("md"), "content", "md(text)", "Markdown when markdown=False"],
        [code("render_image"), "content", "render_image(obj, dpi=, close_figures=)", "any image → PNG bytes, size"],
        [code("Theme"), "style", "Theme(…) → Deck(theme=)", "fonts · sizes · colors · spacing · bullets · styles"],
        [code("TextStyle"), "style", "TextStyle(…) in Theme(styles=)", "font · size · color · bold · italic · underline · align"],
        [code("help"), "diagnose", "unideck.help() · deck.help(topic) · slide.help()", "overview · method · template · category"],
        [code("TextOverflowWarning"), "diagnose", 'Deck(overflow="warn")', "text too tall for its box"],
        [code("RenderError"), "diagnose", "show() / render()", "a preview couldn't be drawn"]]
s = deck.add_slide("full_table", title="Cheat sheet: every public name", table=Table(rows, header=True))
t = s.tables["table"]
style_table(t, [0.17, 0.08, 0.35, 0.40], size=10.5)
fam_of = {"build": "core", "lay out": "layout", "format": "format", "content": "content", "style": "look",
          "diagnose": "util"}
for r_ in range(1, len(rows)):
    fam = fam_of[rows[r_][1]]
    c = t.cell(r_, 1)
    c.fill_color, c.font_color, c.bold = FAM[fam][1], FAM[fam][0], True

deck.save()
print("saved", OUT.resolve(), len(deck.slides), "slides")
if "--render" in sys.argv:
    for i, im in enumerate(deck.render(engine="libreoffice")):
        im.save(WORK / f"ref{i:02d}.png")
