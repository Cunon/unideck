# unideck

Build multi-slide PowerPoint decks from plots and text, fast. Hand it whatever
your analysis produces (matplotlib figures, arrays, PIL images, files) and
it lays out clean 16:9 slides.

```bash
pip install -e .            # or: pip install -e ".[dev]" for tests
```

## Quick start

```python
from unideck import Deck

with Deck("results.pptx", close_figures=True) as deck:   # saves on exit
    deck.add_slide("title", title="Experiment results", subtitle="Batch 7 · Oct 2026")

    for fig, summary in zip(figures, summaries):
        deck.add_slide("image_text", image=fig, text=summary, title=fig.get_label())

    deck.add_image_pairs(more_figures, titles=pair_titles)
```

Call `deck.help()` (or `unideck.help()` before you have a deck) for a
categorized overview of every method, the image and text types accepted, the
theme options and the deck's settings. `deck.help('add_slide')` prints
one method's signature and full docstring, `deck.help('Slide.set_image')` a
slide method's, `deck.help('image_text')` one slide template's options, and
`deck.help('Slides')` one category. Output is colored in a
terminal and in Jupyter, plain when piped; `NO_COLOR=1` turns color off.

See [`examples/Unideck_Tutorial.ipynb`](examples/Unideck_Tutorial.ipynb) for a
complete, hands-on tutorial that builds a deck on a PowerPoint template: images
of every kind, text and styling, Markdown, your own slide templates, slide
templates copied from a slide, and more.

## Template Designer

unideck comes with a browser GUI for designing the PowerPoint template itself: slide layouts with
placeholders, text boxes, shapes, lines and pictures, each fully formatted. It can also open an
existing .pptx/.potx and edit its layouts in place.

```bash
unideck-designer          # or: python -m unideck.designer, or ./designer.sh from this repo
```

```python
import unideck.designer
unideck.designer.launch()   # from a notebook: runs in the background, opens a browser tab
```

Use what it exports with `Deck(template=..., title_layout=..., content_layout=...)`, and turn any
other designed layout into a slide template with `SlideTemplate.from_slide` (the export includes a
sample slide per layout for this). [`examples/Template_Designer_Demo.ipynb`](examples/Template_Designer_Demo.ipynb)
walks through it, and [`src/unideck/designer/README.md`](src/unideck/designer/README.md) documents
the designer.

## Slide types

Every slide is made with `deck.add_slide(template, **options)`. `template` picks the
layout, by number or by name, and the options (all passed by keyword) fill it in:

| # | `template` | Options | Layout |
| --- | --- | --- | --- |
| 1 | `"title"` | `title`, `subtitle=None` | Centered title, accent rule, subtitle |
| 2 | `"image"` | `image=None`, `title=None`, `takeaway=None` | One image filling the slide |
| 3 | `"two_images"` | `left_image=None`, `right_image=None`, `title=None`, `takeaway=None` | Two images side by side |
| 4 | `"image_text"` | `image=None`, `text`, `title=None`, `takeaway=None`, `text_side="right"`, `image_fraction=0.62`, `font_size=None`, `text_style="body"` | One large image with a text box beside it |
| 5 | `"text"` | `text`, `title=None`, `takeaway=None`, `font_size=None`, `text_style="body"` | Title over full-width text or bullets |
| 6 | `"table"` | `table`, `title=None`, `takeaway=None`, `font_size=None` | A table across the slide (see [Tables](#tables)) |

Every template but `"title"` takes a `takeaway`: the slide's point, in a slim
box across the bottom of the content area, filled with the theme's
`takeaway_fill` and thinly outlined in its `accent_color`. Left out, the rest
of the slide takes its room.

```python
deck.add_slide("title", title="Results", subtitle="Batch 7")
deck.add_slide("image", image=fig, title="EGT", takeaway="Engine A peaks at 718 °C")
deck.add_slide("two_images", left_image=hist, right_image=box, takeaway="Skewed right, with two outliers")
deck.add_slide(5, title="Takeaways", text="""
    - Stable
    - Quiet
""")   # 5 is "text"
deck.add_slide("table", title="Peak EGT", table=df)   # a DataFrame, dict of columns, list of rows, ...
```

Every template also accepts `notes="..."` for speaker notes, and `add_slide`
returns a unideck `Slide`. An unknown template or an option the template doesn't take
raises an error listing what is accepted. All slides are kept, in order, in
`deck.slides`, and `deck.slide_templates` lists the templates as `{number: name}`.

To see what a template takes, ask for it by name or number. This works for
your own templates too:

```python
deck.help("image_text")      # or deck.help(4): every option, its default and what it does
```

To see what a template looks like, render a demo of it. Every object it holds is
filled in and labeled with the option that fills it: images are gray crossed boxes
filling their slots, text boxes are outlined to show their extent, and tables have
sample rows. The demo uses the deck's theme and PowerPoint template, and the deck
itself is left as it was:

```python
deck.show_template("image_text")   # one template, by name, number or SlideTemplate
deck.show_template()               # every template of the deck, tiled 3 across
Deck().show_template()             # the built-in templates

images = deck.render_template(["title", 7])   # PIL images instead, like deck.render
images[0].save("title_demo.png")
```

A slide you've already made knows its template (`slide.slide_template`), and
`slide.help()` prints that template's options next to the values the slide was
given, marking defaults and showing which image slots are still empty:

```python
slide = deck.slides[3]
slide.help()
# ...
# 🛠️  THIS SLIDE  (deck.slides[3]):
#   • text = '\n    - Peak 718 °C\n    - Engine C runs hottest\n'
#   • image = slot 0, filled
#   • title = 'EGT'
#   • text_side = 'right'  (default)
#   ...
```

### Your own slide templates

Describe a layout as named regions, each an `ImageSlot`, a `TextBox` or a
`TableSlot`, placed as fractions (0 to 1) of the area below the title, then register it
with `deck.add_slide_template`. It gets the next number, starting at 7:

```python
from unideck import Deck, ImageSlot, SlideTemplate, TextBox

three_up = SlideTemplate("three_up", [
    ImageSlot("a", left=0,   top=0, width=1/3, height=0.85),
    ImageSlot("b", left=1/3, top=0, width=1/3, height=0.85),
    ImageSlot("c", left=2/3, top=0, width=1/3, height=0.85),
    TextBox("note", left=0, top=0.85, width=1, height=0.15, style="caption"),
])

deck = Deck("results.pptx")
deck.add_slide_template(three_up)             # -> 7
deck.add_slide(7, a=fig1, b=fig2, c=fig3, title="Three engines", note="Same scale")
deck.add_slide("three_up", a=fig4, title="Just one so far")   # b and c left empty
```

- Region names become the slide's options, alongside `title` and `notes`.
  All are optional: a missing image leaves an empty slot (fill it later with
  `slide.set_image(b=fig)`) and a missing text leaves no text box.
- Neighboring regions are 0.3 in apart, regions at the edge of the area stay
  flush with it, and equal fractions give equal-sized regions. Change the
  spacing with `SlideTemplate(..., gap=0.1)` (inches) to pack a grid tighter, or
  `gap=0` to place regions exactly where their fractions say.
- `TextBox` takes `style="body"` (default), `"caption"` (smaller, muted,
  centered), a style of your own from `Theme(styles=...)` or a `TextStyle`
  (see [Styling](#styling)), and `size=`, `align=` (`"left"`, `"center"`,
  `"right"`) and `anchor=` (`"top"`, `"middle"`, `"bottom"`) to override it.
- A `TableSlot(name, ...)` takes a table's data under its name, as the
  "table" template's `table` does (see [Tables](#tables)).
- To place a region outside the content area (a footer in the template's
  bottom band, a logo, a tag beside the title), give it `area="slide"`: its
  fractions are then of the whole slide, from the top left corner. It goes
  exactly there, with no gap, and stays put when a title or takeaway is added
  or removed later.

```python
chart_footer = SlideTemplate("chart_footer", [
    ImageSlot("chart", 0, 0, 1, 0.88),
    TextBox("caption", 0, 0.88, 1, 0.12, style="caption"),     # bottom of the content area
    TextBox("footer", 0.15, 0.925, 0.5, 0.06, style="caption", align="left",
            anchor="middle", area="slide"),                    # in the bottom band
    ImageSlot("logo", 0.93, 0.915, 0.05, 0.08, area="slide"),  # bottom right corner
])
```
- With a PowerPoint template, regions are placed inside the layout's content area.
- `Deck(slide_templates=[three_up, ...])` registers templates when making the deck, and
  `deck.add_slide(three_up, ...)` uses one without registering it.

### Slide templates copied from a slide

Already have a slide you like? `SlideTemplate.from_slide` turns it into a template,
so you can make more slides that look just like it, with your own
pictures and text:

```python
from unideck import Deck, SlideTemplate

template = SlideTemplate.from_slide("last_review.pptx", 2)   # slides count from 0
template.regions        # (ImageSlot(name='image', ...), TextBox(name='text', ...))

deck = Deck("results.pptx", slide_templates=[template])
deck.add_slide(template.name, title="EGT", image=fig, text="""
    - Peak 718 °C
    - Engine C runs hottest
""")
```

- **What's kept:** each new slide gets the original's background and its
  fixed shapes (lines, bands, logos, labels, tables), including those
  from its layout and slide master. They sit at the same places on the
  slide, scaled if the deck's slides are a different size. Theme colors,
  theme fonts and inherited placeholder styles are written out, so the
  slide looks the same in any deck, with or without a template.
- **What becomes options:**
  - each picture (or picture placeholder) becomes an image slot:
    `image`, `image_2`, ...
  - each shape holding text (or an empty text placeholder) becomes a
    text option: `text`, `text_2`, ...

  Both are numbered in reading order: top to bottom, then left to right.
  The title placeholder becomes `title` and a subtitle placeholder
  `subtitle`. Text keeps the original's font, size, color, alignment and
  bullets, and takes spans, Markdown and lists as usual. Images are fitted
  to the original picture's area and take its outline, shape and effects.
- **Every option may be left out.** An image leaves an empty slot
  (`slide.set_image` fills it later), and text left out leaves no shape
  at all.
- `template.name` defaults to the file name and slide number
  (`"last_review_2"`); pass `name=` to choose one. The source can also be
  a file object, a python-pptx `Presentation` or a `Deck`.
- Charts, video and embedded objects can't be copied. They're left out
  with a warning. Pictures and text inside a group stay as they are.

`names=` changes what a shape becomes, by the shape names in PowerPoint's
selection pane (Home ▸ Arrange ▸ Selection Pane):

```python
template = SlideTemplate.from_slide("last_review.pptx", 2, name="egt", names={
    "TextBox 4": "summary",      # the option is called summary
    "Picture 7": None,           # keep this picture (a logo, say) as it is
    "Rectangle 9": "badge",      # a shape without text, to put text in
})
deck.add_slide_template(template)
deck.add_slide("egt", title="EGT", image=fig, summary="Stable", badge="New")
deck.help("egt")                 # lists the options and where they are
```

Section 16 of [`examples/Unideck_Tutorial.ipynb`](examples/Unideck_Tutorial.ipynb)
walks through all of this with a worked example.

### Changing a slide later

Each slide remembers its image slots, so you can swap a picture or fill a
slot you left empty. `slide.set_image` takes the slide template's image
options by name:

```python
slide = deck.add_slide("two_images", left_image=fig_a, title="Before / after")  # right slot empty
...
slide.set_image(right_image=fig_b)      # fill it
deck.slides[3].set_image(image=new_fig) # replace the picture on slide 4
slide.set_image(left_image=None)        # empty a slot again (or slide.clear_image("left_image"))
```

Leave out an image (or pass `None`) to leave its slot empty. A
replacement is scaled to fit the slot just like the original. `slide.pictures`
gives the picture of each image option, by name (None where empty).

Text works the same way. `slide.set_text` takes the slide template's text options
by name, and the new text is styled as the old was:

```python
slide = deck.add_slide("image", image=fig, title="EGT", takeaway="Engine A peaks at 718 °C")
slide.set_text(title="EGT, batch 7", takeaway="Engine A, **after** the fix")
slide.set_text(takeaway=None)           # remove it
slide.set_text(notes="Mention the sensor swap")
```

Everything on a slide can be filled in or replaced at any time, so a slide
can start out empty and get its contents later:

```python
slide = deck.add_slide("image")
slide.set_text(title="EGT", takeaway="Engine A peaks at 718 °C")
slide.set_image(image=fig)

slide = deck.add_slide("table")
slide.set_text(title="Peak EGT")
slide.set_table(table=df)
```

A text box of your own can go anywhere on one slide, in inches from its top
left corner, and becomes one of the slide's text options:

```python
slide.add_text_box("source", 8.8, 6.95, 4.2, 0.4, "Limit: spec sheet rev. B",
                   font_size=12, font_color="6B7280", italic=True, align="right",
                   fill_color="FEF3C7", fill_transparency=0.3,
                   border_color="D97706", border_width=1, border_linestyle="dash")
slide.set_text(source="Limit: spec sheet rev. C")     # change it like any other text
slide.text_boxes["source"].bold = True                # and format it further
slide.add_text_box("later", 1, 6, 4, 0.5)             # or add it empty, for set_text to fill
```

`add_text_box(name, left, top, width, height, text=None, **formatting)`
starts the text in the theme's body look and takes every `TextBoxShape`
formatting attribute but the position as a keyword (`font`, `font_size`,
`font_color`, `bold`, `italic`, `underline`, `align`, `anchor`,
`line_spacing`, `space_before`, `space_after`, `margin` and its sides,
`fill_color`, `fill_transparency`, `border_color`, `border_width`,
`border_linestyle`; see the table below). The formatting is kept when
`set_text` writes new text. The text is checked for overflow, and the box's
`TextBoxShape` is returned. It works on slides kept by
`Deck.from_presentation` too. For the same box on many slides, give their
template a `TextBox` region with `area="slide"` instead.

Adding or removing a title or takeaway moves the rest of the slide, to where
it would be had the slide been made that way. Boxes added with `add_text_box` stay put. What you moved yourself through
`slide.text_boxes` or `slide.images` stays where you put it. With a PowerPoint
template, a title or subtitle needs a placeholder for it on the slide's layout.

To fill slides in by hand in PowerPoint instead, ask for placeholders in what's
left empty, for a whole deck or one slide:

```python
deck = Deck(placeholders=True)
slide = deck.add_slide("image", title="EGT")   # the picture and takeaway get placeholders
deck.add_slide("text", placeholders=False)     # not this one
```

They're PowerPoint's own: "Click to add text", or picture or table icons, while
editing, and nothing in a slide show, a PDF or `slide.show()`. Text typed into one
takes the element's look. `set_text`, `set_image` and `set_table` fill them too.
Room is kept for every title and takeaway, so a slide looks as if they were there.
An empty takeaway placeholder has no fill or border; they come with its text.

`slide.pptx` is the underlying python-pptx slide, and other attributes
(`slide.shapes`, `slide.notes_slide`, ...) are passed through to it, so you
can adjust anything further.

### Formatting text boxes and pictures

`slide.text_boxes` gives the slide's text options as `TextBoxShape`
objects, by the template's option names, and `slide.images` its image
slots as `ImageShape` objects, by their option names too. This works for every
template: built-in, your own, and those copied from a slide. Their
attributes read the formatting on the slide, and setting one changes it:

```python
slide = deck.add_slide("image_text", image=fig, title="EGT", text="- Peak 718 °C")

tb = slide.text_boxes["text"]
tb.font = "Arial"
tb.font_size = 20
tb.border_linestyle = "dash"
tb.border_color = "DC2626"
tb.margin = 0.2              # inches of padding inside the border
tb.line_spacing = 1.15

img = slide.images["image"]
img.fit = "cover"            # fill the slot, cropping the overflow
img.crop_left = 0.5          # show only the right half of the image
img.width = 7                # inches: resize the slot, and refit the picture
img.border_width = 1.5
img.alt_text = "EGT of engines A to C over the 120 s run"

tb            # TextBoxShape('text', font='Arial', font_size=20, ..., border_linestyle='dash')
tb.formatting # every attribute as a dict
```

| Attribute | `TextBoxShape` | `ImageShape` | Values |
| --- | --- | --- | --- |
| `font`, `font_size`, `font_color` | ✓ | | typeface name, points, hex |
| `bold`, `italic`, `underline` | ✓ | | `True` / `False` |
| `align`, `anchor` | ✓ | | `"left"`, `"center"`, `"right"` / `"top"`, `"middle"`, `"bottom"` |
| `line_spacing` | ✓ | | a multiple of single spacing, e.g. `1.15` |
| `space_before`, `space_after` | ✓ | | points, around every paragraph |
| `margin`, `margin_left`, `margin_top`, `margin_right`, `margin_bottom` | ✓ | | inches between the box's edge and its text |
| `fill_color` | ✓ | | hex; `None` for no fill |
| `fill_transparency` | ✓ | | `0` (opaque) to `1` (invisible); needs a fill |
| `transparency` | | ✓ | `0` (opaque, default) to `1` (invisible) |
| `fit` | | ✓ | `"contain"` (default), `"cover"`, `"stretch"` |
| `crop_left`, `crop_top`, `crop_right`, `crop_bottom` | | ✓ | fraction of the image cut off that side, `0` to under `1` |
| `left`, `top`, `width`, `height` | ✓ | ✓ | inches; for images, the slot's |
| `alt_text` | | ✓ | a description for screen readers |
| `border_color`, `border_width`, `border_linestyle` | ✓ | ✓ | hex, points, `"solid"`, `"dot"`, `"square_dot"`, `"dash"`, `"dash_dot"`, `"long_dash"`, `"long_dash_dot"`, `"long_dash_dot_dot"`; `None` for no border |

- The font attributes apply to all of the box's text, Spans and
  sub-bullets included. Reading one gives `None` where the text doesn't set
  it or its parts differ.
- A border given only a style or a color is 1 pt wide, and one given only a
  width or a style is in the theme's text color.
- Margins left unset are PowerPoint's: 0.1 in left and right, 0.05 in at
  the top and bottom. Space before a box's first paragraph doesn't show.
- `fit` belongs to the slot: `"contain"` scales the picture to fit
  inside, `"cover"` fills the slot and crops what's over evenly from both
  sides (the whole image stays in the file, for PowerPoint's Crop tool),
  and `"stretch"` fills it, distorted.
- An image's `left`, `top`, `width` and `height` are its slot's. Setting
  them moves or resizes the slot and fits the picture to it again, so it
  isn't distorted; `img.shape.width` is the picture's own width. A text
  box's move and resize the box, and the text wraps to it.
- The crop is cut first and the rest is fitted, so cropping in on part of
  a plot lets `"contain"` make that part bigger. Like `fit`, it belongs to
  the slot. The whole image stays in the file.
- Position and size aren't in `formatting` or the printed form.
- `fill_transparency` makes a text box's fill see-through, not its text.
  It needs a fill, so set `fill_color` first. A new `fill_color` keeps the
  transparency, and `fill_color = None` removes both. An image's
  `transparency` belongs to the slot, like its border.
- `alt_text` belongs to the picture, so a new one doesn't inherit it:
  pass `slide.set_image(image=fig, alt_text="...")`, or a dict by option
  name for several images at once. Pictures have none
  unless you give one.
- What you set is kept. `slide.set_text` writes new text in the same
  formatting and place, and `slide.set_image` gives a new picture the same
  place, fit, crop and border. An empty slot or a caption with no text yet takes what's set on
  it when it's filled. The takeaway box of a `"two_images"` slide is
  `slide.text_boxes["takeaway"]`; its fill (the theme's `takeaway_fill`)
  and border (`accent_color`, 0.75 pt) change like any other box's.
- `tb.shape` and `img.shape` are the python-pptx shapes, for anything else.

Slides kept by `Deck.from_presentation` have them too. Their text boxes
are the shapes holding text and the text placeholders, named as
`SlideTemplate.from_slide` would name them: `"title"`, `"subtitle"`,
then `"text"`, `"text_2"`, ... top to bottom, then left to right. Their
images are the pictures, named `"image"`, `"image_2"`, ... in the same order:

```python
deck = Deck.from_presentation(Presentation("review.pptx"))
slide = deck.slides[2]
list(slide.text_boxes)                      # ['title', 'text']
slide.text_boxes["title"].font_color = "DC2626"
slide.images["image"].border_width = 2
slide.text_boxes["text"].shape.name         # 'TextBox 4', as in PowerPoint's selection pane
```

Shapes inside a group, hidden shapes and shapes without text are left out.
These slides have no image slots, so their pictures' `fit` is `None` and
can't be set. Their `left`, `top`, `width` and `height` are the picture's
own (changing `width` alone stretches it), and cropping moves the
picture's edges in, at the same scale, as PowerPoint's Crop tool does.

### Previewing slides in Jupyter

In a notebook, a cell that ends with a slide shows a picture of it, so you
see each slide as you build it:

```python
deck.add_slide("image_text", image=fig, title="EGT", text="""
    - Peak EGT 718 °C
    - Engine C runs hottest
""")
# -> the slide is drawn below the cell
```

You can also ask for previews directly:

```python
deck.slides[3].show()        # one slide
deck.show()                  # every slide, tiled 3 across
deck.show([0, -1], columns=2)
images = deck.render()       # PIL images, e.g. to save or compare
```

Previews work with nothing extra installed, and are exact if you have
[LibreOffice](https://www.libreoffice.org). There are two renderers:

| `engine=` | How | Accuracy | Speed |
| --- | --- | --- | --- |
| `"libreoffice"` | LibreOffice draws the slide | exact | ~1 s per call |
| `"builtin"` | unideck draws it with Pillow | close; prints an "approximate preview" note | ~0.05 s per slide |

The default, `"auto"`, uses LibreOffice when it's installed and the
built-in renderer otherwise. Choose per call (`deck.show(engine="builtin")`)
or for the whole deck (`Deck(..., render_engine="builtin")`, or set
`deck.render_engine`).

The built-in renderer covers everything unideck puts on slides and the
common parts of templates: backgrounds (solid, gradient, picture), the
logos and shapes on slide masters and layouts, placeholder positions and
inherited text styles, theme colors and fonts. Tables are drawn cell by
cell, merged cells included. Of PowerPoint's table styles it draws
python-pptx's default ("Medium Style 2 - Accent 1"), and gives tables in
other styles a light grid. Charts appear as labeled boxes, and rotation and
effects such as shadows are skipped.

unideck looks for LibreOffice's `soffice` on the PATH and in the usual
install locations; set `UNIDECK_SOFFICE` to point at it otherwise. With
either renderer, fonts missing from your computer are substituted, so text
can look slightly different from PowerPoint. Install the
`fonts-crosextra-carlito` package on Linux for a close match to Calibri.

### Batches

`add_image_pairs(images, titles=None, takeaways=None)` takes any iterable,
including a generator, and places two images per slide (an odd last image
gets its own slide). `titles` and `takeaways` are one per slide.
Combined with `close_figures=True`, plots can be generated, placed and freed
one at a time.

### Sections

`deck.add_section(name)` starts a native PowerPoint section: a named group
of slides that shows as a heading in the thumbnail pane and slide sorter,
where it can be collapsed, moved or printed as a block. Every slide added
after it joins it, until the next `add_section`:

```python
deck.add_slide("title", title="Engine review")   # goes in "Default Section", as PowerPoint names it
deck.add_section("Results")
deck.add_slide("image", image=fig, title="EGT")
deck.add_section("Appendix")
deck.add_slide("table", table=df, title="Raw data")

deck.sections                        # [Section('Default Section', 1 slide), Section('Results', 1 slide), ...]
deck.sections[1].name = "Main results"   # rename
deck.sections[1].slides              # its Slide objects
```

- `start=` (a `Slide` or slide index) starts the section at a slide already
  in the deck instead, splitting the section that slide was in.
- `Deck.from_presentation` keeps the presentation's sections and adds to the
  last one. A template's sections are dropped along with its slides.
- A section with no slides stays in the file as an empty heading.

### Moving slides and sections

```python
deck.move_slide(chart, 1)                     # a Slide or slide index, to its new index
deck.move_slide(-1, 0, section="Appendix")    # into a section, at an index within it
deck.move_section("Appendix", 0)              # a section and all its slides, as a block
```

- `move_slide(slide, to=None)`: `to` is the slide's index once moved, with
  negative numbers counting from the end and None meaning last. The slide
  joins the section it lands in: the section of the slide now after it, or,
  if it's moved to the very end, the section of the slide before it.
- `move_slide(slide, to=None, section=...)` moves the slide into that section
  (a `Section` or its name), with `to` counting within the section. Use this
  to fill an empty section, or to place a slide at the end of one section
  rather than the start of the next.
- `move_section(section, to)`: `to` is the section's new index among the sections.
- New slides still join the last section in the list after a move.
- Slides reordered through python-pptx directly are picked up too: `deck.slides`
  follows the new order, and a slide moved into another section's slides
  joins that section, so every section stays one unbroken run of slides.

These are PowerPoint's own sections, not slides. For a divider slide, use a
`"title"` slide or a layout made from the Template Designer's "Section
Header" preset.

## Tables

A table slide takes its data as `table`, and a `TableSlot` region of your
own templates under its name:

```python
from unideck import Deck, ImageSlot, SlideTemplate, Table, TableSlot

deck.add_slide("table", title="Peak EGT", table=df)

plot_and_table = SlideTemplate("plot_and_table", [
    ImageSlot("plot", 0, 0, 0.6, 1),
    TableSlot("stats", 0.6, 0, 0.4, 1),
])
deck.add_slide(plot_and_table, plot=fig, stats=Table(df, number_format=".1f"))
```

The data can be any of these, or a `Table` holding one:

- a pandas `DataFrame` (its column names are the header) or `Series`
- a dict of columns: `{"Engine": ["A", "B"], "Peak (°C)": [684, 695]}`
- a list of rows: `[["Engine", "Peak (°C)"], ["A", 684], ["B", 695]]`, the
  first being the header
- a list of dicts, one per row
- a 2-D numpy array (no header)

`Table(data, header=None, index=None, number_format=None)` says how to
read it:

- `header=False` leaves the column names out, and `True` makes an array's
  first row the header.
- `index=` decides whether a DataFrame's index is the first column. By
  default it is unless it's the plain 0, 1, 2, ... index.
- `number_format` is a format spec (`".1f"`, `",d"`, `".1%"`), a function, or
  a dict of either by column name or number. By default whole numbers are
  written in full and others to 6 significant figures.

Cells take text as text boxes do (Markdown, `Span`, `Rich`), columns of
numbers are right-aligned, and missing values (None, NaN, `pd.NA`) leave a
cell blank.

A new table has a header row in the theme's accent color, light gray bands
on every second row, thin lines between rows, `Theme(table_size=14)` text
(or the slide's `font_size`), and columns sized to their contents. It's as
wide as its space and as tall as its rows' text needs. A table too tall for
its space is handled as `Deck(overflow=...)` says: a warning, or smaller
text. The text styles `"table"` and `"table_header"` restyle every table's
text through the theme.

`slide.tables` gives each table as a `TableShape`, whose attributes change
it there and then:

```python
t = slide.tables["table"]
t.header_fill = "1E3A8A"
t.band_color = "EFF6FF"             # None: no bands
t.grid = "all"                      # "horizontal" (default), "all", "outer", "none"
t.grid_color, t.grid_width = "93C5FD", 1
t.font, t.font_size = "Georgia", 12
t.column_widths = [3, 1.5, 1.5]     # inches
t.left, t.top, t.width = 7, 1.6, 5.5

t.column(-1).align = "center"       # rows and columns count from 0; the header is row 0
t.row(2).fill_color = "FEF3C7"
t.cell(3, 1).font_color = "DC2626"
t.body.font_color = "374151"        # t.header, t.body and t.cells pick those cells
```

Rows, columns, cells, `t.header` and `t.body` take `font`, `font_size`,
`font_color`, `bold`, `italic`, `underline`, `align`, `anchor`,
`fill_color` and `margin`. Reading one gives the value the cells share, or
`None`. `t.table` is the python-pptx table, for anything else.

`slide.set_table(table=new_df)` puts new data in the table's place,
formatted as the old one was, as far as the new table has those rows and
columns. `None` removes the table. Tables on slides kept by
`Deck.from_presentation` are in `slide.tables` too, as `"table"`,
`"table_2"`, ... in reading order. Their look may come from a PowerPoint
table style, which the attributes don't read, but setting them works.

## Images

Anything image-like works:

- file paths (`str` or `Path`), raw `bytes`, binary file objects
- matplotlib `Figure`, `Axes`, or the axes array from `plt.subplots`
- anything with `.savefig` (e.g. seaborn `FacetGrid`)
- plotly figures (requires `kaleido`: `pip install -e ".[plotly]"`)
- PIL images
- numpy arrays: `HxW`, `HxWx3`, `HxWx4`; floats in `[0, 1]` are scaled to 0-255
- any object with `_repr_png_`

Images are scaled to fit their slot without distortion and centered. Use
`Deck(dpi=...)` to control figure render resolution (default 200).

## Text

Text boxes, titles, subtitles and takeaways all take a string. Write text of
more than one line as a triple-quoted string, laid out with
[Markdown](#markdown):

```python
deck.add_slide("text", title="Results", text="""
    - Accuracy up 4%
      - mostly on class B
      - no regressions
    - Latency flat
""")
```

Each line is a paragraph of its own, `- ` starts a bullet and indenting it
makes a sub-bullet, and `1. ` starts a numbered item. Indentation shared by
all lines is ignored, so the string can be indented with the code.

An f-string fills in computed values. Lines made in a loop and joined in with
`"\n".join(...)` carry no indentation, so keep that string flush left:

```python
peaks = "\n".join(f"- {name}: {value:.0f} °C" for name, value in peak_egt.items())
deck.add_slide("text", title="Peak EGT", text=f"""
{peaks}
- Engine C runs hottest
""")
```

A list works too: each string is a bullet, and a nested list becomes
sub-bullets (`["Accuracy up 4%", ["mostly on class B", "no regressions"]]`).
Use one when the lines aren't plain strings, such as `Rich` lines with their
own formatting ([below](#formatting-part-of-a-line)).

`Numbered` makes a numbered list in that form. It works anywhere a list of
bullets does:

```python
from unideck import Numbered

deck.add_slide("text", title="Method", text=Numbered([
    "Collect the runs",
    "Clean them", ["drop NaNs", "align timestamps"],   # bullets under step 2
    "Plot",
]))
deck.add_slide("text", text=["Steps:", Numbered(["one", "two"], start=3)])   # numbered under a bullet
```

Numbers are 1., 2., … at the first level, a., b., … one level down and
i., ii., … below that. `start=` sets the first number.

### Text too long for its box

unideck measures text the way its built-in renderer lays it out, with the
fonts installed on your computer. By default it warns
(`TextOverflowWarning`) when text is too tall for its box. With
`Deck(overflow="shrink")`, an overflowing box gets PowerPoint's
"shrink text on overflow" setting, already shrunk by as much as it needs,
down to half size. PowerPoint shows the text at that size, and keeps
shrinking it if you add more. `overflow="ignore"` turns the check off. The
measurement is close but not exact where fonts are substituted, so leave
some room.

A template's own autofit setting comes first: a placeholder set to "shrink
text on overflow" (the Template Designer's **Autofit**, or what it inherits
from the slide master) is shrunk as with `overflow="shrink"`, and one set to
"resize shape to fit text" isn't checked. Either way, you're only warned when
the text doesn't fit even at half size. Set a placeholder to "Do not autofit"
to have its text checked as `overflow` says.

### Formatting part of a line

A `Span` is a piece of text with its own formatting, and `Rich` joins
strings and spans into one line (or one bullet):

```python
from unideck import Rich, Span

deck.add_slide("text", title="EGT", text=[
    Rich("Peak EGT ", Span("718 °C", bold=True, color="DC2626"), " on engine C"),
    Rich("See the ", Span("dashboard", link="https://example.org")),
    Span("Preliminary", italic=True),
])
```

`Span` takes `bold`, `italic`, `underline`, `color` (hex), `size` (points),
`font`, `link` (a URL) and `style` (a named style, see below). Whatever
it leaves out it takes from the text around it. A newline inside a span
breaks the line without starting a new bullet. With a template, spans in
titles and subtitles keep the template's look, with your changes on top.

### Markdown

Every plain string of slide text (titles, subtitles, takeaways, bullets and
text boxes) is read as a small subset of Markdown:

```python
deck.add_slide("text", title="EGT review, *batch 7*", text="""
    Peak EGT **718 °C** on engine C, see [the dashboard](https://example.org)
    - EGT is *stable* across runs
      - engine C runs [hottest]{.hot}
      - `egt_limit` stays at 720
""")
```

| Markdown | Result |
| --- | --- |
| `**bold**`, `__bold__` | bold |
| `*italic*`, `_italic_` | italic (`_` inside words, as in `snake_case`, is left alone) |
| `***both***` | bold italic |
| `` `code` `` | the theme's `"code"` style (Consolas) |
| `[text](https://...)` | a link |
| `[text]{.hot}` | the theme style named `hot` |
| `- `, `* `, `+ ` at the start of a line | a bullet; indent further for sub-bullets |
| `1. ` or `1) ` at the start of a line | a numbered item, counting on from the first one's number |
| `# ` at the start of a line | a bold line |
| `\*` | a literal `*` (works for any punctuation) |

Every other line is a paragraph of its own, and indentation shared by all
lines is ignored. As an item in a list, a string is a bullet at that level,
and its own `- ` bullets go one level below it. Text that only looks like
Markdown, such as `2 * 3 * 4`, `snake_case` or `**unclosed`, stays as written.

Text in a `Span` or `Rich` is always used exactly as written, so wrap text in
a `Span` (or put `\` before the character) to keep a literal `*`.
`Deck(markdown=False)` (or `deck.markdown = False`) takes plain strings as
written too; `md("...")` then reads one string as Markdown.

## PowerPoint templates

```python
deck = Deck("results.pptx", template="company_template.pptx")
```

Slides then use the template's masters and layouts (logos, backgrounds,
title bars, slide size):

- **Title slides** use the first layout with a title and subtitle (e.g.
  "Title Slide"); the text goes into its placeholders.
- **Every other slide** uses the first layout with a title and a large
  content placeholder (e.g. "Title and Content"). Images and text are laid
  out inside that content area.
- Override either choice with `title_layout=` / `content_layout=` (a layout
  name or index).
- Slides already in the template are removed, but they still count: if you
  moved or restyled a placeholder on an example slide (say, a 60pt title
  placed off-center), new slides made from that layout get the same look.
- Placeholders left empty are deleted so no "Click to add text" prompts
  remain.

Text boxes still use the `Theme` colors and sizes, but the default theme
leaves the font to the template.

### Starting from a python-pptx `Presentation`

If you already have a python-pptx `Presentation` open, build on it directly:

```python
from pptx import Presentation

prs = Presentation("review.pptx")
deck = Deck.from_presentation(prs, "review_v2.pptx")
deck.add_slide("image", image=fig, title="New results")   # added after the existing slides
deck.save()
```

`prs` isn't copied: the deck adds its slides to it, and its layouts act as a
template does. Its slides are kept and listed in `deck.slides` (with no
template or image slots; `slide.set_text(notes=...)` still works). Pass
`keep_slides=False` to remove them, as with `template=`. Every other `Deck`
option except `widescreen` is accepted.

To give body text the template's own look (its fonts, sizes, colors,
bullets and spacing), pass `template_text=True`:

```python
deck = Deck("results.pptx", template="company_template.pptx", template_text=True)
deck.add_slide("text", title="Findings", text="""
    - Stable
      - all engines
    - Quiet
""")
```

The text then goes into the layout's content placeholder instead of a new
text box, so PowerPoint treats it as the slide's main content (it shows in
the outline view, for example). This covers the `text` of "text"
and "image_text" slides (on "image_text" the placeholder moves beside the
image) and the first text box in the `"body"` style of your own templates.
`font_size` and a `TextBox`'s `size` and `align` still apply, and spans and
Markdown work as usual. Plain strings stay paragraphs without bullets (unless
their lines start with `- `), and list items take the template's bullets for
their level. These keep the theme's look:

- text given another style (`text_style="callout"`)
- captions and takeaways
- any further text boxes on the slide

## Styling

```python
from unideck import Deck, Theme

theme = Theme(font="Inter", accent_color="DC2626", title_size=28)
deck = Deck(theme=theme, widescreen=False)   # 4:3
```

`Theme(font=None)` uses the slide master's font. See
`src/unideck/theme.py` for all options.

These settings change the titles and the layout of the text boxes unideck draws:

```python
theme = Theme(
    title_font="Georgia",        # None (default) uses font
    title_bold=False,            # default True
    line_spacing=1.2,            # multiple of single spacing (default 1.0)
    paragraph_spacing=0.6,       # space before each paragraph, times the text size (default 0.4)
    bullet_chars=("▸", "▹"),     # one per level, the last reused deeper (default ("•", "–"))
    bullet_indent=0.4,           # inches per level (default 0.3)
    sub_bullet_step=3,           # points smaller per level, down to 8 (default 2)
)
```

`bullet_chars="■"` uses one bullet at every level. With a template, the
spacing and bullet settings apply to the text boxes unideck draws, while titles and
subtitles in the template's placeholders keep the template's look.

### Named text styles

A `TextStyle` sets any of `font`, `size`, `color`, `bold`, `italic`,
`underline` and `align`. Name your styles in the theme and use them by name:

```python
from unideck import TextStyle

theme = Theme(styles={
    "callout": TextStyle(size=26, color="DC2626", bold=True),
    "hot": TextStyle(color="DC2626"),
    "caption": TextStyle(italic=True),                 # restyles every caption
    "title": TextStyle(font="Georgia", align="center"),
})
deck = Deck(theme=theme)

deck.add_slide("text", text="Engine C runs hot", text_style="callout")
deck.add_slide("text", text=Rich("Engine C runs ", Span("hot", style="hot")))   # or "Engine C runs [hot]{.hot}"
TextBox("note", 0, 0.8, 1, 0.2, style="callout")      # in a SlideTemplate
```

The built-in names are `"title"` (slide titles), `"title_slide"`,
`"subtitle"`, `"body"`, `"caption"`, `"takeaway"` and `"code"`. They take their sizes and
colors from the `Theme` fields, and a style you give one of these names
changes only the fields it sets. A style used for a whole text box falls back to
`body_size` and `text_color` for anything it leaves unset. Inside a line,
it keeps the surrounding text's look. `text_style=` and `TextBox(style=)`
also take a `TextStyle` directly. A misspelled style name raises an error
that lists the theme's styles, and no slide is added.
