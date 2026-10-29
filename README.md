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

## Slide types

Every slide is made with `deck.add_slide(template, **options)`. `template` picks the
layout, by number or by name, and the options (all passed by keyword) fill it in:

| # | `template` | Options | Layout |
| --- | --- | --- | --- |
| 1 | `"title"` | `title`, `subtitle=None` | Centered title, accent rule, subtitle |
| 2 | `"image"` | `image=None`, `title=None`, `caption=None` | One image filling the slide, optional caption |
| 3 | `"two_images"` | `left=None`, `right=None`, `title=None`, `captions=None` | Two images side by side, optional caption under each |
| 4 | `"image_text"` | `image=None`, `text`, `title=None`, `text_side="right"`, `image_fraction=0.62`, `font_size=None`, `text_style="body"` | One large image with a text box beside it |
| 5 | `"text"` | `text`, `title=None`, `font_size=None`, `text_style="body"` | Title over full-width text or bullets |

```python
deck.add_slide("title", title="Results", subtitle="Batch 7")
deck.add_slide("image", image=fig, title="EGT", caption="Engine A")
deck.add_slide("two_images", left=hist, right=box, captions=["Histogram", "Box plot"])
deck.add_slide(5, title="Takeaways", text="""
    - Stable
    - Quiet
""")   # 5 is "text"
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

Describe a layout as named regions, each an `ImageSlot` or a `TextBox`
placed as fractions (0 to 1) of the area below the title, then register it
with `deck.add_slide_template`. It gets the next number, starting at 6:

```python
from unideck import Deck, ImageSlot, SlideTemplate, TextBox

three_up = SlideTemplate("three_up", [
    ImageSlot("a", left=0,   top=0, width=1/3, height=0.85),
    ImageSlot("b", left=1/3, top=0, width=1/3, height=0.85),
    ImageSlot("c", left=2/3, top=0, width=1/3, height=0.85),
    TextBox("note", left=0, top=0.85, width=1, height=0.15, style="caption"),
])

deck = Deck("results.pptx")
deck.add_slide_template(three_up)             # -> 6
deck.add_slide(6, a=fig1, b=fig2, c=fig3, title="Three engines", note="Same scale")
deck.add_slide("three_up", a=fig4, title="Just one so far")   # b and c left empty
```

- Region names become the slide's options, alongside `title` and `notes`.
  All are optional: a missing image leaves an empty slot (fill it later with
  `slide.set_image(fig, slot)`, slots numbered in the order listed) and a
  missing text leaves no text box.
- Neighboring regions are 0.3 in apart, regions at the edge of the area stay
  flush with it, and equal fractions give equal-sized regions. Change the
  spacing with `SlideTemplate(..., gap=0.1)` (inches) to pack a grid tighter, or
  `gap=0` to place regions exactly where their fractions say.
- `TextBox` takes `style="body"` (default), `"caption"` (smaller, muted,
  centered), a style of your own from `Theme(styles=...)` or a `TextStyle`
  (see [Styling](#styling)), and `size=`, `align=` (`"left"`, `"center"`,
  `"right"`) and `anchor=` (`"top"`, `"middle"`, `"bottom"`) to override it.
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

Each slide remembers its image slots (numbered left to right from 0), so you
can swap a picture or fill a slot you left empty:

```python
slide = deck.add_slide("two_images", left=fig_a, title="Before / after")  # right slot empty
...
slide.set_image(fig_b, slot=1)          # fill it
deck.slides[3].set_image(new_fig)       # replace the picture on slide 4
slide.clear_image(0)                    # empty a slot again
```

Leave out an image (or pass `None`) to leave its slot empty. A
replacement is scaled to fit the slot just like the original. `slide.pictures`
lists the picture in each slot (None where empty).

Text works the same way. `slide.set_text` takes the slide template's text options
by name, and the new text is styled as the old was:

```python
slide = deck.add_slide("image", image=fig, title="EGT", caption="Engine A")
slide.set_text(title="EGT, batch 7", caption="Engine A, **after** the fix")
slide.set_text(caption=None)            # remove it
slide.set_text(notes="Mention the sensor swap")
```

You can add text a slide was made without wherever the slide has room
for it:

- the `text` of "text" and "image_text" slides
- your own templates' text boxes
- a title slide's subtitle (without a template)
- the captions of a slide made with any caption

A title or caption that was left out can't be added later, because the
layout gave its space to the picture.

`slide.pptx` is the underlying python-pptx slide, and other attributes
(`slide.shapes`, `slide.notes_slide`, ...) are passed through to it, so you
can adjust anything further.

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
inherited text styles, theme colors and fonts. Charts and tables appear as
labeled boxes, and rotation and effects such as shadows are skipped.

unideck looks for LibreOffice's `soffice` on the PATH and in the usual
install locations; set `UNIDECK_SOFFICE` to point at it otherwise. With
either renderer, fonts missing from your computer are substituted, so text
can look slightly different from PowerPoint. Install the
`fonts-crosextra-carlito` package on Linux for a close match to Calibri.

### Batches

`add_image_pairs(images, titles=None, captions=None)` takes any iterable,
including a generator, and places two images per slide (an odd last image
gets its own slide). `titles` is one per slide, `captions` one per image.
Combined with `close_figures=True`, plots can be generated, placed and freed
one at a time.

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

Text boxes, titles, subtitles and captions all take a string. Write text of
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

Every plain string of slide text (titles, subtitles, captions, bullets and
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
- captions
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
`"subtitle"`, `"body"`, `"caption"` and `"code"`. They take their sizes and
colors from the `Theme` fields, and a style you give one of these names
changes only the fields it sets. A style used for a whole text box falls back to
`body_size` and `text_color` for anything it leaves unset. Inside a line,
it keeps the surrounding text's look. `text_style=` and `TextBox(style=)`
also take a `TextStyle` directly. A misspelled style name raises an error
that lists the theme's styles, and no slide is added.
