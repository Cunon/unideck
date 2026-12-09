# Template Designer

A browser-based GUI for designing PowerPoint slide templates, part of unideck (`unideck.designer`).

You place and format placeholders, text boxes, shapes, lines and pictures on a canvas. The
designer then exports a `.pptx` or `.potx` whose **slide layouts** contain those elements.
In PowerPoint, every slide created from one of these layouts (Home ▸ New Slide / Layout)
inherits the placeholders' position, font, bullets, colors, fill and outline.

## Running it

```sh
unideck-designer                 # with unideck installed; opens http://127.0.0.1:8765/
python -m unideck.designer       # the same
./designer.sh                    # from the unideck repo: sets up .venv on first run, then starts it
```

From Python or Jupyter, without blocking the notebook:

```python
import unideck.designer
unideck.designer.launch()        # serves in a background thread and opens a browser tab; returns the URL
unideck.designer.stop()
```

### Windows, without the repository

`designer.bat` (unideck root) is a double-click launcher that doesn't need the repo. It keeps its
own Python environment in `%LOCALAPPDATA%\unideck-designer` and installs unideck from a
`unideck-*.whl` next to it, from `%UNIDECK_SOURCE%`, or from the source folder it sits in.
To hand it out, build the wheel and zip the two together:

```sh
python -m pip wheel --no-deps -w dist .     # dist/unideck-0.1.0-py3-none-any.whl
```

The user needs Python 3.9+ (python.org or `winget install Python.Python.3.12`) and internet on
the first start. Replacing the wheel with a new build reinstalls it on the next start; `--reinstall`
forces it. It accepts the same options as below, plus `designer.bat build my.design.json out.potx`.

Options: `--port 9000`, `--no-browser`, `--quiet`, `--host` (default `127.0.0.1`, local only).
`designer.sh` reuses a designer that's already running, passes options through, honours `PORT=9000`,
and works through a symlink. The server only uses the standard library and python-pptx.

## Starting from an existing PowerPoint

**Open…** (or **＋ ▸ Import from PowerPoint…**) accepts a `.pptx`/`.potx`. A dialog shows thumbnails
of every slide layout in the file. Pick the ones you want and choose either:

- **Start a new template from this file:** the file becomes the base template. Its master, theme,
  fonts and slide size are reused, and the selected layouts open for editing.
- **Add to the current design.**

Imported layouts are **edited in place** on export. The builder compares each element with the
original and rewrites only the fields you changed. Everything else stays exactly as it was (the layout XML is canonically identical),
including gradients, theme-linked colors, per-run formatting and effects. Elements the designer
can't reformat show up hatched as "kept from file":

- groups, freeforms and tables
- charts, SmartArt and media

You can still move, resize, rotate or delete them. With "Keep the file's other layouts" on, imported
layouts keep their original position in the layout list, and new or duplicated layouts are added at
the end. Duplicating an imported layout clones the original. Copying an imported element to another layout copies its original XML.

The canvas previews imported layouts with the file's real master: text styles, background and
master graphics.

## Saved backgrounds

Every background in an imported file goes into the design's **background library**, saved in the
`.design.json`. That includes the slide master, each layout and each slide, and every kind of fill:
solid, picture, gradient, pattern, or a theme background style.

- **Add from a PowerPoint…** (Template tab ▸ Saved backgrounds) adds a file's backgrounds without importing its layouts.
- **Layout ▸ Background ▸ Saved background** (or ⤵ in the list) puts one on any layout, including new ones.
- **Slide master background** puts one on the master.

Each entry keeps the background's XML twice:
- **As in the file:** used when the template is built on that same file, so the background comes out
  identical, theme links included.
- **Self-contained:** used on any other file. A theme background style (`p:bgRef`) is expanded to its
  fill, and theme colors become RGB, so it looks the same everywhere.

Images go in the design's assets. An imported layout rebuilt on a different base also keeps its
background this way.

From Python, `unideck.designer.design` does the same: `add_backgrounds`, `background_id`,
`new_layout(..., background=id)`, `save_design`, `build_design`. Slides already in the file are kept. If you delete a placeholder those slides use,
the export reports it.

## What you can design

| Element | Becomes | Notes |
| --- | --- | --- |
| **Placeholders**: title, center title, subtitle, body, content, picture, table, chart, date, footer, slide number | `p:ph` placeholders on the layout | Filled in on each slide. Their formatting is the default for every slide using the layout. |
| **Text box** | fixed text | Appears on every slide using the layout. |
| **Shape** (28 presets) | fixed auto shape | Optional text, fill, outline, shadow. |
| **Line** | fixed connector | Dash style, width, arrowheads. Drag either end. |
| **Picture** | fixed image | Logos, bands and so on. Crop, outline, alt text. Drop or paste an image onto the slide. |

Formatting options for each element (right panel ▸ **Format**):

- Position, size, rotation, lock
- Font: face, size, color, bold, italic, underline, strikethrough, caps, character spacing
- Paragraph: alignment, line spacing, space before/after
- Bullets: none, character, numbered (7 schemes); bullet color; hanging indent
- Outline levels: press Tab in a text field to indent a line. Body, content and subtitle placeholders
  write all five levels, so indented text on slides keeps the layout's font, color and bullets.
- Text frame: vertical alignment, wrap, autofit (none / shrink / resize shape), text direction, four margins
- Fill: none or solid with transparency
- Outline: none or solid, with color, width and dash style

"Inherit" (an empty value) writes nothing, so the setting comes from the slide master or theme.

Other panels:

- **Layout**: name, background (master, solid color or picture), show/hide master graphics, plus duplicate, reorder and delete.
- **Defaults**: the formatting that new elements of each type start with, e.g. every new text box in 14 pt Georgia. "Set as default" on the Format panel copies the selected element's formatting. "Apply to this layout" / "Apply to all layouts" restyles existing elements.
- **Template**: slide size, file type (`.pptx`/`.potx`), whether to keep the standard layouts, and whether to add a sample slide per layout. Each sample slide shows the placeholders’ prompt text and a yellow “Template: <name>” label in the top right corner; the label is not part of the layout, and `SlideTemplate.from_slide`/`from_layouts` leave it out. You can also pick a **base template** (`.pptx`/`.potx`) whose slide master, theme colors and fonts are reused. Your layouts are added after its existing layouts; untick "Keep…" to drop the ones no slide uses. Slides already in the base file are kept.

Canvas: drag to move, handles to resize, marquee or Shift/Ctrl-click to multi-select. Moves snap
to slide edges and centre and to other elements (hold Alt to disable snapping). There's an optional
grid. Also: align/distribute, z-order, layer list with drag reordering, copy/paste between layouts,
undo/redo, and Ctrl+wheel zoom. Press **?** (or the **?** button) for the list of keyboard shortcuts.

## Saving work

- **Save** (Ctrl+S) writes a `.design.json` file that holds everything, including images and the
  base template. **Save as…** (Ctrl+Shift+S) saves it under a new name. Re-open it with **Open…**
  (Ctrl+O), or drop it on the window. The browser also autosaves to local storage, so a reload or
  a crash picks up where you left off.
- In Chrome and Edge, the first Save asks where to put the file, and later Saves write straight back
  to that file (or to the file you opened). Firefox and Safari can't write to your files: Save
  downloads the design, Save as asks for its name, and the browser chooses the folder (usually
  Downloads).
- Next to the template name, **●** means unsaved changes and **✓** means everything is saved; the
  browser tab shows a • too. **New** and **Open…** offer to save unsaved changes first.
- Build from the command line without the GUI:

  ```sh
  unideck-designer build my.design.json out.potx [--base corp.pptx]
  ```

  or from Python: `unideck.designer.build(design_dict, base_bytes)` (or `build_with_report`, which
  also returns the warnings).

## Using the templates with unideck

Pass the design straight to a deck:

```python
deck = Deck("out.pptx", template="my.design.json")      # or the design dict
slide = deck.add_slide("Two Charts", title="EGT", left_chart=fig1, right_chart=fig2, foot_note="Batch 7")
slide.foot_note.font_size = 12                           # each placeholder is an attribute of the slide too
slide.left_chart.fit = "cover"
```

- **Template names:** every layout becomes a slide template named as the layout. `add_slide` also finds it ignoring
  case, spaces and underscores, so "Two Charts" or "two_charts".
- **Replacing built-ins:** the design's layouts replace unideck's built-in templates ("title", "image",
  "two images", "image text", "text" and "table"), numbered 1, 2, ... in the design's order. Pass
  `Deck(template=..., builtin_templates=True)` to keep the built-ins as 1–6. Then the design's layouts come after them,
  and a layout named as a built-in takes its place and number.
- **Options:** each placeholder becomes the option named as the element. The name is lower-cased, and spaces and other characters become
  underscores: "Left Chart" is `left_chart`, "Subtitle 2" is `subtitle_2`. The title placeholder is
  always `title`.
- **Kinds of option:** picture and chart placeholders take an image, table placeholders a table, and the others take
  text. `deck.help("Two Charts")` lists them.
- **Exported files:** for a `.pptx` exported with sample slides, `SlideTemplate.from_layouts(path)` gives the same
  templates. Register them with `deck.add_slide_template(t, replace=True)`.

[`examples/Template_Designer_Demo.ipynb`](../../../examples/Template_Designer_Demo.ipynb)
builds a unideck `Deck` on an exported template. It covers `Deck(template=..., title_layout=...,
content_layout=..., template_text=True)` for the built-in slide types, and
`SlideTemplate.from_slide(template, i)` to turn every other designed layout into a unideck slide
template, using the sample slides in the export. Sample-slide placeholders carry the designer's
element names, so `from_slide(..., names={"Caption": "caption"})` works with the names you chose.

## Files

- `__init__.py`: `launch()` / `stop()` and the Python API; `cli.py`: the `unideck-designer` command
- `design.py`: create, edit, save and build design files from Python (also what `design_from_file` / the
  background library use)
- `server.py`: local HTTP server (`/api/build`, `/api/import`, static UI)
- `builder.py`: spec → presentation. Creates `SlideLayoutPart`s, writes placeholder formatting to
  `a:lstStyle`/`a:bodyPr`, and handles fixed shapes, images and backgrounds. It edits imported
  layouts in place by diffing each element against the original.
- `reader.py`: presentation → designer elements, the inverse of `builder.py`. Every element keeps
  a pointer (`src`) to the shape it came from.
- `static/schema.json`: one schema of element properties shared by the UI form and the builder
- `static/app.js`, `static/shapes.js`, `static/app.css`, `static/index.html`: the UI

## Limitations

- The canvas preview approximates PowerPoint rendering. Gradients and patterns in backgrounds are
  approximated with CSS, gradients in shapes show as their first color, and text with mixed
  formatting shows the first run's style. Kept elements show as labeled boxes. The
  exported file keeps the real formatting.
- Imports cover slide layouts only. Turning an ordinary slide into a layout isn't supported yet.
- Only the first slide master is edited. Lower outline levels reuse the level-1 settings, with
  smaller sizes and deeper indents; they can't be styled separately.
- Date, footer and slide-number placeholders show on slides only when Header & Footer is turned on
  in PowerPoint. python-pptx does not copy them onto the sample slides.
- Output was checked with python-pptx, the PresentationML XSD and LibreOffice rendering. Open it
  in PowerPoint itself before relying on a template in production.
