"""``unideck.help()`` / ``deck.help()``: a categorized API overview.

Modeled on unichart's ``uc.help()``. Output is ANSI-colored wherever that
renders (a terminal or a Jupyter kernel) and plain when piped; ``NO_COLOR=1``
turns color off, and ``unideck._help.HELP_COLOR = True/False`` forces it.
"""

from __future__ import annotations

import dataclasses
import difflib
import inspect
import os
import re
import sys

HELP_COLOR = None  # None = auto, True/False = forced

_ANSI = {
    "head": "\033[1;33m",  # section headings
    "label": "\033[1m",  # category labels
    "name": "\033[36m",  # method, attribute and parameter names
    "sig": "\033[2m",  # signatures, types, underlines
    "lit": "\033[32m",  # ``literals`` in a docstring
    "off": "\033[0m",
}

_RULE = "=" * 70
_LINE = "-" * 70

# Docstring structure: a heading is a line underlined with dashes, a parameter
# is ``name:`` or ``name : type`` at the left margin, ``...`` marks a literal
# and :meth:`name` a cross-reference. Literals and references lose their
# markup when painted (the color says "code"); plain output keeps it.
_DOC_RULE_RE = re.compile(r"^-{3,}\s*$")
_DOC_PARAM_RE = re.compile(r"^([A-Za-z_*][\w, *]*?)(:| : (.+))$")
_DOC_LITERAL_RE = re.compile(r"``[^`]{1,160}``|:(?:meth|attr|class|func):`~?([^`]+)`")


def _color_on() -> bool:
    if HELP_COLOR is not None:
        return bool(HELP_COLOR)
    if os.environ.get("NO_COLOR") or os.environ.get("TERM") == "dumb":
        return False
    try:
        if sys.stdout.isatty():
            return True
    except Exception:
        pass
    # A Jupyter kernel renders ANSI in stream output even though its stdout
    # is not a tty.
    shell = getattr(sys.modules.get("IPython"), "get_ipython", lambda: None)()
    return type(shell).__name__ == "ZMQInteractiveShell"


def _hc(text: str, key: str) -> str:
    return f"{_ANSI[key]}{text}{_ANSI['off']}" if _color_on() else text


def _literals(text: str, key: str = "lit") -> str:
    """Paint (or, with ``key=None``, just unmark) literals and references."""
    if not _color_on():
        return text

    def paint(m):
        inner = m.group(1) or m.group(0)[2:-2]
        return _hc(inner, key) if key else inner

    return _DOC_LITERAL_RE.sub(paint, text)


def _color_docstring(text: str) -> str:
    if not _color_on():
        return text
    lines = text.split("\n")
    painted, body = [], []

    def flush():
        # Prose is painted a block at a time so a literal that wraps across
        # two lines is still one match.
        if body:
            painted.append(_literals("\n".join(body)))
            body.clear()

    for i, line in enumerate(lines):
        following = lines[i + 1] if i + 1 < len(lines) else ""
        param = _DOC_PARAM_RE.match(line)
        if line.strip() and _DOC_RULE_RE.match(following):
            flush()
            painted.append(_hc(_literals(line, None), "head"))
        elif _DOC_RULE_RE.match(line):
            flush()
            painted.append(_hc(line, "sig"))
        elif param:
            flush()
            name, _, kind = param.groups()
            painted.append(_hc(name, "name") + (f" : {_hc(_literals(kind, None), 'sig')}" if kind else ":"))
        else:
            body.append(line)
    flush()
    return "\n".join(painted)


# ---------------------------------------------------------------- the catalog


def _classes():
    from .deck import Deck, Slide

    return Deck, Slide


# (label, class name, member names). A public Deck or Slide member left out
# of every list still shows, under "Other", so nothing new is silently hidden.
_CATEGORIES = [
    ("From python-pptx", "Deck", ["from_presentation"]),
    ("Slides","Deck", ["add_slide", "move_slide", "add_slide_template", "slide_templates"]),
    ("Batches", "Deck", ["add_image_pairs"]),
    ("Sections", "Deck", ["add_section", "sections", "move_section"]),
    ("Output & preview", "Deck", ["save", "render", "show", "render_template", "show_template", "slides"]),
    ("Slide (returned by add_slide)", "Slide",
     ["set_image", "clear_image", "set_text", "set_table", "add_text_box", "text_boxes", "images", "tables", "slots", "pictures", "slide_template", "help", "render", "show"]),
    ("Info", "Deck", ["help"]),
]


def _slide_templates(deck=None) -> list:
    """``(name, builder)`` for each of ``deck``'s templates, or the built-ins."""
    from .deck import _SLIDE_TEMPLATES

    return list(deck._slide_templates) if deck is not None else list(_SLIDE_TEMPLATES.items())


def _find_template(key, deck=None):
    """``(number or None, name, builder)`` for a template given by number, name
    or SlideTemplate, or None if ``key`` isn't one of ``deck``'s templates."""
    from .templates import SlideTemplate

    templates = _slide_templates(deck)
    for number, (name, build) in enumerate(templates, 1):
        if build is key:
            return number, name, build
    if isinstance(key, SlideTemplate):  # used without being registered
        return None, key.name, key
    if isinstance(key, int) and not isinstance(key, bool) or isinstance(key, str) and key.isdigit():
        if 1 <= int(key) <= len(templates):
            return (int(key), *templates[int(key) - 1])
        return None
    for number, (name, build) in enumerate(templates, 1):
        if name == key:
            return number, name, build
    from .deck import _builder_names
    from .templates import _template_key

    if callable(key) and key in _builder_names:  # a built-in another template replaced
        return None, _builder_names[key], key
    if isinstance(key, str):
        for number, (name, build) in enumerate(templates, 1):  # "two_images" for "Two Images"
            if _template_key(name) == _template_key(key):
                return number, name, build
    return None


def _custom_template_doc(template) -> str:
    """A docstring for a :class:`SlideTemplate`, built from its regions."""
    from .templates import ImageSlot, TableSlot, TextBox

    if template._copy is not None:
        return _copied_template_doc(template)
    lines = [
        f"A template of your own: {len(template.regions)} region(s) placed as fractions of the area below the title",
        f"(left, top, width, height), {template.gap} in apart. Every option may be left out.",
        "",
        "Options",
        "-------",
        "title:",
        "    The slide title.",
    ]
    slot = 0
    for r in template.regions:
        where = f"at ({r.left:.3g}, {r.top:.3g}, {r.width:.3g}, {r.height:.3g})"
        if r.area == "slide":
            where += " of the whole slide"
        if isinstance(r, ImageSlot):
            lines += [f"{r.name}:", f"    Image slot {slot} {where}. None leaves it empty for :meth:`Slide.set_image`."]
            slot += 1
        elif isinstance(r, TableSlot):
            lines += [f"{r.name}:", f"    Table {where}: a Table, DataFrame, dict of columns or list of rows. "
                      "Left out, no table is added; :meth:`Slide.set_table` adds one."]
        else:
            extras = [f"{f} {getattr(r, f)!r}" for f in ("size", "align", "anchor")
                      if getattr(r, f) != getattr(TextBox, f)]
            style = f"{r.style!r} style" + "".join(", " + e for e in extras)
            lines += [f"{r.name}:", f"    Text box {where}, {style}. Left out, :meth:`Slide.set_text` can add it."]
    lines += ["notes:", "    Speaker notes."]
    return "\n".join(lines)


def _copied_template_doc(template) -> str:
    """A docstring for a :class:`SlideTemplate` made by ``SlideTemplate.from_slide``."""
    from .templates import ImageSlot, TableSlot

    path, index = template._origin
    lines = [
        f"Copied from slide {index} of {path}: its background and fixed shapes, with",
        f"{len(template.regions)} option(s) where the original had them, as fractions of the slide",
        "(left, top, width, height). Every option may be left out.",
        "",
        "Options",
        "-------",
    ]
    if template._copy.title:
        lines += ["title:", "    The slide title, styled as on the original."]
    slot = 0
    for r in template.regions:
        where = f"at ({r.left:.3g}, {r.top:.3g}, {r.width:.3g}, {r.height:.3g})"
        if isinstance(r, ImageSlot):
            lines += [f"{r.name}:", f"    Image slot {slot} {where}. None leaves it empty for :meth:`Slide.set_image`."]
            slot += 1
        elif isinstance(r, TableSlot):
            lines += [f"{r.name}:", f"    Table {where}: a Table, DataFrame, dict of columns or list of rows. "
                                    f"Left out, :meth:`Slide.set_table` can add it."]
        else:
            lines += [f"{r.name}:", f"    Text {where}, styled as on the original. Left out, :meth:`Slide.set_text` can add it."]
    lines += ["notes:", "    Speaker notes."]
    return "\n".join(lines)


def _template_help(number, name, build, slide=None) -> None:
    from .deck import _is_image_option
    from .templates import SlideTemplate

    params = list(inspect.signature(build).parameters.values())[1:]
    call = ", ".join(f"{p.name}=" + ("..." if p.default is p.empty else repr(p.default)) for p in params)
    ref = repr(name) if number is None else f"{number} or {name!r}"
    print(_RULE)
    print(f"📖 Slide template {_hc(ref, 'name')}")
    print(_RULE)
    print(_hc(f"deck.add_slide({name!r}, {call})", "sig"))
    print("(... marks a required option)\n" if any(p.default is p.empty for p in params) else "")
    doc = _custom_template_doc(build) if isinstance(build, SlideTemplate) else inspect.getdoc(build)
    print(_color_docstring(doc or "No description available."))
    if slide is None:
        return

    index = next((i for i, s in enumerate(slide._deck._slides) if s is slide), None)
    where = f"deck.slides[{index}]" if index is not None else "not in its deck"
    print("\n" + _hc(f"🛠️  THIS SLIDE  ({where}):", "head"))
    print(_LINE)
    slot = 0
    for p in params:
        if _is_image_option(p):
            filled = slide._pictures[slot] is not None
            value = f"slot {slot}, " + ("filled" if filled else _hc(f"empty: slide.set_image({p.name}=...)", "sig"))
            slot += 1
        elif p.name in slide._options:
            value = repr(slide._options[p.name])
            value = value[:100] + "..." if len(value) > 100 else value
        else:
            value = f"{p.default!r}  " + _hc("(default)", "sig")
        print(f"  • {_hc(p.name, 'name')} = {value}")
    _added_help(slide)


def _added_help(slide) -> None:
    """List the text boxes added to ``slide`` with ``add_text_box``, if any."""
    for name in slide._added:
        value = repr(slide._options[name]) if name in slide._options else "None"
        value = value[:100] + "..." if len(value) > 100 else value
        print(f"  • {_hc(name, 'name')} = {value}  " + _hc("(add_text_box)", "sig"))


def _template_classes() -> dict:
    from .shapes import ImageShape, TextBoxShape
    from .tables import Cells, Table, TableShape
    from .templates import ImageSlot, SlideTemplate, TableSlot, TextBox
    from .markup import md
    from .text import Numbered, Rich, Span
    from .theme import TextStyle

    return {"slidetemplate": SlideTemplate, "imageslot": ImageSlot, "textbox": TextBox,
            "span": Span, "rich": Rich, "textstyle": TextStyle, "md": md, "numbered": Numbered,
            "textboxshape": TextBoxShape, "imageshape": ImageShape, "table": Table, "tableslot": TableSlot,
            "tableshape": TableShape, "cells": Cells}


def _public(cls) -> dict:
    return {
        n: m.__func__ if isinstance(m, classmethod) else m
        for n, m in vars(cls).items()
        if not n.startswith("_") and (inspect.isfunction(m) or isinstance(m, (property, classmethod)))
    }


def _signature(func) -> str:
    """The signature without ``self`` (or ``cls``) or annotations, which are long strings
    under ``from __future__ import annotations`` and drown the defaults."""
    try:
        sig = inspect.signature(func)
    except (TypeError, ValueError):
        return "(...)"
    params = [p.replace(annotation=p.empty) for p in sig.parameters.values()]
    if params and params[0].name in ("self", "cls"):
        params = params[1:]
    return str(sig.replace(parameters=params, return_annotation=sig.empty))


def _first_line(obj) -> str:
    doc = inspect.getdoc(obj)
    return _literals(doc.split("\n")[0]) if doc else "No description available."


def _member_line(owner: str, name: str, member) -> None:
    label = name if owner == "Deck" else f"slide.{name}"
    sig = "" if isinstance(member, property) else _hc(_signature(member), "sig")
    print(f"  • {_hc(label, 'name')}{sig}")
    print(f"      → {_first_line(member)}")


def _theme_lines(theme=None) -> None:
    """The ``Theme`` fields with ``theme``'s values, or the defaults."""
    from .theme import Theme

    for field in dataclasses.fields(Theme):
        if theme is not None:
            value = getattr(theme, field.name)
        else:
            value = field.default if field.default is not dataclasses.MISSING else field.default_factory()
        print(f"  • {_hc(field.name, 'name')} = {value!r}")


# ------------------------------------------------------------------ printing


def show_help(topic=None, deck=None) -> None:
    """Print the overview, or help on one ``topic`` (see :meth:`Deck.help`)."""
    if topic is not None:
        _topic(topic, deck)
        return

    Deck, Slide = _classes()
    owners = {"Deck": Deck, "Slide": Slide}

    print(_RULE)
    print(_hc("📚 unideck HELP", "head"))
    print(_RULE)
    print("\n" + _hc("📋 DESCRIPTION:", "head"))
    print("Build multi-slide PowerPoint decks from plots and text, fast.")
    print("deck.add_slide(template, ...) appends a slide and returns it as a Slide,")
    print("whose pictures can be swapped later. All slides are kept, in order, in")
    print("deck.slides.")

    print("\n" + _hc("🧩 SLIDE TEMPLATES  (deck.add_slide(number or name, ...); deck.help('add_slide')):", "head"))
    print(_LINE)
    for number, (template, build) in enumerate(_slide_templates(deck), 1):
        options = ", ".join(list(inspect.signature(build).parameters)[1:])
        options = options.replace(", notes", "").replace("notes, ", "")
        print(f"  {number:>2}. {_hc(repr(template), 'name')}  {_hc(options, 'sig')}")
    print("  deck.help('image_text') or deck.help(4) explains one template's options, and")
    print("  slide.help() those of a slide already made. deck.show_template('image_text') shows")
    print("  a template with everything it holds filled in and labeled.")
    print("  Make your own with SlideTemplate and deck.add_slide_template(); deck.help('SlideTemplate').")
    print("  SlideTemplate.from_slide('file.pptx', 3) copies one from a slide you already have.")

    print("\n" + _hc("🔍 METHODS  (call deck.help('name') for full details):", "head"))
    print(_LINE)
    shown = {"Deck": set(), "Slide": set()}
    for label, owner, names in _CATEGORIES:
        members = _public(owners[owner])
        print("\n" + _hc(label, "label"))
        for n in names:
            if n in members:
                _member_line(owner, n, members[n])
                shown[owner].add(n)
    leftover = [(o, n) for o, cls in owners.items() for n in sorted(set(_public(cls)) - shown[o])]
    if leftover:
        print("\n" + _hc("Other", "label"))
        for owner, n in leftover:
            _member_line(owner, n, _public(owners[owner])[n])

    print("\n" + _hc("🖼️  IMAGES (anything image-like):", "head"))
    print(_LINE)
    print("  file paths, bytes, file objects · matplotlib Figure / Axes / axes arrays")
    print("  anything with .savefig · plotly figures (needs kaleido) · PIL images")
    print("  numpy arrays (HxW, HxWx3, HxWx4) · objects with _repr_png_")
    print("  None leaves an image slot empty, to fill later with slide.set_image()")

    print("\n" + _hc("📝 TEXT:", "head"))
    print(_LINE)
    print("  a string (newlines start paragraphs), or a list of bullets where a")
    print("  nested list becomes sub-bullets: ['Up 4%', ['mostly class B'], 'Flat']")
    print("  Numbered(['Collect', 'Clean', 'Plot']) numbers a list (1., then a., then i.)")
    print("  Span formats part of a line, Rich joins parts into one line:")
    print("  Rich('Peak ', Span('718 °C', bold=True, color='DC2626'))")
    print("  Named styles (TextStyle) live in Theme(styles=...); deck.help('TextStyle')")
    print("  Plain strings are Markdown: 'Peak **718 °C**, see [docs](https://...)';")
    print("  Deck(markdown=False) takes them as is, md('...') still reads one; deck.help('md')")

    which = "this deck's" if deck is not None else "defaults"
    print("\n" + _hc(f"🎨 THEME, {which}  (Deck(theme=Theme(...)); deck.help('Theme')):", "head"))
    print(_LINE)
    _theme_lines(deck.theme if deck is not None else None)

    if deck is not None:
        print("\n" + _hc("🛠️  THIS DECK:", "head"))
        print(_LINE)
        attrs = {a: v for a, v in vars(deck).items() if not a.startswith("_") and a != "theme"}
        attrs["prs"] = "the python-pptx Presentation"
        attrs["slides"] = f"{len(deck.slides)} slide(s)"
        attrs["template"] = deck._templated
        for name in sorted(attrs):
            s = str(attrs[name])
            s = s[:100] + "..." if len(s) > 100 else s
            print(f"  • {_hc(name, 'name')} = {s}")

    print("\n" + _hc("💡 QUICK START:", "head"))
    print(_LINE)
    print("1. Make a deck:     deck = Deck('results.pptx', template='brand.pptx')")
    print("2. Title slide:     deck.add_slide('title', title='Results', subtitle='Batch 7')")
    print("3. Plot + notes:    deck.add_slide('image_text', image=fig, text=['Peak 718 °C'])")
    print("4. Many plots:      deck.add_image_pairs(figures, titles=pair_titles)")
    print("5. Preview:         deck.show()   ·   deck.slides[2].show()")
    print("6. Save:            deck.save()   (or use `with Deck(...) as deck:`)")
    print("7. Method details:  deck.help('add_slide')")
    print("\n" + _RULE)


def _topic(key, deck=None) -> None:
    Deck, Slide = _classes()
    owners = {"Deck": Deck, "Slide": Slide}

    if isinstance(key, Slide):
        if key._template is None:
            print("This slide wasn't made with add_slide, so its template isn't known.")
            if key._added:
                print("\n" + _hc("Text boxes added with add_text_box:", "head"))
                _added_help(key)
            return
        _template_help(*_find_template(key._template, key._deck)[:2], key._template, slide=key)
        return
    template = _find_template(key.strip() if isinstance(key, str) else key, deck)
    if template is not None:
        _template_help(*template)
        return

    key = str(key).strip()
    lowered = key.lower()

    # "Deck.render", "slide.set_image", or a bare member name.
    owner, _, name = key.rpartition(".")
    if owner.lower() in ("deck", "slide"):
        candidates = [owner.capitalize()]
    else:
        owner, name = "", key
        candidates = ["Deck", "Slide"]
    for o in candidates:
        member = _public(owners[o]).get(name)
        if member is None:
            continue
        label = name if o == "Deck" else f"slide.{name}"
        sig = "" if isinstance(member, property) else _hc(_signature(member), "sig")
        print(_RULE)
        print(f"📖 {_hc(label, 'name')}{sig}")
        print(_RULE)
        print(_color_docstring(inspect.getdoc(member) or "No description available."))
        other = "Slide" if o == "Deck" else "Deck"
        if not owner and name in _public(owners[other]):
            print("\n" + _hc(f"See also {other}.{name}: deck.help('{other}.{name}')", "sig"))
        return

    if lowered in ("deck", "slide"):
        cls = owners[lowered.capitalize()]
        print(_RULE)
        # Slides come from add_slide, so only Deck's constructor is shown.
        sig = _hc(_signature(cls.__init__), "sig") if cls is Deck else ""
        print(f"📖 {_hc(cls.__name__, 'name')}{sig}")
        print(_RULE)
        print(_color_docstring(inspect.getdoc(cls)))
        return

    if lowered in _template_classes():
        cls = _template_classes()[lowered]
        print(_RULE)
        print(f"📖 {_hc(cls.__name__, 'name')}{_hc(_signature(cls), 'sig')}")
        print(_RULE)
        print(_color_docstring(inspect.getdoc(cls)))
        return

    if lowered == "theme":
        from .theme import Theme

        print(_RULE)
        print(f"📖 {_hc('Theme', 'name')}")
        print(_RULE)
        print(_color_docstring(inspect.getdoc(Theme)) + "\n")
        _theme_lines()
        return

    for label, o, names in _CATEGORIES:
        if lowered == label.lower() or lowered == label.split(" (")[0].lower():
            print("📂 " + _hc(label, "head"))
            print(_LINE)
            members = _public(owners[o])
            for n in names:
                if n in members:
                    _member_line(o, n, members[n])
            return

    known = ["Deck", "Slide", "Theme", "SlideTemplate", "ImageSlot", "TextBox", "Span", "Rich", "TextStyle", "md",
             "Numbered", "TextBoxShape", "ImageShape", "Table", "TableSlot", "TableShape", "Cells"] + [label for label, _, _ in _CATEGORIES]
    known += [name for name, _ in _slide_templates(deck)]
    known += [n for cls in owners.values() for n in _public(cls)]
    if key.isdigit():
        templates = ", ".join(f"{i} {name!r}" for i, (name, _) in enumerate(_slide_templates(deck), 1))
        print(f"No slide template {key}; the templates are {templates}.")
        return
    close = difflib.get_close_matches(key, known, n=5)
    print(f"No method or topic named {key!r}.")
    print("Did you mean: " + ", ".join(close) + " ?" if close else "Call deck.help() for the full list.")
