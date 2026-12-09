"""Create, edit, save and build Template Designer designs (``.design.json``) from Python.

A design is the dict the browser GUI saves. These helpers do what the GUI's buttons do, so a
design made here opens in the designer (**Open…**) and one saved there can be changed here::

    from unideck.designer import design as td

    d = td.design_from_file(Path("client.pptx").read_bytes(), "client.pptx")   # like Open… ▸ Start a new template
    td.add_backgrounds(d, Path("other.pptx").read_bytes(), "other.pptx")        # save another file's backgrounds
    d["layouts"].append(td.new_layout("Agenda", background=td.background_id(d, "Title Slide")))
    td.save_design(d, "client.design.json")
    td.build_design(d, "client-template.pptx")

**Saved backgrounds.** ``design["backgrounds"]`` is a library of backgrounds taken from imported
files, keyed by id. Each entry keeps the background's XML and the images it uses (in
``design["assets"]``), so gradients, patterns, pictures and theme background styles travel with the
JSON file. A layout uses one with ``"bg.type": "library", "bg.library": <id>``; ``design["masterBackground"]``
puts one on the slide master.
"""

from __future__ import annotations

import base64
import copy
import io
import json
import uuid
import warnings
from pathlib import Path
from typing import Any, Iterable

from .builder import build_with_report, decode_data_url, import_template, load_schema

APP_ID = "pptx-template-designer"  # the GUI checks this when opening a design file
PPTX_TYPES = {
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".potx": "application/vnd.openxmlformats-officedocument.presentationml.template",
}

__all__ = ["add_backgrounds", "background_id", "build_design", "deck_template", "design_from_file",
           "list_backgrounds", "load_design", "new_design", "new_layout", "referenced_assets", "save_design"]


def _uid(prefix: str = "") -> str:
    return prefix + uuid.uuid4().hex[:10]


def _preset(width: float, height: float) -> str:
    for preset, _label, w, h in load_schema()["slideSizes"]:
        if w and h and abs(w - width) < 0.01 and abs(h - height) < 0.01:
            return preset
    return "custom"


def new_design(name: str = "My Template", width: float = 13.333, height: float = 7.5) -> dict[str, Any]:
    """An empty design, like the designer's **New**."""
    return {"app": APP_ID, "version": 1, "name": name,
            "slide": {"preset": _preset(width, height), "width": width, "height": height},
            "output": {"format": "pptx", "keepBuiltin": False, "samples": True},
            "defaults": {}, "layouts": [], "base": None, "assets": {}, "backgrounds": {}, "masterBackground": ""}


def new_layout(name: str, elements: Iterable[dict[str, Any]] = (), background: str | None = None,
               **fields: Any) -> dict[str, Any]:
    """A layout with every layout field at its default. ``background`` is a saved background's id."""
    lay: dict[str, Any] = {"id": _uid("L"), "name": name}
    for f in load_schema()["layoutFields"]:
        lay.setdefault(f["key"], copy.deepcopy(f["default"]))
    lay["name"] = name
    if background:
        lay["bg.type"], lay["bg.library"] = "library", background
    lay.update(fields)
    lay["elements"] = [{"id": _uid(), **e} for e in elements]
    return lay


def _file_data_url(data: bytes, filename: str) -> str:
    ct = PPTX_TYPES.get(Path(filename).suffix.lower(), PPTX_TYPES[".pptx"])
    return f"data:{ct};base64," + base64.b64encode(data).decode()


def _merge_backgrounds(design: dict[str, Any], info: dict[str, Any], filename: str) -> dict[str, str]:
    library = design.setdefault("backgrounds", {})
    assets = design.setdefault("assets", {})
    added = {}
    for bid, entry in (info.get("backgrounds") or {}).items():
        for aid in entry.get("assets") or []:
            if aid in info.get("assets", {}):
                assets.setdefault(aid, info["assets"][aid])
        if bid not in library:
            library[bid] = {**entry, "source": filename}
        added[bid] = library[bid]["name"]
    return added


def add_backgrounds(design: dict[str, Any], data: bytes, filename: str = "") -> dict[str, str]:
    """Save every background in a PowerPoint file (masters, layouts, slides) in the design.

    Like **Template ▸ Saved backgrounds ▸ Add from a PowerPoint…** in the designer. Returns
    ``{id: name}`` for that file's backgrounds. Backgrounds already in the library are kept.
    """
    return _merge_backgrounds(design, import_template(data), filename)


def design_from_file(data: bytes, filename: str, layouts: Iterable[str] | None = None, *,
                     keep_others: bool = True, name: str | None = None) -> dict[str, Any]:
    """A design built on a PowerPoint file, like **Open… ▸ Start a new template from this file**.

    The file becomes the base template (embedded in the design). ``layouts`` picks layouts by
    name (default: all). They are edited in place on export. All of the file's backgrounds go in
    the background library.
    """
    info = import_template(data)
    wanted = list(layouts) if layouts is not None else None
    picked = [lay for lay in info["layouts"] if wanted is None or lay["name"] in wanted]
    if wanted is not None:
        missing = sorted(set(wanted) - {lay["name"] for lay in picked})
        if missing:
            raise KeyError(f"no layout named {missing} in {filename}; it has {[lay['name'] for lay in info['layouts']]}")
    design = new_design(name or Path(filename).stem + " (new template)", info["width"], info["height"])
    design["output"] = {"format": "pptx", "keepBuiltin": keep_others, "samples": False}
    design["assets"].update(info["assets"])
    base_asset = _uid("a")
    design["assets"][base_asset] = _file_data_url(data, filename)
    rest = {k: v for k, v in info.items() if k not in ("layouts", "assets", "backgrounds")}
    rest["layoutNames"] = [lay["name"] for lay in info["layouts"]]
    rest["layoutsUsed"] = {lay["src"]["part"]: lay["usedBySlides"] for lay in info["layouts"]
                           if lay.get("src") and lay.get("usedBySlides")}
    design["base"] = {"name": filename, "asset": base_asset, "info": rest,
                      "importedLayouts": [lay["src"]["part"] for lay in picked]}
    for src in picked:
        lay = copy.deepcopy(src)
        lay.pop("usedBySlides", None)
        lay["id"] = _uid("L")
        for f in load_schema()["layoutFields"]:
            lay.setdefault(f["key"], copy.deepcopy(f["default"]))
        lay["elements"] = [{**e, "id": _uid()} for e in lay["elements"]]
        design["layouts"].append(lay)
    _merge_backgrounds(design, info, filename)
    return design


def list_backgrounds(design: dict[str, Any]) -> list[dict[str, Any]]:
    """The saved backgrounds as rows: id, name, kind, where it came from."""
    return [{"id": bid, "name": e.get("name"), "kind": e.get("kind"), "where": e.get("where"),
             "source": e.get("source", ""), "used by": ", ".join(e.get("usedBy") or [])}
            for bid, e in (design.get("backgrounds") or {}).items()]


def background_id(design: dict[str, Any], name: str, source: str | None = None) -> str:
    """The id of the saved background called `name` (a layout name, "Slide master 1", "Slide 3")."""
    hits = [bid for bid, e in (design.get("backgrounds") or {}).items()
            if (e.get("name") == name or name in (e.get("usedBy") or []))
            and (source is None or e.get("source") == source)]
    if not hits:
        names = sorted({e.get("name") for e in (design.get("backgrounds") or {}).values()})
        raise KeyError(f"no saved background named {name!r}; saved: {names}")
    return hits[0]


def referenced_assets(design: dict[str, Any]) -> set[str]:
    """Asset ids the design still uses (what the GUI keeps when it saves)."""
    used: set[str] = set()

    def add(v: Any) -> None:
        if isinstance(v, str) and v.startswith("asset:"):
            used.add(v[6:])

    for lay in design.get("layouts") or []:
        add(lay.get("bg.image"))
        for e in lay.get("elements") or []:
            add(e.get("picture.src"))
    for d in (design.get("defaults") or {}).values():
        add(d.get("picture.src"))
    base = design.get("base") or {}
    if base.get("asset"):
        used.add(base["asset"])
    for m in (base.get("info") or {}).get("masters") or []:
        add((m.get("bg") or {}).get("bg.image"))
        for e in m.get("overlay") or []:
            add(e.get("picture.src"))
    for entry in (design.get("backgrounds") or {}).values():
        used.update(entry.get("assets") or [])
    return used


def save_design(design: dict[str, Any], path: str | Path) -> Path:
    """Write a ``.design.json`` the designer can open, dropping images nothing uses any more."""
    path = Path(path)
    used = referenced_assets(design)
    out = {**design, "app": APP_ID, "version": design.get("version", 1),
           "assets": {k: v for k, v in (design.get("assets") or {}).items() if k in used}}
    path.write_text(json.dumps(out, indent=1), encoding="utf-8")
    return path


def load_design(path: str | Path) -> dict[str, Any]:
    design = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(design, dict) or not isinstance(design.get("layouts"), list):
        raise ValueError(f"{path} is not a Template Designer design file")
    return design


def build_design(design: dict[str, Any], output: str | Path | None = None,
                 base: bytes | None = None) -> tuple[bytes, list[str]]:
    """Build the template, as **Export** does; return (file bytes, warnings).

    The base template saved in the design is used unless ``base`` is given. With ``output``,
    the file is also written there, as a .potx if the name ends in .potx.
    """
    spec = copy.deepcopy(design)
    if base is None and (spec.get("base") or {}).get("asset"):
        ref = spec["base"]["asset"]
        if ref not in (spec.get("assets") or {}):
            raise ValueError(f"the design's base template (asset {ref!r}) is missing")
        base = decode_data_url(spec["assets"][ref])
    if output is not None and str(output).lower().endswith(".potx"):
        spec.setdefault("output", {})["format"] = "potx"
    data, warnings = build_with_report(spec, base)
    if output is not None:
        Path(output).write_bytes(data)
    return data, warnings


def deck_template(design: dict[str, Any] | str | Path) -> tuple[bytes, list]:
    """The template file and slide templates for ``Deck(template=design)``.

    ``design`` is a ``.design.json`` path or the design dict (left unchanged). The template is
    built with a sample slide per layout, and each of the design's layouts becomes a
    :class:`unideck.SlideTemplate` named as the layout, with an option per placeholder named as
    the placeholder (see :meth:`unideck.SlideTemplate.from_layouts`). The builder's warnings
    are raised as Python warnings. Returns ``(.pptx bytes, [SlideTemplate, ...])``.
    """
    from ..templates import SlideTemplate

    spec = copy.deepcopy(design if isinstance(design, dict) else load_design(design))
    # -- the deck drops the base file's own slides, so they're left out of the build: notes about
    # -- them would be noise, and the sample slides are then the only ones using the layouts
    spec.setdefault("output", {}).update(samples=True, format="pptx", keepSlides=False)
    data, notes = build_design(spec)
    for note in notes:
        warnings.warn(f"Building the design's template: {note}", stacklevel=3)
    names = list(dict.fromkeys(lay.get("name") or "" for lay in spec.get("layouts") or []))
    return data, SlideTemplate.from_layouts(io.BytesIO(data), layouts=names) if names else []
