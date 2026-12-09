"""Template Designer: a browser GUI for designing PowerPoint slide templates.

Place placeholders, text boxes, shapes, lines and pictures on a canvas, format them, and export a
.pptx/.potx whose slide layouts carry that design. It can also open an existing PowerPoint file and
edit its layouts in place. Use the exported file with ``Deck(template=...)`` or
``SlideTemplate.from_slide`` (see ``examples/Template_Designer_Demo.ipynb``).

Start it from a terminal::

    unideck-designer                  # or: python -m unideck.designer
    unideck-designer build my.design.json out.pptx

or from Python / Jupyter::

    import unideck.designer
    unideck.designer.launch()         # serves in the background and opens a browser tab
    unideck.designer.stop()

``build`` / ``build_with_report`` turn a design (the dict or saved .design.json the GUI produces)
into file bytes, and ``import_template`` reads an existing file's layouts as a design.
``unideck.designer.design`` creates, edits, saves and builds design files, including the
library of saved backgrounds.
"""

from __future__ import annotations

import threading
import webbrowser
from typing import Optional

from . import design
from .builder import SpecError, build, build_with_report, import_template, open_presentation

__all__ = ["SpecError", "build", "design", "build_with_report", "import_template", "launch", "open_presentation", "stop"]

_server = None
_thread: Optional[threading.Thread] = None


def launch(port: int = 8765, *, open_browser: bool = True, host: str = "127.0.0.1", quiet: bool = True) -> str:
    """Start the designer in a background thread (once) and return its URL.

    Handy from Jupyter: the notebook stays usable while the designer runs. If ``port`` is
    taken, a free one is used. ``stop()`` shuts it down; it also stops when Python exits.
    """
    global _server, _thread
    from .server import make_server

    if _server is None:
        try:
            _server = make_server(host, port, quiet)
        except OSError:
            _server = make_server(host, 0, quiet)  # port in use: let the OS pick one
        _thread = threading.Thread(target=_server.serve_forever, name="unideck-designer", daemon=True)
        _thread.start()
    url = f"http://{host}:{_server.server_address[1]}/"
    if open_browser:
        webbrowser.open(url)
    return url


def stop() -> None:
    """Stop a designer started with :func:`launch`."""
    global _server, _thread
    if _server is not None:
        _server.shutdown()
        _server.server_close()
        _server, _thread = None, None
