"""Local web server for the Template Designer.

Run::

    unideck-designer                       # opens http://127.0.0.1:8765/
    unideck-designer --port 9000 --no-browser
    python -m unideck.designer             # the same

or from Python / Jupyter: ``unideck.designer.launch()``.

Endpoints (all local only, bound to 127.0.0.1 by default):

- ``GET  /``             the designer UI (``static/index.html``)
- ``GET  /static/...``   UI assets, including ``schema.json``
- ``POST /api/build``    ``{"spec": {...}, "base": "<data URL>"|null}`` -> .pptx/.potx bytes
- ``POST /api/import``   ``{"file": "<data URL>"}`` -> size, masters, theme, editable layouts, images
  (``/api/inspect`` with ``{"base": ...}`` is the same thing)
"""

from __future__ import annotations

import argparse
import json
import mimetypes
import os
import threading
import traceback
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import unquote, urlparse

HERE = os.path.dirname(os.path.abspath(__file__))
STATIC = os.path.join(HERE, "static")

from .builder import SpecError, build_with_report, decode_data_url, import_template

MAX_BODY = 200 * 1024 * 1024  # -- designs embed images as data URLs --

PPTX_TYPES = {
    "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    "potx": "application/vnd.openxmlformats-officedocument.presentationml.template",
}


class Handler(BaseHTTPRequestHandler):
    server_version = "TemplateDesigner/1.0"

    def log_message(self, format: str, *args) -> None:  # noqa: A002
        if not self.server.quiet:  # type: ignore[attr-defined]
            super().log_message(format, *args)

    # -- helpers ---------------------------------------------------------------------------

    def _send(self, status: int, body: bytes, content_type: str, extra: dict | None = None) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, status: int, obj) -> None:
        self._send(status, json.dumps(obj).encode("utf-8"), "application/json")

    def _read_json(self):
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            raise SpecError("empty request")
        if length > MAX_BODY:
            raise SpecError("request too large")
        return json.loads(self.rfile.read(length).decode("utf-8"))

    # -- routes ----------------------------------------------------------------------------

    def do_GET(self) -> None:  # noqa: N802
        path = unquote(urlparse(self.path).path)
        if path in ("/", "/index.html"):
            path = "/static/index.html"
        if not path.startswith("/static/"):
            self._send(404, b"not found", "text/plain")
            return
        full = os.path.realpath(os.path.join(STATIC, path[len("/static/"):]))
        if not full.startswith(os.path.realpath(STATIC) + os.sep) or not os.path.isfile(full):
            self._send(404, b"not found", "text/plain")
            return
        ctype = mimetypes.guess_type(full)[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript", "application/json"):
            ctype += "; charset=utf-8"
        with open(full, "rb") as f:
            self._send(200, f.read(), ctype)

    def do_POST(self) -> None:  # noqa: N802
        path = urlparse(self.path).path
        try:
            payload = self._read_json()
            if path == "/api/build":
                spec = payload.get("spec") or {}
                base = payload.get("base")
                data, warnings = build_with_report(spec, decode_data_url(base) if base else None)
                fmt = "potx" if (spec.get("output") or {}).get("format") == "potx" else "pptx"
                # -- ensure_ascii keeps the header latin-1 safe --
                self._send(200, data, PPTX_TYPES[fmt], {"X-Template-Warnings": json.dumps(warnings)})
            elif path in ("/api/import", "/api/inspect"):
                blob = payload.get("file") or payload.get("base") or ""
                self._json(200, import_template(decode_data_url(blob)))
            else:
                self._json(404, {"error": "unknown endpoint"})
        except SpecError as e:
            self._json(HTTPStatus.BAD_REQUEST, {"error": str(e)})
        except Exception as e:  # noqa: BLE001 - report anything to the UI
            traceback.print_exc()
            self._json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": f"{type(e).__name__}: {e}"})


def make_server(host: str = "127.0.0.1", port: int = 8765, quiet: bool = False) -> ThreadingHTTPServer:
    """An HTTP server for the designer (not started). ``port=0`` picks a free port."""
    httpd = ThreadingHTTPServer((host, port), Handler)
    httpd.quiet = quiet  # type: ignore[attr-defined]
    return httpd


def serve(host: str = "127.0.0.1", port: int = 8765, open_browser: bool = True, quiet: bool = False) -> None:
    """Run the designer in the foreground until Ctrl+C."""
    httpd = make_server(host, port, quiet)
    url = f"http://{host}:{httpd.server_address[1]}/"
    print(f"Template Designer running at {url}  (Ctrl+C to stop)", flush=True)
    if open_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nstopped")
    finally:
        httpd.server_close()


def main(argv: list[str] | None = None) -> None:
    ap = argparse.ArgumentParser(description="unideck Template Designer")
    ap.add_argument("--host", default="127.0.0.1", help="interface to bind (default 127.0.0.1)")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true", help="don't open a browser window")
    ap.add_argument("--quiet", action="store_true", help="don't log requests")
    args = ap.parse_args(argv)
    serve(args.host, args.port, open_browser=not args.no_browser, quiet=args.quiet)


if __name__ == "__main__":
    main()
