"""``unideck-designer`` command line.

    unideck-designer [--port 8765] [--no-browser] [--quiet]     start the GUI
    unideck-designer build DESIGN.json OUT.pptx [--base BASE]   build a saved design without the GUI
"""

from __future__ import annotations

import argparse
import json
import sys


def build_command(argv: list[str]) -> None:
    from .builder import build_with_report, decode_data_url

    ap = argparse.ArgumentParser(prog="unideck-designer build",
                                 description="Build a template from a Template Designer design (.json)")
    ap.add_argument("design", help="design .json saved from the designer")
    ap.add_argument("output", help="output .pptx/.potx path")
    ap.add_argument("--base", help="base .pptx/.potx whose master and theme are reused "
                                   "(default: the base template saved in the design)")
    args = ap.parse_args(argv)
    with open(args.design, encoding="utf-8") as f:
        spec = json.load(f)
    base = None
    if args.base:
        with open(args.base, "rb") as f:
            base = f.read()
    elif (spec.get("base") or {}).get("asset"):
        ref = spec["base"]["asset"]
        if ref not in (spec.get("assets") or {}):
            raise SystemExit(f"design references a base template asset {ref!r} that is missing")
        base = decode_data_url(spec["assets"][ref])
    if args.output.lower().endswith(".potx"):
        spec.setdefault("output", {})["format"] = "potx"
    data, warnings = build_with_report(spec, base)
    with open(args.output, "wb") as f:
        f.write(data)
    for w in warnings:
        print("warning:", w)
    print(f"wrote {args.output}")


def main(argv: list[str] | None = None) -> None:
    argv = sys.argv[1:] if argv is None else argv
    if argv[:1] == ["build"]:
        build_command(argv[1:])
    else:
        from .server import main as serve_main

        serve_main(argv)


if __name__ == "__main__":
    main()
