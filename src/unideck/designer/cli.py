"""``unideck-designer`` command line.

    unideck-designer [--port 8765] [--no-browser] [--quiet]     start the GUI
    unideck-designer build DESIGN.json OUT.pptx [--base BASE]   build a saved design without the GUI
"""

from __future__ import annotations

import argparse
import sys


def build_command(argv: list[str]) -> None:
    ap = argparse.ArgumentParser(prog="unideck-designer build",
                                 description="Build a template from a Template Designer design (.json)")
    ap.add_argument("design", help="design .json saved from the designer")
    ap.add_argument("output", help="output .pptx/.potx path")
    ap.add_argument("--base", help="base .pptx/.potx whose master and theme are reused "
                                   "(default: the base template saved in the design)")
    args = ap.parse_args(argv)
    from .design import build_design, load_design

    spec = load_design(args.design)
    base = None
    if args.base:
        with open(args.base, "rb") as f:
            base = f.read()
    try:
        _, warnings = build_design(spec, args.output, base)
    except ValueError as e:
        raise SystemExit(str(e))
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
