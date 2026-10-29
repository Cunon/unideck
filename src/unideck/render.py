"""Render slides to images for previews in notebooks: with LibreOffice when
it's installed, else with unideck's own approximate renderer (draw.py)."""

from __future__ import annotations

import io
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import List, Optional, Sequence

from PIL import Image
from pptx import Presentation

# Where LibreOffice is usually installed when it isn't on the PATH.
_SOFFICE_CANDIDATES = [
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]
_TIMEOUT = 180  # seconds for one LibreOffice run
ENGINES = ("auto", "libreoffice", "builtin")
APPROXIMATE_NOTE = "unideck: approximate preview (built-in renderer); install LibreOffice for an exact one"


class RenderError(RuntimeError):
    """LibreOffice is missing or could not render the slides."""


def find_soffice() -> Optional[str]:
    """The LibreOffice executable: ``$UNIDECK_SOFFICE``, else ``soffice`` or
    ``libreoffice`` on the PATH, else the default install location."""
    override = os.environ.get("UNIDECK_SOFFICE")
    if override:
        return override
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    return next((p for p in _SOFFICE_CANDIDATES if Path(p).is_file()), None)


def render_slides(
    prs, indices: Sequence[int], *, width: int = 1280, engine: str = "auto"
) -> List[Image.Image]:
    """Render the slides of ``prs`` at ``indices`` as PIL images ``width``
    pixels wide.

    ``engine`` is "libreoffice" (exact), "builtin" (approximate, no
    dependencies; prints a note saying so) or "auto": LibreOffice when it's
    installed, else the built-in renderer.
    """
    if engine not in ENGINES:
        raise ValueError(f"engine must be one of {ENGINES}, not {engine!r}")
    if engine == "auto":
        engine = "libreoffice" if find_soffice() else "builtin"
    if engine == "builtin":
        from .draw import draw_slide

        print(APPROXIMATE_NOTE)
        return [draw_slide(prs, prs.slides[i], width, number=i + 1) for i in indices]
    return _render_with_libreoffice(prs, indices, width)


def _render_with_libreoffice(prs, indices: Sequence[int], width: int) -> List[Image.Image]:
    """Render slides in one LibreOffice run. Each is exported from a copy of
    the presentation holding only that slide, so ``prs`` is left untouched."""
    soffice = find_soffice()
    if soffice is None:
        raise RenderError(
            "Rendering slides needs LibreOffice. Install it (https://www.libreoffice.org) "
            "or point $UNIDECK_SOFFICE at its soffice executable."
        )
    if not indices:
        return []
    height = round(width * prs.slide_height / prs.slide_width)

    buf = io.BytesIO()
    prs.save(buf)
    with tempfile.TemporaryDirectory(prefix="unideck-") as tmp:
        tmp = Path(tmp)
        sources = []
        for n, index in enumerate(indices):
            buf.seek(0)
            single = Presentation(buf)
            _keep_only(single, index)
            sources.append(tmp / f"slide{n}.pptx")
            single.save(sources[-1])

        size = f'"PixelWidth":{{"type":"long","value":"{width}"}},' \
               f'"PixelHeight":{{"type":"long","value":"{height}"}}'
        cmd = [
            soffice,
            # A profile of our own, so a LibreOffice window the user has open
            # doesn't swallow the job.
            f"-env:UserInstallation={_profile_dir().as_uri()}",
            "--headless",
            "--convert-to", f"png:impress_png_Export:{{{size}}}",
            "--outdir", str(tmp / "out"),
            *map(str, sources),
        ]
        try:
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=_TIMEOUT)
        except subprocess.TimeoutExpired as exc:
            raise RenderError(f"LibreOffice took over {_TIMEOUT}s to render the slides") from exc

        images = []
        for source in sources:
            png = tmp / "out" / (source.stem + ".png")
            if not png.is_file():
                raise RenderError(
                    f"LibreOffice did not render the slide (exit code {result.returncode}):\n"
                    + (result.stderr or result.stdout).strip()
                )
            with Image.open(png) as im:
                im.load()
                # Older LibreOffice ignores the requested size.
                if im.size != (width, height):
                    im = im.resize((width, height), Image.LANCZOS)
                images.append(im.convert("RGB"))
        return images


def grid(images: Sequence[Image.Image], columns: int, gap: int = 12) -> Image.Image:
    """Tile same-sized ``images`` left to right, top to bottom, on gray."""
    columns = max(1, min(columns, len(images)))
    rows = -(-len(images) // columns)
    w, h = images[0].size
    sheet = Image.new("RGB", (columns * w + (columns + 1) * gap, rows * h + (rows + 1) * gap), "#D1D5DB")
    for i, im in enumerate(images):
        row, col = divmod(i, columns)
        sheet.paste(im, (gap + col * (w + gap), gap + row * (h + gap)))
    return sheet


def show_image(image: Image.Image) -> None:
    """Display ``image`` inline in a notebook, or in an image viewer otherwise."""
    shell = _ipython()
    if shell is not None and getattr(shell, "kernel", None) is not None:
        from IPython.display import Image as PNG, display

        # PNG only: displaying the PIL image itself also stores a JPEG copy.
        buf = io.BytesIO()
        image.save(buf, format="PNG")
        display(PNG(buf.getvalue()))
    else:
        image.show()


def _ipython():
    if "IPython" not in sys.modules:
        return None
    from IPython import get_ipython

    return get_ipython()


def _keep_only(prs, index: int) -> None:
    """Remove every slide from ``prs`` except the one at ``index``."""
    id_list = prs.slides._sldIdLst
    for i, sld_id in enumerate(list(id_list)):
        if i != index:
            prs.part.drop_rel(sld_id.rId)
            id_list.remove(sld_id)


def _profile_dir() -> Path:
    return Path(tempfile.gettempdir()) / "unideck-libreoffice-profile"
