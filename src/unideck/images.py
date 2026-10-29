"""Turn anything image-like into PNG/JPEG bytes that python-pptx can embed."""

from __future__ import annotations

import base64
import io
import os
from pathlib import Path
from typing import Any, Tuple

from PIL import Image

# Anything accepted by render_image(): a file path, raw bytes, a binary file
# object, a PIL image, a matplotlib Figure/Axes (or anything with .savefig,
# e.g. a seaborn grid), a plotly figure, a numpy array, or any object with
# a _repr_png_ method.
ImageLike = Any

# Formats PowerPoint embeds natively; anything else is re-encoded as PNG.
_NATIVE_FORMATS = {"PNG", "JPEG", "GIF", "BMP", "TIFF"}
_PNG_MODES = {"1", "L", "LA", "P", "RGB", "RGBA"}


def render_image(
    obj: ImageLike, *, dpi: int = 200, close_figures: bool = False
) -> Tuple[io.BytesIO, Tuple[int, int]]:
    """Return ``(stream, (width_px, height_px))`` for an image-like object.

    ``dpi`` controls the resolution of rendered figures. With
    ``close_figures=True`` matplotlib figures are closed after rendering,
    which keeps memory flat when producing plots in a loop.
    """
    data = _to_bytes(obj, dpi=dpi, close_figures=close_figures)
    try:
        with Image.open(io.BytesIO(data)) as im:
            size = im.size
            if im.format not in _NATIVE_FORMATS:
                if im.mode not in _PNG_MODES:
                    im = im.convert("RGBA")
                data = _pil_to_png(im)
    except Exception as exc:  # PIL raises several unrelated types
        raise ValueError(f"Could not read image data from {type(obj).__name__}") from exc
    return io.BytesIO(data), size


def _to_bytes(obj: ImageLike, *, dpi: int, close_figures: bool) -> bytes:
    if isinstance(obj, (str, os.PathLike)):
        return Path(obj).read_bytes()
    if isinstance(obj, (bytes, bytearray, memoryview)):
        return bytes(obj)
    if isinstance(obj, Image.Image):
        return _pil_to_png(obj)
    if hasattr(obj, "read"):
        data = obj.read()
        if not isinstance(data, bytes):
            raise TypeError("File objects must be opened in binary mode ('rb')")
        return data

    # A numpy array of matplotlib Axes, as returned by plt.subplots(n, m).
    if _is_object_array(obj) and obj.size:
        obj = obj.flat[0]

    target = obj if hasattr(obj, "savefig") else getattr(obj, "figure", None)
    if target is not None and hasattr(target, "savefig"):
        buf = io.BytesIO()
        target.savefig(buf, format="png", dpi=dpi, bbox_inches="tight")
        if close_figures:
            _close_matplotlib(getattr(target, "figure", target))
        return buf.getvalue()

    if hasattr(obj, "to_image"):  # plotly (needs kaleido installed)
        return obj.to_image(format="png", scale=max(1.0, dpi / 100))

    if hasattr(obj, "__array__"):
        return _pil_to_png(_array_to_pil(obj))

    if hasattr(obj, "_repr_png_"):
        data = obj._repr_png_()
        # IPython allows a (data, metadata) pair, and its own Image (what
        # unichart's static-image mode returns) gives base64 text.
        if isinstance(data, tuple):
            data = data[0]
        if isinstance(data, str):
            data = base64.b64decode(data)
        if data:
            return data

    raise TypeError(f"Don't know how to turn {type(obj).__name__!r} into an image")


def _pil_to_png(im: Image.Image) -> bytes:
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


def _is_object_array(obj: Any) -> bool:
    return getattr(getattr(obj, "dtype", None), "kind", None) == "O"


def _array_to_pil(obj: Any) -> Image.Image:
    import numpy as np

    arr = np.asarray(obj)
    if arr.ndim == 3 and arr.shape[2] == 1:
        arr = arr[:, :, 0]
    if arr.ndim not in (2, 3) or (arr.ndim == 3 and arr.shape[2] not in (3, 4)):
        raise ValueError(f"Expected an HxW, HxWx3 or HxWx4 array, got shape {arr.shape}")

    if arr.dtype == bool:
        arr = arr.astype(np.uint8) * 255
    elif arr.dtype != np.uint8:
        arr = arr.astype(np.float64)
        # Floats in [0, 1] are treated as normalized intensities.
        if arr.size and np.nanmax(arr) <= 1.0:
            arr = arr * 255
        arr = np.nan_to_num(np.clip(arr, 0, 255)).astype(np.uint8)
    return Image.fromarray(arr)


def _close_matplotlib(fig: Any) -> None:
    try:
        import matplotlib.pyplot as plt

        plt.close(fig)
    except Exception:
        pass
