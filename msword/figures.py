"""Black-and-white figures for filings: opaque 1-bit PNGs from graphviz or matplotlib.

Filing offices ask for figures as black-and-white, opaque raster images (no
transparency, no colour, no grey). :func:`flatten` converts any image in place;
:func:`dot` and :func:`save` make a figure from a graphviz source or a matplotlib
figure and flatten it. Needs the ``figures`` extra (Pillow, matplotlib) and, for
:func:`dot`, the ``dot`` program of graphviz.

>>> flatten("fig1.png")  # doctest: +SKIP
PosixPath('fig1.png')
"""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path
from typing import Union

DPI = 200
BW_THRESHOLD = 150  # grey level (0-255) above which a pixel becomes white
DOT_PREAMBLE = (
    'digraph G {{ graph [fontname="Helvetica", dpi={dpi}, bgcolor=white]; '
    'node [shape=box, fontname="Helvetica", fontsize=11, color=black]; '
    'edge [fontname="Helvetica", fontsize=10, color=black];\n'
)

PathLike = Union[str, Path]


def flatten(path: PathLike, *, threshold: int = BW_THRESHOLD) -> Path:
    """Rewrite the image at ``path`` as an opaque 1-bit black-and-white PNG; return the path."""
    from PIL import Image, ImageOps

    src = Image.open(path)
    dpi = src.info.get("dpi")
    dpi = (
        dpi if dpi and min(dpi) >= 72 else None
    )  # a TIFF without resolution says (1, 1)
    src = ImageOps.exif_transpose(src)  # a phone photo's rotation is applied, not lost
    if src.mode in ("I", "F") or src.mode.startswith(
        "I;16"
    ):  # 16-bit/float: to 8 bits first
        top = src.convert("F").getextrema()[1]
        hi = (
            65535
            if src.mode.startswith("I;16")
            else next(
                (
                    h
                    for h in ((1.0,) if src.mode == "F" else ()) + (255, 65535)
                    if top <= h
                ),
                top,
            )
        )
        src = src.convert("F").point(lambda v: v * 255 / hi).convert("L")
    im = src.convert("RGBA")
    flat = Image.alpha_composite(Image.new("RGBA", im.size, "white"), im).convert("L")
    bw = flat.point(lambda v: 255 if v > threshold else 0).convert("1")
    bw.save(path, format="PNG", **({"dpi": dpi} if dpi else {}))
    return Path(path)


def dot(
    source: str, out: PathLike, *, dpi: int = DPI, preamble: str = DOT_PREAMBLE
) -> Path:
    """Render graphviz statements (the inside of a digraph) to a flattened PNG at ``out``."""
    if not shutil.which("dot"):
        raise RuntimeError(
            "graphviz `dot` not found: install graphviz (e.g. `apt install graphviz`)"
        )
    graph = preamble.format(dpi=dpi) + source + "\n}"
    subprocess.run(["dot", "-Tpng", "-o", str(out)], input=graph.encode(), check=True)
    return flatten(out)


def save(fig, out: PathLike, *, dpi: int = DPI) -> Path:
    """Save a matplotlib figure to ``out`` as a flattened PNG, and close the figure."""
    import matplotlib.pyplot as plt

    fig.savefig(out, dpi=dpi, facecolor="white", bbox_inches="tight")
    plt.close(fig)
    return flatten(out)
