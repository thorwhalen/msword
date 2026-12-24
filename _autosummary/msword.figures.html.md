# msword.figures

Black-and-white figures for filings: opaque 1-bit PNGs from graphviz or matplotlib.

Filing offices ask for figures as black-and-white, opaque raster images (no
transparency, no colour, no grey). [`flatten()`](#msword.figures.flatten) converts any image in place;
[`dot()`](#msword.figures.dot) and [`save()`](#msword.figures.save) make a figure from a graphviz source or a matplotlib
figure and flatten it. Needs the `figures` extra (Pillow, matplotlib) and, for
[`dot()`](#msword.figures.dot), the `dot` program of graphviz.

```pycon
>>> flatten("fig1.png")
PosixPath('fig1.png')
```

### Functions

| [`dot`](#msword.figures.dot)(source, out, \*[, dpi, preamble])   | Render graphviz statements (the inside of a digraph) to a flattened PNG at `out`.    |
|------------------------------------------------------------------------------------------|--------------------------------------------------------------------------------------|
| [`flatten`](#msword.figures.flatten)(path, \*[, threshold])          | Rewrite the image at `path` as an opaque 1-bit black-and-white PNG; return the path. |
| [`save`](#msword.figures.save)(fig, out, \*[, dpi])               | Save a matplotlib figure to `out` as a flattened PNG, and close the figure.          |

### msword.figures.dot(source, out, `*`, dpi=200, preamble='digraph G {{ graph [fontname="Helvetica", dpi={dpi}, bgcolor=white]; node [shape=box, fontname="Helvetica", fontsize=11, color=black]; edge [fontname="Helvetica", fontsize=10, color=black];\\n')

Render graphviz statements (the inside of a digraph) to a flattened PNG at `out`.

* **Return type:**
  [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)

### msword.figures.flatten(path, `*`, threshold=150)

Rewrite the image at `path` as an opaque 1-bit black-and-white PNG; return the path.

* **Return type:**
  [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)

### msword.figures.save(fig, out, `*`, dpi=200)

Save a matplotlib figure to `out` as a flattened PNG, and close the figure.

* **Return type:**
  [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)
