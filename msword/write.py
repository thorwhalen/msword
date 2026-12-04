"""Write a Word file in a filing office's required structure, from restricted Markdown.

Patent offices parse the .docx they receive: INPI's notice for the Open XML format
(February 2019) wants four *tag paragraphs* (``Description``, ``Titre :``,
``Revendications``, ``Abrégé``) alone on their lines in a fixed order, short bold
paragraphs as section tags, tables and figures introduced by ``[Table n]`` and
``[Fig n]`` tags, figures as opaque raster images at the end, and clean document
properties. Pandoc cannot be told to do that; this module can, and the office's
rules are *data* (:class:`FilingFormat`), so another office is one more value.

>>> md = "Description\\n\\n# Intro\\n\\nSome text.\\n\\nTitre :\\n\\nA title\\n\\nRevendications\\n\\n1. A claim.\\n\\nAbrégé\\n\\nAn abstract."
>>> report = write_docx(md, "/tmp/filing.docx")  # doctest: +SKIP
>>> report.tables, report.figures  # doctest: +SKIP
(0, 0)

The Markdown is a small subset: ``#`` headings, ``- `` bullets, pipe tables, paragraphs;
emphasis and code marks are dropped (the office wants plain text). Tags that are missing
or out of order raise :class:`FilingFormatError` before any file is written. Figures are
passed as image paths (or a folder of ``fig<n>.png``); see :mod:`msword.figures` for
making them black-and-white and opaque.
"""

from __future__ import annotations

import re
import unicodedata
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Union

from docx import Document
from docx.shared import Cm, Pt


class FilingFormatError(ValueError):
    """The draft does not satisfy the filing format (a tag missing or out of order)."""


@dataclass(frozen=True)
class FilingFormat:
    """A filing office's rules for the .docx it parses. All fields default to INPI (2019).

    ``tags``: tag paragraphs, each alone on a line, in this order. ``section_tags``:
    Markdown heading -> the tag the office recognises (other headings stay short bold
    paragraphs). ``table_tag`` / ``figure_tag``: introduce a table / figure (``{n}``).
    ``figure_glob``: which files of a figure folder are figures; the number is the
    first integer in the file name.
    """

    tags: tuple[str, ...] = ("Description", "Titre :", "Revendications", "Abrégé")
    section_tags: Mapping[str, str] = field(
        default_factory=lambda: {
            "Technique antérieure et problème technique": "Technique antérieure",
            "Description détaillée de modes de réalisation": "Description détaillée",
        }
    )
    table_tag: str = "[Table {n}]"
    figure_tag: str = "[Fig {n}]"
    figure_glob: str = "fig*.png"
    bullet: str = "– "
    font: str = "Arial"
    size_pt: float = 11
    line_spacing: float = 1.5
    figure_width_cm: float = 16
    table_style: str = "Table Grid"


INPI_2019 = FilingFormat()


@dataclass(frozen=True)
class WriteReport:
    """What :func:`write_docx` wrote."""

    path: Path
    tables: int
    figures: int


_BOLD = re.compile(r"\*\*(.+?)\*\*")
_ITALIC = re.compile(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])")
_NUMBER = re.compile(r"(\d+)")


def plain_text(text: str) -> str:
    """Drop Markdown emphasis and code marks, keep the words.

    >>> plain_text("a **bold** and *slanted* `code`")
    'a bold and slanted code'
    """
    return _ITALIC.sub(r"\1", _BOLD.sub(r"\1", text)).replace("`", "")


def _figure_number(path: Path) -> int:
    m = _NUMBER.search(path.stem)
    if not m:
        raise FilingFormatError(f"figure file name has no number: {path.name}")
    return int(m.group(1))


def _numbered_figures(
    figures: Union[None, str, Path, Iterable[Union[str, Path]]], fmt: FilingFormat
) -> list[tuple[int, Path]]:
    if figures is None:
        return []
    if isinstance(figures, (str, Path)):
        folder = Path(figures)
        if folder.is_file():
            figures = [folder]
        elif folder.is_dir():
            figures = folder.glob(fmt.figure_glob)
        else:
            raise FilingFormatError(f"figures: no such folder or file: {folder}")
    numbered = sorted((_figure_number(p), p) for p in map(Path, figures))
    numbers = [n for n, _ in numbered]
    if len(set(numbers)) != len(numbers):
        raise FilingFormatError(f"figures: duplicate figure numbers {numbers}")
    return numbered


def _norm(line: str) -> str:
    """A line for tag comparison: NFC, no-break and thin spaces folded, trimmed."""
    line = unicodedata.normalize("NFC", line)
    return re.sub(r"[\u00a0\u202f\u2009]", " ", line).strip()


def _check_tags(lines: list[str], tags: tuple[str, ...]) -> int:
    """Index of the first tag line, after checking each tag is alone on a line, in order."""
    cursor, first = 0, None
    for tag in tags:
        idx = next(
            (i for i in range(cursor, len(lines)) if _norm(lines[i]) == _norm(tag)),
            None,
        )
        if idx is None:
            where = (
                "is out of order"
                if any(_norm(line) == _norm(tag) for line in lines)
                else "is missing"
            )
            raise FilingFormatError(
                f"tag {tag!r} {where}: expected, each as a plain line (not a "
                f"heading) alone on its line and in this order: {list(tags)}"
            )
        first = idx if first is None else first
        cursor = idx + 1
    return first


def _read_source(source: Union[str, Path]) -> str:
    """The Markdown: a Path is read; a one-line str naming an existing file is read; any other str is the text."""
    if isinstance(source, Path):
        return source.read_text(encoding="utf-8")
    if "\n" not in source and len(source) < 1024 and Path(source).is_file():
        return Path(source).read_text(encoding="utf-8")
    return source


def write_docx(
    source: Union[str, Path],
    out_path: Union[str, Path],
    *,
    figures: Union[None, str, Path, Iterable[Union[str, Path]]] = None,
    filing_format: FilingFormat = INPI_2019,
) -> WriteReport:
    """Write ``out_path`` (a .docx) from restricted Markdown.

    Args:
        source: the Markdown text, or a path (a :class:`~pathlib.Path`, or a
            one-line string naming an existing file) to read it from. Everything
            before the first tag line is ignored (front matter, notes); everything
            after it is kept, the abstract's text included. Code fences are refused.
        out_path: where to write.
        figures: image paths, or a folder holding ``format.figure_glob`` files;
            appended at the end in number order, each after its figure tag.
        filing_format: the office's rules (default INPI, February 2019).

    Returns a :class:`WriteReport`. Raises :class:`FilingFormatError` before writing
    anything when a tag is missing or out of order.
    """
    fmt = filing_format
    text = _read_source(source)
    lines = text.split("\n")
    numbered = _numbered_figures(figures, fmt)
    body = lines[_check_tags(lines, fmt.tags) :]

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = fmt.font, Pt(fmt.size_pt)
    normal.paragraph_format.line_spacing = fmt.line_spacing

    def para(text, *, bold=False):
        doc.add_paragraph().add_run(text).bold = bold

    pending: list[list[str]] = []
    n_tables = 0

    def flush_table():
        nonlocal n_tables
        if not pending:
            return
        n_tables += 1
        para(fmt.table_tag.format(n=n_tables))
        table = doc.add_table(rows=len(pending), cols=max(map(len, pending)))
        table.style = fmt.table_style
        for i, row in enumerate(pending):
            for j, cell in enumerate(row):
                table.cell(i, j).text = plain_text(cell)
        pending.clear()

    for raw in body:
        line = raw.rstrip()
        if line.lstrip().startswith(("```", "~~~")):
            raise FilingFormatError("code fences are not allowed in a filing")
        if line.startswith("|"):
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if not all(set(c) <= set("-: ") for c in cells):  # not the |---| rule
                pending.append(cells)
            continue
        flush_table()
        if not line.strip() or line.strip() == "---":
            continue
        if re.match(r"#+\s", line):
            title = plain_text(line.lstrip("#").strip())
            para(fmt.section_tags.get(title, title), bold=True)
        elif re.match(r"[-*+] ", line):
            para(fmt.bullet + plain_text(line[2:]))
        else:
            para(plain_text(line.strip()))
    flush_table()

    for n, path in numbered:
        para(fmt.figure_tag.format(n=n))
        doc.add_picture(str(path), width=Cm(fmt.figure_width_cm))

    props = doc.core_properties  # no author, no editor, no comments: offices read these
    props.author = props.last_modified_by = props.comments = ""
    props.title = props.subject = props.keywords = props.category = ""
    props.revision = 1
    props.created = props.modified = datetime.now(timezone.utc).replace(tzinfo=None)
    out_path = Path(out_path)
    doc.save(out_path)
    return WriteReport(path=out_path, tables=n_tables, figures=len(numbered))
