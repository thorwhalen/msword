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


class _FrozenDict(dict):
    """A ``dict`` that cannot be changed, hashable, and still copyable and picklable."""

    def _refuse(self, *args, **kwargs):
        raise TypeError(
            "a FilingFormat's section_tags cannot be changed: make another format "
            "with dataclasses.replace(fmt, section_tags={...})"
        )

    __setitem__ = __delitem__ = __ior__ = _refuse
    clear = pop = popitem = setdefault = update = _refuse

    def __hash__(self):
        return hash(frozenset(self.items()))

    def __reduce__(self):
        return type(self), (dict(self),)


class FilingFormatError(ValueError):
    """The draft does not satisfy the filing format (a tag missing or out of order)."""


@dataclass(frozen=True)
class FilingFormat:
    """A filing office's rules for the .docx it parses. All fields default to INPI (2019).

    ``tags``: tag paragraphs, each alone on a line, in this order. ``section_tags``:
    Markdown heading -> the tag the office recognises (other headings stay short bold
    paragraphs). ``table_tag`` / ``figure_tag``: introduce a table / figure (``{n}``).
    ``figure_glob``: which files of a figure folder are figures, whatever their case
    (a folder with none is refused); the number is the first integer in the file name. ``page_cm`` and ``margin_cm``: the page (A4) and its
    margins; a figure is scaled to fit the text area (at most ``figure_width_cm`` wide),
    keeping its proportions. ``join_wrapped_lines``: join consecutive plain lines into one
    paragraph, as Markdown does (a line starting an item still starts its own); off, each
    line is its own paragraph, for sources written one line per paragraph.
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
    page_cm: tuple[float, float] = (21.0, 29.7)
    margin_cm: float = 2.5
    figure_tag_room_cm: float = 2.0  # height kept for the figure's tag line
    join_wrapped_lines: bool = False

    def __post_init__(self):
        # the default format is shared: what it holds must not be changeable
        object.__setattr__(self, "section_tags", _FrozenDict(self.section_tags))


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
_TABLE_RULE = re.compile(r"^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$")
_CELL_SPLIT = re.compile(r"(?<!\\)\|")
# a line starting with one of these is a new paragraph even without a blank line above:
# a numbered or lettered item (claims and their steps), a bracketed marker ([Fig 1], [0001]),
# an en-dash or round bullet
_ROMAN = r"(?=[ivxlc])c{0,3}(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})"
_STARTS_PARA = re.compile(
    rf"(\d+[.)]|\(?(?:[a-z]|{_ROMAN})[.)]|\(?[a-z]{{2,3}}\)|[A-Z]\)"
    rf"|(?:I|[IVXLC]{{2,4}})\.|\[[^\]]+\]|[–•])\s"
)  # one letter or a real roman numeral before a dot, so "etc." or "ici." in a wrapped line joins
# these also appear mid-sentence in patent text (reference signs "(2)", formula "(I)", "90°",
# an em-dash aside): they start an item only after a line that ends a clause
_WEAK_MARKERS = (
    r"\(\d+°?\)",
    r"\([A-Z]\)",
    r"\d+°\)?",
    r"—",
)  # one kind each: (1), (A), 1°, em dash
_STARTS_ITEM_AFTER_CLAUSE = re.compile(
    "(?:"
    + "|".join(f"(?P<k{i}>{m})" for i, m in enumerate(_WEAK_MARKERS))
    + r")(?=\s)"  # a space after any marker
)
_CLAUSE_END = (":", ";", ".", "?", "!")


def _weak_kind(text: str) -> str | None:
    """Which kind of mid-sentence-prone marker starts ``text`` (see ``_WEAK_MARKERS``), if any."""
    m = _STARTS_ITEM_AFTER_CLAUSE.match(text)
    return m.lastgroup if m else None


def _ends_clause(text: str) -> bool:
    """Whether a line ends a clause, ignoring closing emphasis marks, quotes and parentheses."""
    return text.rstrip("*_»”\"') ").endswith(_CLAUSE_END)


def _next_item(previous: str | None, line: str) -> bool:
    """Whether ``line`` starts the item after ``previous``: same kind and, when numbered, the next number.

    >>> _next_item("1° un bras", "2° un pivot"), _next_item("1° un bras incliné à", "45° de l'axe")
    (True, False)
    """
    kind = _weak_kind(line)
    if previous is None or kind is None or kind != _weak_kind(previous):
        return False
    if kind == "k1":  # (A) then (B): the next letter
        return ord(line[1]) == ord(previous[1]) + 1
    a, b = (
        re.match(r"\(?(\d*)", t).group(1) for t in (previous, line)
    )  # the marker's own number, if any
    return not a or (
        len(a) < 10 and len(b) < 10 and int(b) == int(a) + 1
    )  # no huge-int parse


_BOLD_LINE = re.compile(r"\*\*[^*]+\*\*")
_XML_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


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


def _matching_files(folder: Path, pattern: str) -> list[Path]:
    """The files of ``folder`` that ``pattern`` (a relative glob) names, ignoring case."""
    anycase = "".join(
        f"[{c.lower()}{c.upper()}]" if c.lower() != c.upper() and not in_set else c
        for c, in_set in _with_set_flags(pattern)
    )
    return [p for p in folder.glob(anycase) if p.is_file()]


def _with_set_flags(pattern: str):
    """Each character of a glob, with whether it sits inside a ``[...]`` set."""
    in_set = False
    for c in pattern:
        in_set = in_set and c != "]"
        yield c, in_set
        in_set = in_set or c == "["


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
            figures = _matching_files(folder, fmt.figure_glob)
            if not figures:
                raise FilingFormatError(
                    f"figures: no file of {folder} matches {fmt.figure_glob!r}"
                )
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


def _cells(line: str) -> list[str]:
    """A pipe-table row's cells; ``\\|`` is a pipe inside a cell.

    >>> _cells("| a \\\\| b | 2 |")
    ['a | b', '2']
    """
    inner = line.strip()
    inner = inner[1:] if inner.startswith("|") else inner
    inner = inner[:-1] if inner.endswith("|") and not inner.endswith("\\|") else inner
    return [c.strip().replace("\\|", "|") for c in _CELL_SPLIT.split(inner)]


def _figure_width_cm(path: Path, fmt: FilingFormat) -> float:
    """The width that fits the figure in the text area, keeping its proportions."""
    from docx.image.image import Image as DocxImage

    img = DocxImage.from_file(str(path))
    page_w, page_h = fmt.page_cm
    max_w = min(fmt.figure_width_cm, page_w - 2 * fmt.margin_cm)
    max_h = page_h - 2 * fmt.margin_cm - fmt.figure_tag_room_cm
    w_in, h_in = img.width.inches, img.height.inches  # at the image's own DPI
    if not w_in or not h_in:
        return max_w
    return min(max_w, max_h * w_in / h_in)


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
    text = unicodedata.normalize("NFC", _read_source(source))
    lines = text.split("\n")
    numbered = _numbered_figures(figures, fmt)
    start = _check_tags(lines, fmt.tags)
    body = lines[start:]
    for i, line in enumerate(body, start + 1):
        if _XML_ILLEGAL.search(line):
            raise FilingFormatError(
                f"line {i}: a control character Word cannot store: {line!r}"
            )
    tags = {_norm(t): t for t in fmt.tags}  # a tag is written as the office spells it
    section_tags = {_norm(k): v for k, v in fmt.section_tags.items()}

    doc = Document()
    for section in doc.sections:
        section.page_width, section.page_height = Cm(fmt.page_cm[0]), Cm(fmt.page_cm[1])
        for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(section, side, Cm(fmt.margin_cm))
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = fmt.font, Pt(fmt.size_pt)
    normal.paragraph_format.line_spacing = fmt.line_spacing

    def para(text, *, bold=False):
        p = doc.add_paragraph()
        p.add_run(text).bold = bold
        return p

    pending: list[list[str]] = []
    n_tables = 0

    rule_seen = False  # the current table's header rule was read

    def flush_table():
        nonlocal n_tables, rule_seen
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
        rule_seen = False

    words: list[str] = []  # the paragraph being read: wrapped lines join into one
    prefix = ""

    def flush_para():
        nonlocal prefix
        text = plain_text(" ".join(w for w in words if w))
        if text:
            para(prefix + text)
        words.clear()
        prefix = ""

    for raw in body:
        line = raw.rstrip()
        if line.lstrip().startswith(("```", "~~~")):
            raise FilingFormatError("code fences are not allowed in a filing")
        if line.startswith("|"):
            flush_para()
            if (
                len(pending) == 1 and not rule_seen and _TABLE_RULE.match(line)
            ):  # the |---| under the header
                rule_seen = True
                continue
            pending.append(_cells(line))
            continue
        flush_table()
        if not line.strip() or line.strip() == "---":
            flush_para()
            continue
        if _norm(line) in tags:
            flush_para()
            para(tags[_norm(line)])
        elif re.match(r"#+\s", line):
            flush_para()
            title = plain_text(line.lstrip("#").strip())
            para(section_tags.get(_norm(title), title), bold=True)
        elif re.match(r"\s*[-*+] ", line):  # a bullet, nested ones too
            flush_para()
            prefix = fmt.bullet
            words.append(line.lstrip()[2:].strip())
        elif (
            _STARTS_PARA.match(line.lstrip())
            or (
                _weak_kind(line.lstrip())
                and (
                    not words
                    or _ends_clause(words[-1])
                    # the next item after the paragraph's first line (an item) or its last item
                    # line; not after any line, since wrapped prose may start with a reference sign
                    or _next_item(words[0], line.lstrip())
                    or _next_item(
                        next(
                            (
                                w
                                for w in reversed(words)
                                if _weak_kind(w) == _weak_kind(line.lstrip())
                            ),
                            None,
                        ),
                        line.lstrip(),
                    )
                )
            )
            or _BOLD_LINE.fullmatch(line.strip())
            or (prefix and not raw[:1].isspace())  # an unindented line ends a bullet
        ):
            flush_para()
            words.append(line.strip())
        else:
            if not fmt.join_wrapped_lines:
                flush_para()
            words.append(
                line.strip()
            )  # a wrapped line, or an indented bullet continuation
        if _BOLD_LINE.fullmatch(line.strip()):  # a bold line is a heading of its own
            flush_para()
        elif words and (
            raw.rstrip("\r").endswith("  ") or line.endswith("\\")
        ):  # a Markdown hard break
            words[-1] = words[-1].removesuffix("\\").rstrip()
            flush_para()
    flush_para()
    flush_table()

    for n, path in numbered:
        para(fmt.figure_tag.format(n=n)).paragraph_format.keep_with_next = True
        doc.add_picture(str(path), width=Cm(_figure_width_cm(path, fmt)))
        doc.paragraphs[
            -1
        ].paragraph_format.line_spacing = 1  # the figure's own height only

    props = doc.core_properties  # no author, no editor, no comments: offices read these
    props.author = props.last_modified_by = props.comments = ""
    props.title = props.subject = props.keywords = props.category = ""
    props.revision = 1
    props.created = props.modified = datetime.now(timezone.utc).replace(tzinfo=None)
    out_path = Path(out_path)
    doc.save(out_path)
    return WriteReport(path=out_path, tables=n_tables, figures=len(numbered))
