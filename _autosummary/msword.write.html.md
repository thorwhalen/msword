# msword.write

Write a Word file in a filing office’s required structure, from restricted Markdown.

Patent offices parse the .docx they receive: INPI’s notice for the Open XML format
(February 2019) wants four *tag paragraphs* (`Description`, `Titre :`,
`Revendications`, `Abrégé`) alone on their lines in a fixed order, short bold
paragraphs as section tags, tables and figures introduced by `[Table n]` and
`[Fig n]` tags, figures as opaque raster images at the end, and clean document
properties. Pandoc cannot be told to do that; this module can, and the office’s
rules are *data* ([`FilingFormat`](#msword.write.FilingFormat)), so another office is one more value.

```pycon
>>> md = "Description\n\n# Intro\n\nSome text.\n\nTitre :\n\nA title\n\nRevendications\n\n1. A claim.\n\nAbrégé\n\nAn abstract."
>>> report = write_docx(md, "/tmp/filing.docx")
>>> report.tables, report.figures
(0, 0)
```

The Markdown is a small subset: `#` headings, `- `` bullets, pipe tables, paragraphs;
emphasis and code marks are dropped (the office wants plain text). Tags that are missing
or out of order raise :class:`FilingFormatError` before any file is written. Figures are
passed as image paths (or a folder of ``fig<n>.png`); see [`msword.figures`](msword.figures.html.md#module-msword.figures) for
making them black-and-white and opaque.

### Functions

| [`plain_text`](#msword.write.plain_text)(text)                                 | Drop Markdown emphasis and code marks, keep the words.   |
|---------------------------------------------------------------------------------------------------|----------------------------------------------------------|
| [`write_docx`](#msword.write.write_docx)(source, out_path, \*[, figures, ...]) | Write `out_path` (a .docx) from restricted Markdown.     |

### Classes

| [`FilingFormat`](#msword.write.FilingFormat)([tags, section_tags, ...])   | A filing office's rules for the .docx it parses.                          |
|--------------------------------------------------------------------------------------------|---------------------------------------------------------------------------|
| [`WriteReport`](#msword.write.WriteReport)(path, tables, figures)        | What [`write_docx()`](#msword.write.write_docx) wrote. |

### Exceptions

| [`FilingFormatError`](#msword.write.FilingFormatError)   | The draft does not satisfy the filing format (a tag missing or out of order).   |
|----------------------------------------------------------------------|---------------------------------------------------------------------------------|

### *class* msword.write.FilingFormat(tags=('Description', 'Titre: ', 'Revendications', 'Abrégé'), section_tags=<factory>, table_tag='[Table {n}]', figure_tag='[Fig {n}]', figure_glob='fig\*.png', bullet='– ', font='Arial', size_pt=11, line_spacing=1.5, figure_width_cm=16, table_style='Table Grid', page_cm=(21.0, 29.7), margin_cm=2.5, figure_tag_room_cm=2.0, join_wrapped_lines=False)

Bases: [`object`](https://docs.python.org/3/builtins/functions.html#object)

A filing office’s rules for the .docx it parses. All fields default to INPI (2019).

`tags`: tag paragraphs, each alone on a line, in this order. `section_tags`:
Markdown heading -> the tag the office recognises (other headings stay short bold
paragraphs). `table_tag` / `figure_tag`: introduce a table / figure (`{n}`).
`figure_glob`: which files of a figure folder are figures, whatever their case
(a folder with none is refused); the number is the first integer in the file name. `page_cm` and `margin_cm`: the page (A4) and its
margins; a figure is scaled to fit the text area (at most `figure_width_cm` wide),
keeping its proportions. `join_wrapped_lines`: join consecutive plain lines into one
paragraph, as Markdown does (a line starting an item still starts its own); off, each
line is its own paragraph, for sources written one line per paragraph.

### *exception* msword.write.FilingFormatError

Bases: [`ValueError`](https://docs.python.org/3/builtins/exceptions.html#ValueError)

The draft does not satisfy the filing format (a tag missing or out of order).

### *class* msword.write.WriteReport(path, tables, figures)

Bases: [`object`](https://docs.python.org/3/builtins/functions.html#object)

What [`write_docx()`](#msword.write.write_docx) wrote.

### msword.write.plain_text(text)

Drop Markdown emphasis and code marks, keep the words.

```pycon
>>> plain_text("a **bold** and *slanted* `code`")
'a bold and slanted code'
```

* **Return type:**
  [`str`](https://docs.python.org/3/builtins/stdtypes.html#str)

### msword.write.write_docx(source, out_path, `*`, figures=None, filing_format=FilingFormat(tags=('Description', 'Titre :', 'Revendications', 'Abrégé'), section_tags={'Technique antérieure et problème technique': 'Technique antérieure', 'Description détaillée de modes de réalisation': 'Description détaillée'}, table_tag='[Table {n}]', figure_tag='[Fig {n}]', figure_glob='fig\*.png', bullet='– ', font='Arial', size_pt=11, line_spacing=1.5, figure_width_cm=16, table_style='Table Grid', page_cm=(21.0, 29.7), margin_cm=2.5, figure_tag_room_cm=2.0, join_wrapped_lines=False))

Write `out_path` (a .docx) from restricted Markdown.

* **Parameters:**
  * **source** ([`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)]) – the Markdown text, or a path (a [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path), or a
    one-line string naming an existing file) to read it from. Everything
    before the first tag line is ignored (front matter, notes); everything
    after it is kept, the abstract’s text included. Code fences are refused.
  * **out_path** ([`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)]) – where to write.
  * **figures** ([`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`None`](https://docs.python.org/3/builtins/constants.html#None), [`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path), [`Iterable`](https://docs.python.org/3/library/collections.abc.html#collections.abc.Iterable)[[`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)]]]) – image paths, or a folder holding `format.figure_glob` files;
    appended at the end in number order, each after its figure tag.
  * **filing_format** ([`FilingFormat`](#msword.write.FilingFormat)) – the office’s rules (default INPI, February 2019).
* **Return type:**
  [`WriteReport`](#msword.write.WriteReport)

Returns a [`WriteReport`](#msword.write.WriteReport). Raises [`FilingFormatError`](#msword.write.FilingFormatError) before writing
anything when a tag is missing or out of order.
