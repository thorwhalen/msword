> built 2026-12-24 05:02 UTC from b0330a7 (master) · msword 0.0.11. Details: build_info.json

# index.html.md

# msword

A mapping view of a folder of Word documents: `store[filename]` gives you the text, or the full `docx.Document`, of that file.

```bash
pip install msword
```

- [Quick Start]()
- [LocalDocxTextStore]()
- [LocalDocxStore]()
- [Writing a filing-format .docx]()
- [Package Architecture]()
  - [Main Classes]()
  - [Helper Functions]()
  - [Mapping Wrappers]()
- [Mermaid Graphs]()
- [License]()

---

## Quick Start

For users who just want to extract text from a collection of local MS Word documents, the simplest approach is to use the `LocalDocxTextStore`. The following example demonstrates how to create a text store from a folder containing MS Word files and access the text content of a document:

```python
from msword import LocalDocxTextStore
from msword.tests.util import test_data_dir  # Directory with test data

# Create a text store that extracts and returns text from MS Word documents.
docs_text_content = LocalDocxTextStore(test_data_dir)

# List the available document keys (filtered to valid MS Word files).
print(sorted(docs_text_content))

# Access the text of a specific document.
print(docs_text_content['simple.docx'])
```

For users needing the full `docx.Document` objects for more advanced processing (e.g., modifying document structure, styling, etc.), use the `LocalDocxStore`:

```python
from msword import LocalDocxStore
from msword.tests.util import test_data_dir
import docx

store = LocalDocxStore(test_data_dir)
doc = store['with_doc_extension.doc']
assert isinstance(doc, docx.document.Document)
print(doc.paragraphs[0].text)
```

## LocalDocxTextStore

Local files store returning, as values, text extracted from the documents. Use this when you just want the text contents of the document. If you want more, you’ll need to user `LocalDocxStore` with the appropriate content extractor (i.e. the value_decoder function in a `dol.wrap_kvs` wrapper).

Note: Filters for valid msword extensions (.doc and .docx). To NOT filter for valid extensions, use `AllLocalFilesDocxTextStore` instead.

```python
>>> from msword import LocalDocxTextStore, test_data_dir
>>> import docx
>>> s = LocalDocxTextStore(test_data_dir)
>>> assert {'with_doc_extension.doc', 'simple.docx'}.issubset(s)
>>> v = s['simple.docx']
>>> assert isinstance(v, str)
>>> print(v)
Just a bit of text to show that is works. Another sentence.
This is after a newline.

This is after two newlines.
```

## LocalDocxStore

Local files store returning, as values, docx objects. Note: Filters for valid msword extensions (.doc and .docx). To Note filter for valid extensions, use `AllLocalFilesDocxStore` instead.

```python
>>> from msword import LocalDocxStore, test_data_dir
>>> import docx
>>> s = LocalDocxStore(test_data_dir)
>>> assert {'with_doc_extension.doc', 'simple.docx'}.issubset(s)
>>> v = s['with_doc_extension.doc']
>>> assert isinstance(v, docx.document.Document)
```

What does a `docx.document.Document` have to offer? If you really want to get into it, see here: https://python-docx.readthedocs.io/en/latest/

Meanwhile, we’ll give a few examples here as an amuse-bouche.

```python
>>> ddir = lambda x: set([xx for xx in dir(x) if not xx.startswith('_')])  # to see what an object has
>>> assert ddir(v).issuperset({
...     'add_heading', 'add_page_break', 'add_paragraph', 'add_picture', 'add_section', 'add_table',
...     'core_properties', 'element', 'inline_shapes', 'paragraphs', 'part',
...     'save', 'sections', 'settings', 'styles', 'tables'
... })
```

`paragraphs` is where the main content is, so let’s have a look at what it has.

```python
>>> len(v.paragraphs)
21
>>> paragraph = v.paragraphs[0]
>>> assert ddir(paragraph).issuperset({
...     'add_run', 'alignment', 'clear', 'insert_paragraph_before',
...     'paragraph_format', 'part', 'runs', 'style', 'text'
... })
>>> paragraph.text
'Section 1'
>>> assert ddir(paragraph.style).issuperset({
...     'base_style', 'builtin', 'delete', 'element', 'font', 'hidden', 'locked', 'name', 'next_paragraph_style',
...     'paragraph_format', 'part', 'priority', 'quick_style', 'style_id', 'type', 'unhide_when_used'
... })
>>> paragraph.style.style_id
'Heading1'
>>> paragraph.style.font.color.rgb
RGBColor(0x2f, 0x54, 0x96)
```

You get the point…

If you’re only interested in one particular aspect of the documents, you should your favorite `dol` wrappers to get the store you really want. For example:

```python
>>> from dol import wrap_kvs
>>> ss = wrap_kvs(s, value_decoder=lambda doc: [paragraph.style.style_id for paragraph in doc.paragraphs])
>>> assert ss['with_doc_extension.doc'] == [
...     'Heading1', 'Normal', 'Normal', 'Heading2', 'Normal', 'Normal',
...     'Heading1', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal',
...     'ListParagraph', 'ListParagraph', 'Normal', 'Normal', 'ListParagraph', 'ListParagraph', 'Normal'
... ]
```

The most common use case is probably getting text, not styles, out of a document. It’s so common, that we’ve done the wrapping for you: Just use the already wrapped LocalDocxTextStore store for that purpose.

---

## Writing a filing-format .docx

`msword.write_docx` writes a Word file in the structure a patent office parses, from restricted Markdown (headings, bullets, pipe tables, paragraphs): the office’s tag paragraphs alone on their lines in order, section tags as short bold paragraphs, `[Table n]` / `[Fig n]` tags, figures as opaque images at the end, clean document properties. The office’s rules are data (`FilingFormat`); the default is INPI’s notice of February 2019 (`INPI_2019`).

```python
from msword import write_docx, FilingFormat
report = write_docx("description.md", "filing.docx", figures="figs/")  # figs/fig1.png, fig2.png ...
report.tables, report.figures
```

A missing or out-of-order tag raises `FilingFormatError` before anything is written. `msword.figures` (extra `figures`: Pillow, matplotlib; `dot` for graphviz) makes opaque 1-bit black-and-white PNGs: `flatten(path)`, `dot(source, out)`, `save(fig, out)`.

## Package Architecture

The module is built around a set of core classes and helper functions. Its functionality is entirely defined by the combination of a base file store (from `dol.Files`) and a set of decorators that wrap the store to transform its values.

### Main Classes

- **AllLocalFilesDocxStore** A wrapper around a local file store that returns file contents as `docx.Document` objects. This class does not filter file extensions, meaning that non-MS Word files might cause errors.
- **AllLocalFilesDocxTextStore** Inherits from `AllLocalFilesDocxStore` and applies a text extraction function (`get_text_from_docx`). It returns the concatenated text of all paragraphs in the document.
- **LocalDocxStore** Extends `AllLocalFilesDocxStore` and uses the `only_files_with_msword_extension` decorator to filter out files that do not have valid MS Word extensions (i.e., `.doc` or `.docx`).
- **LocalDocxTextStore** Extends `AllLocalFilesDocxTextStore` and applies the same file filtering as `LocalDocxStore`, ensuring that only valid MS Word files are processed.

### Helper Functions

- **\_extension(k: str)** Splits a filename and returns its extension.
- **has_msword_extension(k: str)** Checks if a filename has a valid MS Word extension (`doc` or `docx`).
- **\_remove_docx_extension(k: str) & \_add_docx_extension(k: str)** Utilities to remove or add the default `.docx` extension to keys.
- **paragraphs_text(doc)** Yields the text from each paragraph of a `docx.Document`.
- **get_text_from_docx(doc, paragraph_sep=’\\n’)** Concatenates all paragraph texts from a document using the specified separator.
- **bytes_to_doc(doc_bytes: bytes)** Converts raw bytes into a `docx.Document` using an in-memory buffer.

### Mapping Wrappers

- **with_bytes_to_doc_decoding** Wraps a mapping to convert byte values into `docx.Document` objects.
- **with_doc_to_text_decoding** Wraps a mapping to convert `docx.Document` objects into text.
- **with_bytes_to_text_decoding** Combines the two above by first converting bytes into a document and then extracting its text.
- **only_files_with_msword_extension** Filters the keys of a store so that only those with valid MS Word extensions are processed.

---

## Mermaid Graphs

### Overall Object Relationships

``

### Mapping Wrappers Pipeline

``

---

## License

This module is distributed under the terms of the MIT license.


# api.html.md

# API reference

| [`msword`](_autosummary/msword.html.md#module-msword)   | Simple access to docx (Word Doc) elements.   |
|-------------------------------------------------------------------------|----------------------------------------------|


# _autosummary/msword.html.md

# msword

Simple access to docx (Word Doc) elements.

### Functions

| [`write_docx`](_autosummary/msword.html.md#msword.write_docx)(source, out_path, \*[, figures, ...])   | Write `out_path` (a .docx) from restricted Markdown.              |
|-----------------------------------------------------------------------------------------------------|-------------------------------------------------------------------|
| `only_files_with_msword_extension`(store)                                                           |                                                                   |
| [`with_bytes_to_text_decoding`](_autosummary/msword.html.md#msword.with_bytes_to_text_decoding)([store, ...])          | Make a Store that is wrapped with the given key/val transformers. |
| [`with_bytes_to_doc_decoding`](_autosummary/msword.html.md#msword.with_bytes_to_doc_decoding)([store, wrapper, ...])  | Make a Store that is wrapped with the given key/val transformers. |
| [`with_doc_to_text_decoding`](_autosummary/msword.html.md#msword.with_doc_to_text_decoding)([store, wrapper, ...])   | Make a Store that is wrapped with the given key/val transformers. |
| `bytes_to_doc`(doc_bytes)                                                                           |                                                                   |
| [`get_text_from_docx`](_autosummary/msword.html.md#msword.get_text_from_docx)(doc[, paragraph_sep])           | Get text from docx.Document object.                               |

### Classes

| [`FilingFormat`](_autosummary/msword.html.md#msword.FilingFormat)([tags, section_tags, ...])            | A filing office's rules for the .docx it parses.                           |
|-----------------------------------------------------------------------------------------------------|----------------------------------------------------------------------------|
| [`WriteReport`](_autosummary/msword.html.md#msword.WriteReport)(path, tables, figures)                 | What [`write_docx()`](_autosummary/msword.html.md#msword.write_docx) wrote.  |
| [`LocalDocxStore`](_autosummary/msword.html.md#msword.LocalDocxStore)(\*args[, delete_func, ...])         | Local files store returning, as values, docx objects.                      |
| [`LocalDocxTextStore`](_autosummary/msword.html.md#msword.LocalDocxTextStore)(\*args[, delete_func, ...])     | Local files store returning, as values, text extracted from the documents. |
| [`AllLocalFilesDocxStore`](_autosummary/msword.html.md#msword.AllLocalFilesDocxStore)(\*args[, delete_func, ...]) | Local files store returning, as values, `docx.document.Document` objects.  |
| [`AllLocalFilesDocxTextStore`](_autosummary/msword.html.md#msword.AllLocalFilesDocxTextStore)(\*args[, ...])          | Local files store returning, as values, text extracted from the documents. |

### Exceptions

| [`FilingFormatError`](_autosummary/msword.html.md#msword.FilingFormatError)   | The draft does not satisfy the filing format (a tag missing or out of order).   |
|----------------------------------------------------------------------|---------------------------------------------------------------------------------|

### *class* msword.AllLocalFilesDocxStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, `docx.document.Document` objects.

#### NOTE
Doesn’t filter for valid msword extensions (.doc and .docx), so could raise errors.
To filter for valid extensions, use LocalDocxStore instead.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### *class* msword.AllLocalFilesDocxTextStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, text extracted from the documents.

#### NOTE
Doesn’t filter for valid msword extensions (.doc and .docx), so could raise errors.
To filter for valid extensions, use LocalDocxTextStore instead.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### *class* msword.FilingFormat(tags=('Description', 'Titre: ', 'Revendications', 'Abrégé'), section_tags=<factory>, table_tag='[Table {n}]', figure_tag='[Fig {n}]', figure_glob='fig\*.png', bullet='– ', font='Arial', size_pt=11, line_spacing=1.5, figure_width_cm=16, table_style='Table Grid', page_cm=(21.0, 29.7), margin_cm=2.5, figure_tag_room_cm=2.0, join_wrapped_lines=False)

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

### *exception* msword.FilingFormatError

Bases: [`ValueError`](https://docs.python.org/3/builtins/exceptions.html#ValueError)

The draft does not satisfy the filing format (a tag missing or out of order).

### *class* msword.LocalDocxStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, docx objects.

#### NOTE
Filters for valid msword extensions (.doc and .docx).
To NOT filter for valid extensions, use AllLocalFilesDocxStore instead.

```pycon
>>> from msword import LocalDocxStore, test_data_dir
>>> import docx
>>> s = LocalDocxStore(test_data_dir)
>>> assert {'with_doc_extension.doc', 'simple.docx'}.issubset(s)
>>> v = s['with_doc_extension.doc']
>>> assert isinstance(v, docx.document.Document)
```

What does a `docx.document.Document` have to offer?
If you really want to get into it, see here: [https://python-docx.readthedocs.io/en/latest/](https://python-docx.readthedocs.io/en/latest/)

Meanwhile, we’ll give a few examples here as an amuse-bouche.

```pycon
>>> ddir = lambda x: set([xx for xx in dir(x) if not xx.startswith('_')])  # to see what an object has
>>> assert ddir(v).issuperset({
...     'add_heading', 'add_page_break', 'add_paragraph', 'add_picture', 'add_section', 'add_table',
...     'core_properties', 'element', 'inline_shapes', 'paragraphs', 'part',
...     'save', 'sections', 'settings', 'styles', 'tables'
... })
```

`paragraphs` is where the main content is, so let’s have a look at what it has.

```pycon
>>> len(v.paragraphs)
21
>>> paragraph = v.paragraphs[0]
>>> assert ddir(paragraph).issuperset({
...     'add_run', 'alignment', 'clear', 'insert_paragraph_before',
...     'paragraph_format', 'part', 'runs', 'style', 'text'
... })
>>> paragraph.text
'Section 1'
>>> assert ddir(paragraph.style).issuperset({
...     'base_style', 'builtin', 'delete', 'element', 'font', 'hidden', 'locked', 'name', 'next_paragraph_style',
...     'paragraph_format', 'part', 'priority', 'quick_style', 'style_id', 'type', 'unhide_when_used'
... })
>>> paragraph.style.style_id
'Heading1'
>>> paragraph.style.font.color.rgb
RGBColor(0x2f, 0x54, 0x96)
```

You get the point…

If you’re only interested in one particular aspect of the documents, you should your favorite
`dol` wrappers to get the store you really want. For example:

```pycon
>>> from dol import wrap_kvs
>>> ss = wrap_kvs(s, value_decoder=lambda doc: [paragraph.style.style_id for paragraph in doc.paragraphs])
>>> assert ss['with_doc_extension.doc'] == [
...     'Heading1', 'Normal', 'Normal', 'Heading2', 'Normal', 'Normal',
...     'Heading1', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal',
...     'ListParagraph', 'ListParagraph', 'Normal', 'Normal', 'ListParagraph', 'ListParagraph', 'Normal'
... ]
```

The most common use case is probably getting text, not styles, out of a document.
It’s so common, that we’ve done the wrapping for you:
Just use the already wrapped LocalDocxTextStore store for that purpose.

#### get(`[d]`k) → D[k] if k in D, else d.  d defaults to None.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### *class* msword.LocalDocxTextStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, text extracted from the documents.
Use this when you just want the text contents of the document.
If you want more, you’ll need to user LocalDocxStore with the appropriate content extractor
(i.e. the value_decoder function in a `dol.wrap_kvs` wrapper).

#### NOTE
Filters for valid msword extensions (.doc and .docx).
To Note filter for valid extensions, use AllLocalFilesDocxTextStore instead.

```pycon
>>> from msword import LocalDocxTextStore, test_data_dir
>>> import docx
>>> s = LocalDocxTextStore(test_data_dir)
>>> assert {'with_doc_extension.doc', 'simple.docx'}.issubset(s)
>>> v = s['simple.docx']
>>> assert isinstance(v, str)
>>> print(v)
Just a bit of text to show that is works. Another sentence.
This is after a newline.

This is after two newlines.
```

#### get(`[d]`k) → D[k] if k in D, else d.  d defaults to None.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### *class* msword.WriteReport(path, tables, figures)

Bases: [`object`](https://docs.python.org/3/builtins/functions.html#object)

What [`write_docx()`](_autosummary/msword.html.md#msword.write_docx) wrote.

### msword.get_text_from_docx(doc, paragraph_sep='\\n')

Get text from docx.Document object.
More precisely, ‘text’ will be the concatenation of the .text attributes of every paragraph.

### msword.with_bytes_to_doc_decoding(store=None, \*, wrapper=None, name=None, key_of_id=None, id_of_key=None, obj_of_data=None, data_of_obj=None, preset=None, postget=None, key_codec=None, value_codec=None, key_encoder=None, key_decoder=None, value_encoder=None, value_decoder=<function bytes_to_doc>, \_\_module_\_=None, outcoming_key_methods=(), outcoming_value_methods=(), ingoing_key_methods=(), ingoing_value_methods=())

Make a Store that is wrapped with the given key/val transformers.

Naming convention:

```default
Morphemes:
    key: outer key
    _id: inner key
    obj: outer value
    data: inner value
Direction:
    decoder: outgoing, backend -> interface (``key_decoder``: _id -> key,
             ``value_decoder``: data -> obj)
    encoder: ingoing, interface -> backend (``key_encoder``: key -> _id,
             ``value_encoder``: obj -> data)
```

The older `Y_of_X` keywords (`key_of_id`, `id_of_key`, `obj_of_data`,
`data_of_obj`) still work but are deprecated since 0.4: they emit a
`DeprecationWarning` naming their replacement, and will be removed in 1.0
([https://github.com/i2mint/dol/issues/92](https://github.com/i2mint/dol/issues/92)).

* **Parameters:**
  * **store** – Store class or instance
  * **name** – Name to give the wrapper class
  * **key_decoder** – The outcoming key transformation function.
    Forms are `k = key_decoder(_id)` or `k = key_decoder(self, _id)`
  * **key_encoder** – The ingoing key transformation function.
    Forms are `_id = key_encoder(k)` or `_id = key_encoder(self, k)`
  * **value_decoder** – The outcoming val transformation function.
    Forms are `obj = value_decoder(data)` or `obj = value_decoder(self, data)`
  * **value_encoder** – The ingoing val transformation function.
    Forms are `data = value_encoder(obj)` or `data = value_encoder(self, obj)`
  * **key_codec** – an object with `encoder` and `decoder`
    attributes (e.g. a `Codec`), setting both directions at once.
  * **value_codec** – an object with `encoder` and `decoder`
    attributes (e.g. a `Codec`), setting both directions at once.
  * **key_of_id** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **id_of_key** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **obj_of_data** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **data_of_obj** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **preset** – 

    A function that is called before doing a `__setitem__`.
    The function is called with both `k` and `v` as inputs, and should output a transformed value.
    The intent use is to do ingoing value transformations conditioned on the key.
    For example, you may want to serialize an object depending on if you’re writing to a
    ‘.csv’, or ‘.json’, or ‘.pickle’ file.

    Forms are `preset(k, obj)` or `preset(self, k, obj)`
  * **postget** – A function that is called after the value `v` for a key `k` is be `__getitem__`.
    The function is called with both `k` and `v` as inputs, and should output a transformed value.
    The intent use is to do outcoming value transformations conditioned on the key.
    We already have `value_decoder` for outcoming value trans, but cannot condition its behavior on k.
    For example, you may want to deserialize the bytes of a ‘.csv’, or ‘.json’, or ‘.pickle’ in different ways.
    Forms are `obj = postget(k, data)` or `obj = postget(self, k, data)`
* **Returns:**
  A key and/or value transformed wrapped (or wrapper) class (or instance).

```pycon
>>> def key_of_id(_id):
...     return _id.upper()
>>> def id_of_key(k):
...     return k.lower()
>>> def obj_of_data(data):
...     return data - 100
>>> def data_of_obj(obj):
...     return obj + 100
>>>
>>> A = wrap_kvs(dict, name='A',
...             key_decoder=key_of_id, key_encoder=id_of_key, value_decoder=obj_of_data, value_encoder=data_of_obj)
>>> a = A()
>>> a['KEY'] = 1
>>> a  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 101}
>>> a['key'] = 2
>>> print(a)  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 102}
>>> a['kEy'] = 3
>>> a  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 103}
>>> list(a)  # but from the point of view of the interface the keys are all upper case
['KEY']
>>> list(a.items())  # and the values are those we put there.
[('KEY', 3)]
>>>
>>> # And now this: Showing how to condition the value transform (like obj_of_data), but conditioned on key.
>>> B = wrap_kvs(dict, name='B', postget=lambda k, v: f'upper {v}' if k[0].isupper() else f'lower {v}')
>>> b = B()
>>> b['BIG'] = 'letters'
>>> b['small'] = 'text'
>>> list(b.items())
[('BIG', 'upper letters'), ('small', 'lower text')]
>>>
>>> # Order of the value transforms: on write, ``preset`` runs first and ``data_of_obj``
>>> # gets its output; on read, ``obj_of_data`` runs first and ``postget`` gets *its* output.
>>> raw = {}
>>> s = wrap_kvs(raw, preset=lambda k, o: ('preset', o), value_encoder=lambda o: ('data_of_obj', o))
>>> s['k'] = 1
>>> raw
{'k': ('data_of_obj', ('preset', 1))}
>>> s = wrap_kvs({'k': 1}, value_decoder=lambda d: ('obj_of_data', d), postget=lambda k, d: ('postget', d))
>>> s['k']
('postget', ('obj_of_data', 1))
>>>
>>> # ``wrap_kvs`` (and ``filt_iter``, ...) are decorators with keyword options, so
>>> # ``functools.partial`` turns one into a reusable wrapper of your own:
>>> from functools import partial
>>> upper_keys = partial(wrap_kvs, key_decoder=str.upper, key_encoder=str.lower)
>>> d = upper_keys({'a': 1})  # wrap an instance...
>>> list(d)
['A']
>>> d['B'] = 2
>>> list(d)
['A', 'B']
>>> UpperDict = upper_keys(dict)  # ...or a class
>>> list(UpperDict(x=1))
['X']
>>> @upper_keys  # ...or use it as a class decorator
... class Shout(dict): ...
>>> list(Shout(y=1))
['Y']
>>>
>>> # Let's try preset and postget. We'll wrap a dict and write the same list of lists object to
>>> # keys ending with .csv, .json, and .pkl, specifying the obvious extension-dependent
>>> # serialization/deserialization we want to associate with it.
>>>
>>> # First, some very simple csv transformation functions
>>> to_csv = lambda LoL: '\\n'.join(map(','.join, map(lambda L: (x for x in L), LoL)))
>>> from_csv = lambda csv: list(map(lambda x: x.split(','), csv.split('\\n')))
>>> LoL = [['a','b','c'],['d','e','f']]
>>> assert from_csv(to_csv(LoL)) == LoL
>>>
>>> import json, pickle
>>>
>>> def preset(k, v):
...     if k.endswith('.csv'):
...         return to_csv(v)
...     elif k.endswith('.json'):
...         return json.dumps(v)
...     elif k.endswith('.pkl'):
...         return pickle.dumps(v)
...     else:
...         return v  # as is
...
...
>>> def postget(k, v):
...     if k.endswith('.csv'):
...         return from_csv(v)
...     elif k.endswith('.json'):
...         return json.loads(v)
...     elif k.endswith('.pkl'):
...         return pickle.loads(v)
...     else:
...         return v  # as is
...
>>> mydict = wrap_kvs(dict, preset=preset, postget=postget)
>>>
>>> obj = [['a','b','c'],['d','e','f']]
>>> d = mydict()
>>> d['foo.csv'] = obj  # store the object as csv
>>> d  # "printing" a dict by-passes the transformations, so we see the data in the "raw" format it is stored in.
{'foo.csv': 'a,b,c\\nd,e,f'}
>>> d['foo.csv']  # but if we actually ask for the data, it deserializes to our original object
[['a', 'b', 'c'], ['d', 'e', 'f']]
>>> d['bar.json'] = obj  # store the object as json
>>> d
{'foo.csv': 'a,b,c\\nd,e,f', 'bar.json': '[["a", "b", "c"], ["d", "e", "f"]]'}
>>> d['bar.json']
[['a', 'b', 'c'], ['d', 'e', 'f']]
>>> d['bar.json'] = {'a': 1, 'b': [1, 2], 'c': 'normal json'}  # let's write a normal json instead.
>>> d
{'foo.csv': 'a,b,c\\nd,e,f', 'bar.json': '{"a": 1, "b": [1, 2], "c": "normal json"}'}
>>> del d['foo.csv']
>>> del d['bar.json']
>>> d['foo.pkl'] = obj  # 'save' obj as pickle
>>> d['foo.pkl']
[['a', 'b', 'c'], ['d', 'e', 'f']]
```

### msword.with_bytes_to_text_decoding(store=None, \*, wrapper=None, name=None, key_of_id=None, id_of_key=None, obj_of_data=None, data_of_obj=None, preset=None, postget=None, key_codec=None, value_codec=None, key_encoder=None, key_decoder=None, value_encoder=None, value_decoder=<dol.util.Pipe object>, \_\_module_\_=None, outcoming_key_methods=(), outcoming_value_methods=(), ingoing_key_methods=(), ingoing_value_methods=())

Make a Store that is wrapped with the given key/val transformers.

Naming convention:

```default
Morphemes:
    key: outer key
    _id: inner key
    obj: outer value
    data: inner value
Direction:
    decoder: outgoing, backend -> interface (``key_decoder``: _id -> key,
             ``value_decoder``: data -> obj)
    encoder: ingoing, interface -> backend (``key_encoder``: key -> _id,
             ``value_encoder``: obj -> data)
```

The older `Y_of_X` keywords (`key_of_id`, `id_of_key`, `obj_of_data`,
`data_of_obj`) still work but are deprecated since 0.4: they emit a
`DeprecationWarning` naming their replacement, and will be removed in 1.0
([https://github.com/i2mint/dol/issues/92](https://github.com/i2mint/dol/issues/92)).

* **Parameters:**
  * **store** – Store class or instance
  * **name** – Name to give the wrapper class
  * **key_decoder** – The outcoming key transformation function.
    Forms are `k = key_decoder(_id)` or `k = key_decoder(self, _id)`
  * **key_encoder** – The ingoing key transformation function.
    Forms are `_id = key_encoder(k)` or `_id = key_encoder(self, k)`
  * **value_decoder** – The outcoming val transformation function.
    Forms are `obj = value_decoder(data)` or `obj = value_decoder(self, data)`
  * **value_encoder** – The ingoing val transformation function.
    Forms are `data = value_encoder(obj)` or `data = value_encoder(self, obj)`
  * **key_codec** – an object with `encoder` and `decoder`
    attributes (e.g. a `Codec`), setting both directions at once.
  * **value_codec** – an object with `encoder` and `decoder`
    attributes (e.g. a `Codec`), setting both directions at once.
  * **key_of_id** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **id_of_key** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **obj_of_data** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **data_of_obj** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **preset** – 

    A function that is called before doing a `__setitem__`.
    The function is called with both `k` and `v` as inputs, and should output a transformed value.
    The intent use is to do ingoing value transformations conditioned on the key.
    For example, you may want to serialize an object depending on if you’re writing to a
    ‘.csv’, or ‘.json’, or ‘.pickle’ file.

    Forms are `preset(k, obj)` or `preset(self, k, obj)`
  * **postget** – A function that is called after the value `v` for a key `k` is be `__getitem__`.
    The function is called with both `k` and `v` as inputs, and should output a transformed value.
    The intent use is to do outcoming value transformations conditioned on the key.
    We already have `value_decoder` for outcoming value trans, but cannot condition its behavior on k.
    For example, you may want to deserialize the bytes of a ‘.csv’, or ‘.json’, or ‘.pickle’ in different ways.
    Forms are `obj = postget(k, data)` or `obj = postget(self, k, data)`
* **Returns:**
  A key and/or value transformed wrapped (or wrapper) class (or instance).

```pycon
>>> def key_of_id(_id):
...     return _id.upper()
>>> def id_of_key(k):
...     return k.lower()
>>> def obj_of_data(data):
...     return data - 100
>>> def data_of_obj(obj):
...     return obj + 100
>>>
>>> A = wrap_kvs(dict, name='A',
...             key_decoder=key_of_id, key_encoder=id_of_key, value_decoder=obj_of_data, value_encoder=data_of_obj)
>>> a = A()
>>> a['KEY'] = 1
>>> a  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 101}
>>> a['key'] = 2
>>> print(a)  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 102}
>>> a['kEy'] = 3
>>> a  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 103}
>>> list(a)  # but from the point of view of the interface the keys are all upper case
['KEY']
>>> list(a.items())  # and the values are those we put there.
[('KEY', 3)]
>>>
>>> # And now this: Showing how to condition the value transform (like obj_of_data), but conditioned on key.
>>> B = wrap_kvs(dict, name='B', postget=lambda k, v: f'upper {v}' if k[0].isupper() else f'lower {v}')
>>> b = B()
>>> b['BIG'] = 'letters'
>>> b['small'] = 'text'
>>> list(b.items())
[('BIG', 'upper letters'), ('small', 'lower text')]
>>>
>>> # Order of the value transforms: on write, ``preset`` runs first and ``data_of_obj``
>>> # gets its output; on read, ``obj_of_data`` runs first and ``postget`` gets *its* output.
>>> raw = {}
>>> s = wrap_kvs(raw, preset=lambda k, o: ('preset', o), value_encoder=lambda o: ('data_of_obj', o))
>>> s['k'] = 1
>>> raw
{'k': ('data_of_obj', ('preset', 1))}
>>> s = wrap_kvs({'k': 1}, value_decoder=lambda d: ('obj_of_data', d), postget=lambda k, d: ('postget', d))
>>> s['k']
('postget', ('obj_of_data', 1))
>>>
>>> # ``wrap_kvs`` (and ``filt_iter``, ...) are decorators with keyword options, so
>>> # ``functools.partial`` turns one into a reusable wrapper of your own:
>>> from functools import partial
>>> upper_keys = partial(wrap_kvs, key_decoder=str.upper, key_encoder=str.lower)
>>> d = upper_keys({'a': 1})  # wrap an instance...
>>> list(d)
['A']
>>> d['B'] = 2
>>> list(d)
['A', 'B']
>>> UpperDict = upper_keys(dict)  # ...or a class
>>> list(UpperDict(x=1))
['X']
>>> @upper_keys  # ...or use it as a class decorator
... class Shout(dict): ...
>>> list(Shout(y=1))
['Y']
>>>
>>> # Let's try preset and postget. We'll wrap a dict and write the same list of lists object to
>>> # keys ending with .csv, .json, and .pkl, specifying the obvious extension-dependent
>>> # serialization/deserialization we want to associate with it.
>>>
>>> # First, some very simple csv transformation functions
>>> to_csv = lambda LoL: '\\n'.join(map(','.join, map(lambda L: (x for x in L), LoL)))
>>> from_csv = lambda csv: list(map(lambda x: x.split(','), csv.split('\\n')))
>>> LoL = [['a','b','c'],['d','e','f']]
>>> assert from_csv(to_csv(LoL)) == LoL
>>>
>>> import json, pickle
>>>
>>> def preset(k, v):
...     if k.endswith('.csv'):
...         return to_csv(v)
...     elif k.endswith('.json'):
...         return json.dumps(v)
...     elif k.endswith('.pkl'):
...         return pickle.dumps(v)
...     else:
...         return v  # as is
...
...
>>> def postget(k, v):
...     if k.endswith('.csv'):
...         return from_csv(v)
...     elif k.endswith('.json'):
...         return json.loads(v)
...     elif k.endswith('.pkl'):
...         return pickle.loads(v)
...     else:
...         return v  # as is
...
>>> mydict = wrap_kvs(dict, preset=preset, postget=postget)
>>>
>>> obj = [['a','b','c'],['d','e','f']]
>>> d = mydict()
>>> d['foo.csv'] = obj  # store the object as csv
>>> d  # "printing" a dict by-passes the transformations, so we see the data in the "raw" format it is stored in.
{'foo.csv': 'a,b,c\\nd,e,f'}
>>> d['foo.csv']  # but if we actually ask for the data, it deserializes to our original object
[['a', 'b', 'c'], ['d', 'e', 'f']]
>>> d['bar.json'] = obj  # store the object as json
>>> d
{'foo.csv': 'a,b,c\\nd,e,f', 'bar.json': '[["a", "b", "c"], ["d", "e", "f"]]'}
>>> d['bar.json']
[['a', 'b', 'c'], ['d', 'e', 'f']]
>>> d['bar.json'] = {'a': 1, 'b': [1, 2], 'c': 'normal json'}  # let's write a normal json instead.
>>> d
{'foo.csv': 'a,b,c\\nd,e,f', 'bar.json': '{"a": 1, "b": [1, 2], "c": "normal json"}'}
>>> del d['foo.csv']
>>> del d['bar.json']
>>> d['foo.pkl'] = obj  # 'save' obj as pickle
>>> d['foo.pkl']
[['a', 'b', 'c'], ['d', 'e', 'f']]
```

### msword.with_doc_to_text_decoding(store=None, \*, wrapper=None, name=None, key_of_id=None, id_of_key=None, obj_of_data=None, data_of_obj=None, preset=None, postget=None, key_codec=None, value_codec=None, key_encoder=None, key_decoder=None, value_encoder=None, value_decoder=<function get_text_from_docx>, \_\_module_\_=None, outcoming_key_methods=(), outcoming_value_methods=(), ingoing_key_methods=(), ingoing_value_methods=())

Make a Store that is wrapped with the given key/val transformers.

Naming convention:

```default
Morphemes:
    key: outer key
    _id: inner key
    obj: outer value
    data: inner value
Direction:
    decoder: outgoing, backend -> interface (``key_decoder``: _id -> key,
             ``value_decoder``: data -> obj)
    encoder: ingoing, interface -> backend (``key_encoder``: key -> _id,
             ``value_encoder``: obj -> data)
```

The older `Y_of_X` keywords (`key_of_id`, `id_of_key`, `obj_of_data`,
`data_of_obj`) still work but are deprecated since 0.4: they emit a
`DeprecationWarning` naming their replacement, and will be removed in 1.0
([https://github.com/i2mint/dol/issues/92](https://github.com/i2mint/dol/issues/92)).

* **Parameters:**
  * **store** – Store class or instance
  * **name** – Name to give the wrapper class
  * **key_decoder** – The outcoming key transformation function.
    Forms are `k = key_decoder(_id)` or `k = key_decoder(self, _id)`
  * **key_encoder** – The ingoing key transformation function.
    Forms are `_id = key_encoder(k)` or `_id = key_encoder(self, k)`
  * **value_decoder** – The outcoming val transformation function.
    Forms are `obj = value_decoder(data)` or `obj = value_decoder(self, data)`
  * **value_encoder** – The ingoing val transformation function.
    Forms are `data = value_encoder(obj)` or `data = value_encoder(self, obj)`
  * **key_codec** – an object with `encoder` and `decoder`
    attributes (e.g. a `Codec`), setting both directions at once.
  * **value_codec** – an object with `encoder` and `decoder`
    attributes (e.g. a `Codec`), setting both directions at once.
  * **key_of_id** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **id_of_key** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **obj_of_data** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **data_of_obj** – deprecated old names of
    key_decoder, key_encoder, value_decoder, value_encoder.
  * **preset** – 

    A function that is called before doing a `__setitem__`.
    The function is called with both `k` and `v` as inputs, and should output a transformed value.
    The intent use is to do ingoing value transformations conditioned on the key.
    For example, you may want to serialize an object depending on if you’re writing to a
    ‘.csv’, or ‘.json’, or ‘.pickle’ file.

    Forms are `preset(k, obj)` or `preset(self, k, obj)`
  * **postget** – A function that is called after the value `v` for a key `k` is be `__getitem__`.
    The function is called with both `k` and `v` as inputs, and should output a transformed value.
    The intent use is to do outcoming value transformations conditioned on the key.
    We already have `value_decoder` for outcoming value trans, but cannot condition its behavior on k.
    For example, you may want to deserialize the bytes of a ‘.csv’, or ‘.json’, or ‘.pickle’ in different ways.
    Forms are `obj = postget(k, data)` or `obj = postget(self, k, data)`
* **Returns:**
  A key and/or value transformed wrapped (or wrapper) class (or instance).

```pycon
>>> def key_of_id(_id):
...     return _id.upper()
>>> def id_of_key(k):
...     return k.lower()
>>> def obj_of_data(data):
...     return data - 100
>>> def data_of_obj(obj):
...     return obj + 100
>>>
>>> A = wrap_kvs(dict, name='A',
...             key_decoder=key_of_id, key_encoder=id_of_key, value_decoder=obj_of_data, value_encoder=data_of_obj)
>>> a = A()
>>> a['KEY'] = 1
>>> a  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 101}
>>> a['key'] = 2
>>> print(a)  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 102}
>>> a['kEy'] = 3
>>> a  # repr is just the base class (dict) repr, so shows "inside" the store (lower case keys and +100)
{'key': 103}
>>> list(a)  # but from the point of view of the interface the keys are all upper case
['KEY']
>>> list(a.items())  # and the values are those we put there.
[('KEY', 3)]
>>>
>>> # And now this: Showing how to condition the value transform (like obj_of_data), but conditioned on key.
>>> B = wrap_kvs(dict, name='B', postget=lambda k, v: f'upper {v}' if k[0].isupper() else f'lower {v}')
>>> b = B()
>>> b['BIG'] = 'letters'
>>> b['small'] = 'text'
>>> list(b.items())
[('BIG', 'upper letters'), ('small', 'lower text')]
>>>
>>> # Order of the value transforms: on write, ``preset`` runs first and ``data_of_obj``
>>> # gets its output; on read, ``obj_of_data`` runs first and ``postget`` gets *its* output.
>>> raw = {}
>>> s = wrap_kvs(raw, preset=lambda k, o: ('preset', o), value_encoder=lambda o: ('data_of_obj', o))
>>> s['k'] = 1
>>> raw
{'k': ('data_of_obj', ('preset', 1))}
>>> s = wrap_kvs({'k': 1}, value_decoder=lambda d: ('obj_of_data', d), postget=lambda k, d: ('postget', d))
>>> s['k']
('postget', ('obj_of_data', 1))
>>>
>>> # ``wrap_kvs`` (and ``filt_iter``, ...) are decorators with keyword options, so
>>> # ``functools.partial`` turns one into a reusable wrapper of your own:
>>> from functools import partial
>>> upper_keys = partial(wrap_kvs, key_decoder=str.upper, key_encoder=str.lower)
>>> d = upper_keys({'a': 1})  # wrap an instance...
>>> list(d)
['A']
>>> d['B'] = 2
>>> list(d)
['A', 'B']
>>> UpperDict = upper_keys(dict)  # ...or a class
>>> list(UpperDict(x=1))
['X']
>>> @upper_keys  # ...or use it as a class decorator
... class Shout(dict): ...
>>> list(Shout(y=1))
['Y']
>>>
>>> # Let's try preset and postget. We'll wrap a dict and write the same list of lists object to
>>> # keys ending with .csv, .json, and .pkl, specifying the obvious extension-dependent
>>> # serialization/deserialization we want to associate with it.
>>>
>>> # First, some very simple csv transformation functions
>>> to_csv = lambda LoL: '\\n'.join(map(','.join, map(lambda L: (x for x in L), LoL)))
>>> from_csv = lambda csv: list(map(lambda x: x.split(','), csv.split('\\n')))
>>> LoL = [['a','b','c'],['d','e','f']]
>>> assert from_csv(to_csv(LoL)) == LoL
>>>
>>> import json, pickle
>>>
>>> def preset(k, v):
...     if k.endswith('.csv'):
...         return to_csv(v)
...     elif k.endswith('.json'):
...         return json.dumps(v)
...     elif k.endswith('.pkl'):
...         return pickle.dumps(v)
...     else:
...         return v  # as is
...
...
>>> def postget(k, v):
...     if k.endswith('.csv'):
...         return from_csv(v)
...     elif k.endswith('.json'):
...         return json.loads(v)
...     elif k.endswith('.pkl'):
...         return pickle.loads(v)
...     else:
...         return v  # as is
...
>>> mydict = wrap_kvs(dict, preset=preset, postget=postget)
>>>
>>> obj = [['a','b','c'],['d','e','f']]
>>> d = mydict()
>>> d['foo.csv'] = obj  # store the object as csv
>>> d  # "printing" a dict by-passes the transformations, so we see the data in the "raw" format it is stored in.
{'foo.csv': 'a,b,c\\nd,e,f'}
>>> d['foo.csv']  # but if we actually ask for the data, it deserializes to our original object
[['a', 'b', 'c'], ['d', 'e', 'f']]
>>> d['bar.json'] = obj  # store the object as json
>>> d
{'foo.csv': 'a,b,c\\nd,e,f', 'bar.json': '[["a", "b", "c"], ["d", "e", "f"]]'}
>>> d['bar.json']
[['a', 'b', 'c'], ['d', 'e', 'f']]
>>> d['bar.json'] = {'a': 1, 'b': [1, 2], 'c': 'normal json'}  # let's write a normal json instead.
>>> d
{'foo.csv': 'a,b,c\\nd,e,f', 'bar.json': '{"a": 1, "b": [1, 2], "c": "normal json"}'}
>>> del d['foo.csv']
>>> del d['bar.json']
>>> d['foo.pkl'] = obj  # 'save' obj as pickle
>>> d['foo.pkl']
[['a', 'b', 'c'], ['d', 'e', 'f']]
```

### msword.write_docx(source, out_path, `*`, figures=None, filing_format=FilingFormat(tags=('Description', 'Titre :', 'Revendications', 'Abrégé'), section_tags={'Technique antérieure et problème technique': 'Technique antérieure', 'Description détaillée de modes de réalisation': 'Description détaillée'}, table_tag='[Table {n}]', figure_tag='[Fig {n}]', figure_glob='fig\*.png', bullet='– ', font='Arial', size_pt=11, line_spacing=1.5, figure_width_cm=16, table_style='Table Grid', page_cm=(21.0, 29.7), margin_cm=2.5, figure_tag_room_cm=2.0, join_wrapped_lines=False))

Write `out_path` (a .docx) from restricted Markdown.

* **Parameters:**
  * **source** ([`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)]) – the Markdown text, or a path (a [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path), or a
    one-line string naming an existing file) to read it from. Everything
    before the first tag line is ignored (front matter, notes); everything
    after it is kept, the abstract’s text included. Code fences are refused.
  * **out_path** ([`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)]) – where to write.
  * **figures** ([`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`None`](https://docs.python.org/3/builtins/constants.html#None), [`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path), [`Iterable`](https://docs.python.org/3/library/collections.abc.html#collections.abc.Iterable)[[`Union`](https://docs.python.org/3/library/typing.html#typing.Union)[[`str`](https://docs.python.org/3/builtins/stdtypes.html#str), [`Path`](https://docs.python.org/3/library/pathlib.html#pathlib.Path)]]]) – image paths, or a folder holding `format.figure_glob` files;
    appended at the end in number order, each after its figure tag.
  * **filing_format** ([`FilingFormat`](_autosummary/msword.write.html.md#msword.write.FilingFormat)) – the office’s rules (default INPI, February 2019).
* **Return type:**
  [`WriteReport`](_autosummary/msword.write.html.md#msword.write.WriteReport)

Returns a [`WriteReport`](_autosummary/msword.html.md#msword.WriteReport). Raises [`FilingFormatError`](_autosummary/msword.html.md#msword.FilingFormatError) before writing
anything when a tag is missing or out of order.

### Modules

| [`base`](_autosummary/msword.base.html.md#module-msword.base)       | Module for Managing Local MS Word Documents                                          |
|--------------------------------------------------------------------------------|--------------------------------------------------------------------------------------|
| [`figures`](_autosummary/msword.figures.html.md#module-msword.figures) | Black-and-white figures for filings: opaque 1-bit PNGs from graphviz or matplotlib.  |
| [`write`](_autosummary/msword.write.html.md#module-msword.write)     | Write a Word file in a filing office's required structure, from restricted Markdown. |


# _autosummary/msword.base.html.md

# msword.base

Module for Managing Local MS Word Documents

This module provides a collection of functions and classes designed to manage
MS Word files stored locally. It leverages the `dol` framework to wrap local
binary file stores and integrates the python-docx library for handling the
content of MS Word documents. The module supports both retrieving full
`docx.Document` objects and extracting plain text from documents.

Main Classes:

> - AllLocalFilesDocxStore:
>   : A wrapper around a local binary store (derived from `dol`’s Files)
>     that returns the content of files as `docx.Document` objects. This class does not
>     filter files by their extension, so it may raise errors if non-MS Word files are encountered.
> - AllLocalFilesDocxTextStore:
>   : Extends AllLocalFilesDocxStore by applying the `get_text_from_docx` function,
>     returning plain text extracted from each document instead of the full document object.
> - LocalDocxStore:
>   : Inherits from AllLocalFilesDocxStore and applies the `only_files_with_msword_extension`
>     filter, ensuring that only files with valid MS Word extensions (‘.doc’ and ‘.docx’) are processed.
>     It returns `docx.Document` objects.
> - LocalDocxTextStore:
>   : Similar to LocalDocxStore, this class extends AllLocalFilesDocxTextStore and filters for
>     valid MS Word files. It returns the extracted text from the documents.

Helper Functions:

> - \_extension(k: str):
>   : Extracts the file extension from a filename (key) by splitting on dots.
> - has_msword_extension(k: str):
>   : Returns True if the key has a recognized MS Word extension (‘.doc’ or ‘.docx’).
> - only_files_with_msword_extension(store):
>   : Filters the keys of a store to include only those with valid MS Word extensions.
> - \_remove_docx_extension(k: str) and \_add_docx_extension(k: str):
>   : Utility functions to remove or add the default ‘.docx’ extension to keys.
> - paragraphs_text(doc):
>   : A generator function that yields the text of each paragraph in a document.
> - get_text_from_docx(doc, paragraph_sep=’

‘):
: > Concatenates the text from all paragraphs in a `docx.Document` object using
  > the specified separator.
  - bytes_to_doc(doc_bytes):
    : Converts a bytes stream to a `docx.Document` object using an in-memory buffer.

The relationships and dependencies between the main objects and helper functions are
illustrated in the following mermaid graph:

```mermaid
flowchart TD
    A[Files]
    B[AllLocalFilesDocxStore]
    C[AllLocalFilesDocxTextStore]
    D[LocalDocxStore]
    E[LocalDocxTextStore]

    A --> B
    B --> C
    B --> D
    C --> E

    subgraph Helper Functions
        F[bytes_to_doc]
        G[get_text_from_docx]
        H[has_msword_extension]
        I[only_files_with_msword_extension]
    end

    F --> B
    G --> C
    H --> I
    I --> D
    I --> E
```

### Functions

| `bytes_to_doc`(doc_bytes)                                                                 |                                                                                    |
|-------------------------------------------------------------------------------------------|------------------------------------------------------------------------------------|
| [`extension_less_keys`](_autosummary/msword.base.html.md#msword.base.extension_less_keys)(store)               | Will filter keys to only include .docx files, and not show that extension in keys. |
| [`get_text_from_docx`](_autosummary/msword.base.html.md#msword.base.get_text_from_docx)(doc[, paragraph_sep]) | Get text from docx.Document object.                                                |
| `has_msword_extension`(k)                                                                 |                                                                                    |
| `only_files_with_msword_extension`(store)                                                 |                                                                                    |
| `paragraphs_text`(doc)                                                                    |                                                                                    |

### Classes

| [`AllLocalFilesDocxStore`](_autosummary/msword.base.html.md#msword.base.AllLocalFilesDocxStore)(\*args[, delete_func, ...])   | Local files store returning, as values, `docx.document.Document` objects.   |
|-------------------------------------------------------------------------------------------------------|-----------------------------------------------------------------------------|
| [`AllLocalFilesDocxTextStore`](_autosummary/msword.base.html.md#msword.base.AllLocalFilesDocxTextStore)(\*args[, ...])            | Local files store returning, as values, text extracted from the documents.  |
| [`LocalDocxStore`](_autosummary/msword.base.html.md#msword.base.LocalDocxStore)(\*args[, delete_func, ...])           | Local files store returning, as values, docx objects.                       |
| [`LocalDocxTextStore`](_autosummary/msword.base.html.md#msword.base.LocalDocxTextStore)(\*args[, delete_func, ...])       | Local files store returning, as values, text extracted from the documents.  |

### *class* msword.base.AllLocalFilesDocxStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, `docx.document.Document` objects.

#### NOTE
Doesn’t filter for valid msword extensions (.doc and .docx), so could raise errors.
To filter for valid extensions, use LocalDocxStore instead.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### *class* msword.base.AllLocalFilesDocxTextStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, text extracted from the documents.

#### NOTE
Doesn’t filter for valid msword extensions (.doc and .docx), so could raise errors.
To filter for valid extensions, use LocalDocxTextStore instead.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### *class* msword.base.LocalDocxStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, docx objects.

#### NOTE
Filters for valid msword extensions (.doc and .docx).
To NOT filter for valid extensions, use AllLocalFilesDocxStore instead.

```pycon
>>> from msword import LocalDocxStore, test_data_dir
>>> import docx
>>> s = LocalDocxStore(test_data_dir)
>>> assert {'with_doc_extension.doc', 'simple.docx'}.issubset(s)
>>> v = s['with_doc_extension.doc']
>>> assert isinstance(v, docx.document.Document)
```

What does a `docx.document.Document` have to offer?
If you really want to get into it, see here: [https://python-docx.readthedocs.io/en/latest/](https://python-docx.readthedocs.io/en/latest/)

Meanwhile, we’ll give a few examples here as an amuse-bouche.

```pycon
>>> ddir = lambda x: set([xx for xx in dir(x) if not xx.startswith('_')])  # to see what an object has
>>> assert ddir(v).issuperset({
...     'add_heading', 'add_page_break', 'add_paragraph', 'add_picture', 'add_section', 'add_table',
...     'core_properties', 'element', 'inline_shapes', 'paragraphs', 'part',
...     'save', 'sections', 'settings', 'styles', 'tables'
... })
```

`paragraphs` is where the main content is, so let’s have a look at what it has.

```pycon
>>> len(v.paragraphs)
21
>>> paragraph = v.paragraphs[0]
>>> assert ddir(paragraph).issuperset({
...     'add_run', 'alignment', 'clear', 'insert_paragraph_before',
...     'paragraph_format', 'part', 'runs', 'style', 'text'
... })
>>> paragraph.text
'Section 1'
>>> assert ddir(paragraph.style).issuperset({
...     'base_style', 'builtin', 'delete', 'element', 'font', 'hidden', 'locked', 'name', 'next_paragraph_style',
...     'paragraph_format', 'part', 'priority', 'quick_style', 'style_id', 'type', 'unhide_when_used'
... })
>>> paragraph.style.style_id
'Heading1'
>>> paragraph.style.font.color.rgb
RGBColor(0x2f, 0x54, 0x96)
```

You get the point…

If you’re only interested in one particular aspect of the documents, you should your favorite
`dol` wrappers to get the store you really want. For example:

```pycon
>>> from dol import wrap_kvs
>>> ss = wrap_kvs(s, value_decoder=lambda doc: [paragraph.style.style_id for paragraph in doc.paragraphs])
>>> assert ss['with_doc_extension.doc'] == [
...     'Heading1', 'Normal', 'Normal', 'Heading2', 'Normal', 'Normal',
...     'Heading1', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal', 'Normal',
...     'ListParagraph', 'ListParagraph', 'Normal', 'Normal', 'ListParagraph', 'ListParagraph', 'Normal'
... ]
```

The most common use case is probably getting text, not styles, out of a document.
It’s so common, that we’ve done the wrapping for you:
Just use the already wrapped LocalDocxTextStore store for that purpose.

#### get(`[d]`k) → D[k] if k in D, else d.  d defaults to None.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### *class* msword.base.LocalDocxTextStore(\*args, delete_func=None, write_open_kwargs=None, write_func=None, atomic=False, \*\*kwargs)

Bases: `Store`

Local files store returning, as values, text extracted from the documents.
Use this when you just want the text contents of the document.
If you want more, you’ll need to user LocalDocxStore with the appropriate content extractor
(i.e. the value_decoder function in a `dol.wrap_kvs` wrapper).

#### NOTE
Filters for valid msword extensions (.doc and .docx).
To Note filter for valid extensions, use AllLocalFilesDocxTextStore instead.

```pycon
>>> from msword import LocalDocxTextStore, test_data_dir
>>> import docx
>>> s = LocalDocxTextStore(test_data_dir)
>>> assert {'with_doc_extension.doc', 'simple.docx'}.issubset(s)
>>> v = s['simple.docx']
>>> assert isinstance(v, str)
>>> print(v)
Just a bit of text to show that is works. Another sentence.
This is after a newline.

This is after two newlines.
```

#### get(`[d]`k) → D[k] if k in D, else d.  d defaults to None.

#### is_valid_key(k, \*args, \_\_name='is_valid_key', \*\*kwargs)

`is_valid_key` on the inner key – see `mk_relative_path_store`.

#### validate_key(k, \*args, \_\_name='validate_key', \*\*kwargs)

`validate_key` on the inner key – see `mk_relative_path_store`.

### msword.base.extension_less_keys(store)

Will filter keys to only include .docx files, and not show that extension in keys.

#### NOTE
Should not be used along with only_files_with_msword_extension;
extension_less_keys already does its own key filtering.

```text
list(store)  # == ['this.docx', 'is.doc', 'an.pdf', 'example.docx']
s = extension_less_keys(store)
list(s)  # # == ['this', 'example']
```

### msword.base.get_text_from_docx(doc, paragraph_sep='\\n')

Get text from docx.Document object.
More precisely, ‘text’ will be the concatenation of the .text attributes of every paragraph.


# _autosummary/msword.figures.html.md

# msword.figures

Black-and-white figures for filings: opaque 1-bit PNGs from graphviz or matplotlib.

Filing offices ask for figures as black-and-white, opaque raster images (no
transparency, no colour, no grey). [`flatten()`](_autosummary/msword.figures.html.md#msword.figures.flatten) converts any image in place;
[`dot()`](_autosummary/msword.figures.html.md#msword.figures.dot) and [`save()`](_autosummary/msword.figures.html.md#msword.figures.save) make a figure from a graphviz source or a matplotlib
figure and flatten it. Needs the `figures` extra (Pillow, matplotlib) and, for
[`dot()`](_autosummary/msword.figures.html.md#msword.figures.dot), the `dot` program of graphviz.

```pycon
>>> flatten("fig1.png")
PosixPath('fig1.png')
```

### Functions

| [`dot`](_autosummary/msword.figures.html.md#msword.figures.dot)(source, out, \*[, dpi, preamble])   | Render graphviz statements (the inside of a digraph) to a flattened PNG at `out`.    |
|------------------------------------------------------------------------------------------|--------------------------------------------------------------------------------------|
| [`flatten`](_autosummary/msword.figures.html.md#msword.figures.flatten)(path, \*[, threshold])          | Rewrite the image at `path` as an opaque 1-bit black-and-white PNG; return the path. |
| [`save`](_autosummary/msword.figures.html.md#msword.figures.save)(fig, out, \*[, dpi])               | Save a matplotlib figure to `out` as a flattened PNG, and close the figure.          |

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


# _autosummary/msword.write.html.md

# msword.write

Write a Word file in a filing office’s required structure, from restricted Markdown.

Patent offices parse the .docx they receive: INPI’s notice for the Open XML format
(February 2019) wants four *tag paragraphs* (`Description`, `Titre :`,
`Revendications`, `Abrégé`) alone on their lines in a fixed order, short bold
paragraphs as section tags, tables and figures introduced by `[Table n]` and
`[Fig n]` tags, figures as opaque raster images at the end, and clean document
properties. Pandoc cannot be told to do that; this module can, and the office’s
rules are *data* ([`FilingFormat`](_autosummary/msword.write.html.md#msword.write.FilingFormat)), so another office is one more value.

```pycon
>>> md = "Description\n\n# Intro\n\nSome text.\n\nTitre :\n\nA title\n\nRevendications\n\n1. A claim.\n\nAbrégé\n\nAn abstract."
>>> report = write_docx(md, "/tmp/filing.docx")
>>> report.tables, report.figures
(0, 0)
```

The Markdown is a small subset: `#` headings, `- `` bullets, pipe tables, paragraphs;
emphasis and code marks are dropped (the office wants plain text). Tags that are missing
or out of order raise :class:`FilingFormatError` before any file is written. Figures are
passed as image paths (or a folder of ``fig<n>.png`); see [`msword.figures`](_autosummary/msword.figures.html.md#module-msword.figures) for
making them black-and-white and opaque.

### Functions

| [`plain_text`](_autosummary/msword.write.html.md#msword.write.plain_text)(text)                                 | Drop Markdown emphasis and code marks, keep the words.   |
|---------------------------------------------------------------------------------------------------|----------------------------------------------------------|
| [`write_docx`](_autosummary/msword.write.html.md#msword.write.write_docx)(source, out_path, \*[, figures, ...]) | Write `out_path` (a .docx) from restricted Markdown.     |

### Classes

| [`FilingFormat`](_autosummary/msword.write.html.md#msword.write.FilingFormat)([tags, section_tags, ...])   | A filing office's rules for the .docx it parses.                          |
|--------------------------------------------------------------------------------------------|---------------------------------------------------------------------------|
| [`WriteReport`](_autosummary/msword.write.html.md#msword.write.WriteReport)(path, tables, figures)        | What [`write_docx()`](_autosummary/msword.write.html.md#msword.write.write_docx) wrote. |

### Exceptions

| [`FilingFormatError`](_autosummary/msword.write.html.md#msword.write.FilingFormatError)   | The draft does not satisfy the filing format (a tag missing or out of order).   |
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

What [`write_docx()`](_autosummary/msword.write.html.md#msword.write.write_docx) wrote.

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
  * **filing_format** ([`FilingFormat`](_autosummary/msword.write.html.md#msword.write.FilingFormat)) – the office’s rules (default INPI, February 2019).
* **Return type:**
  [`WriteReport`](_autosummary/msword.write.html.md#msword.write.WriteReport)

Returns a [`WriteReport`](_autosummary/msword.write.html.md#msword.write.WriteReport). Raises [`FilingFormatError`](_autosummary/msword.write.html.md#msword.write.FilingFormatError) before writing
anything when a tag is missing or out of order.


# about-this-build.html.md

# About this build

This documentation was built on **2026-12-24 05:02 UTC** from commit b0330a7 on branch master, for **msword 0.0.11** (from pyproject.toml).

#### WARNING
The documentation and the package may be misaligned:

- The documented version (0.0.11) is behind the latest release on PyPI (0.0.12): `pip install msword` gives newer code than these docs describe.

## Source

|                     |                                          |
|---------------------|------------------------------------------|
| Commit              | b0330a74bcdd33508c84c425e7b12c4ae687a336 |
| Branch              | master                                   |
| Tags at this commit | none                                     |
| Working tree        | clean                                    |
| Remote              | https://github.com/thorwhalen/msword     |

## Continuous integration

|              |                                                                               |
|--------------|-------------------------------------------------------------------------------|
| Repository   | thorwhalen/msword                                                             |
| Run          | 51513886576                                                                   |
| Ref          | refs/heads/master                                                             |
| Event commit | b0330a74bcdd33508c84c425e7b12c4ae687a336 (in the history of the built commit) |

## Tools

|          |         |
|----------|---------|
| epythet  | 0.2.32  |
| Sphinx   | 9.1.1   |
| docutils | 0.22.4  |
| Python   | 3.12.16 |

## Configuration as resolved

|               |                           |
|---------------|---------------------------|
| theme         | auto (Sphinx theme furo)  |
| accent        | #23691d                   |
| api_generator | autosummary               |
| ignore        | tests/, scrap/, examples/ |
| agent_outputs | true                      |
| aggregates    | md                        |
| ai_artifacts  | true                      |

## Package on PyPI

Latest release: 0.0.12, newer than the documented version (0.0.11).

## Reproduce

```bash
git clone https://github.com/thorwhalen/msword && cd msword
git checkout b0330a74bcdd33508c84c425e7b12c4ae687a336
pip install "epythet==0.2.32"
epythet quickstart . --ignore tests/ scrap/ examples/
```

The same data, for machines: build_info.json (schema version 1).


