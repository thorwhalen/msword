# msword

Simple access to docx (Word Doc) elements.

### Functions

| [`write_docx`](#msword.write_docx)(source, out_path, \*[, figures, ...])   | Write `out_path` (a .docx) from restricted Markdown.              |
|-----------------------------------------------------------------------------------------------------|-------------------------------------------------------------------|
| `only_files_with_msword_extension`(store)                                                           |                                                                   |
| [`with_bytes_to_text_decoding`](#msword.with_bytes_to_text_decoding)([store, ...])          | Make a Store that is wrapped with the given key/val transformers. |
| [`with_bytes_to_doc_decoding`](#msword.with_bytes_to_doc_decoding)([store, wrapper, ...])  | Make a Store that is wrapped with the given key/val transformers. |
| [`with_doc_to_text_decoding`](#msword.with_doc_to_text_decoding)([store, wrapper, ...])   | Make a Store that is wrapped with the given key/val transformers. |
| `bytes_to_doc`(doc_bytes)                                                                           |                                                                   |
| [`get_text_from_docx`](#msword.get_text_from_docx)(doc[, paragraph_sep])           | Get text from docx.Document object.                               |

### Classes

| [`FilingFormat`](#msword.FilingFormat)([tags, section_tags, ...])            | A filing office's rules for the .docx it parses.                           |
|-----------------------------------------------------------------------------------------------------|----------------------------------------------------------------------------|
| [`WriteReport`](#msword.WriteReport)(path, tables, figures)                 | What [`write_docx()`](#msword.write_docx) wrote.  |
| [`LocalDocxStore`](#msword.LocalDocxStore)(\*args[, delete_func, ...])         | Local files store returning, as values, docx objects.                      |
| [`LocalDocxTextStore`](#msword.LocalDocxTextStore)(\*args[, delete_func, ...])     | Local files store returning, as values, text extracted from the documents. |
| [`AllLocalFilesDocxStore`](#msword.AllLocalFilesDocxStore)(\*args[, delete_func, ...]) | Local files store returning, as values, `docx.document.Document` objects.  |
| [`AllLocalFilesDocxTextStore`](#msword.AllLocalFilesDocxTextStore)(\*args[, ...])          | Local files store returning, as values, text extracted from the documents. |

### Exceptions

| [`FilingFormatError`](#msword.FilingFormatError)   | The draft does not satisfy the filing format (a tag missing or out of order).   |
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

What [`write_docx()`](#msword.write_docx) wrote.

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
  * **filing_format** ([`FilingFormat`](msword.write.html.md#msword.write.FilingFormat)) – the office’s rules (default INPI, February 2019).
* **Return type:**
  [`WriteReport`](msword.write.html.md#msword.write.WriteReport)

Returns a [`WriteReport`](#msword.WriteReport). Raises [`FilingFormatError`](#msword.FilingFormatError) before writing
anything when a tag is missing or out of order.

### Modules

| [`base`](msword.base.html.md#module-msword.base)       | Module for Managing Local MS Word Documents                                          |
|--------------------------------------------------------------------------------|--------------------------------------------------------------------------------------|
| [`figures`](msword.figures.html.md#module-msword.figures) | Black-and-white figures for filings: opaque 1-bit PNGs from graphviz or matplotlib.  |
| [`write`](msword.write.html.md#module-msword.write)     | Write a Word file in a filing office's required structure, from restricted Markdown. |
