"""Simple access to docx (Word Doc) elements."""

from msword.write import (
    write_docx,  # Write a .docx in a filing office's required structure, from restricted Markdown.
    FilingFormat,  # A filing office's rules (tags, section tags, figure/table tags, fonts), as data.
    INPI_2019,  # INPI's notice of February 2019: the default FilingFormat.
    FilingFormatError,  # Raised when a required tag is missing or out of order.
    WriteReport,  # What write_docx wrote: path, tables, figures.
)

# The stores need ``dol`` and the test helpers read the package's data: both are imported
# on first use, so that ``import msword`` (and ``write_docx``) stays light.
_LAZY = {
    "LocalDocxStore": "msword.base",  # Local files store returning, as values, ``docx.document.Document`` objects.
    "LocalDocxTextStore": "msword.base",  # Local files store returning, as values, text extracted from the documents.
    "AllLocalFilesDocxStore": "msword.base",  # Like LocalDocxStore but doesn't filter for valid msword extensions.
    "AllLocalFilesDocxTextStore": "msword.base",  # Like LocalDocxTextStore but doesn't filter for valid msword extensions.
    "only_files_with_msword_extension": "msword.base",  # Wrap a Mapping to filter for valid msword extensions (.doc and .docx).
    "with_bytes_to_text_decoding": "msword.base",  # Wrap a Mapping to decode bytes to text extracted from docx.Document objects
    "with_bytes_to_doc_decoding": "msword.base",  # Wrap a Mapping to decode bytes to docx.Document objects.
    "with_doc_to_text_decoding": "msword.base",  # Wrap a Mapping to decode docx.Document objects to text.
    "bytes_to_doc": "msword.base",  # get a docx.Document instance from bytes content
    "get_text_from_docx": "msword.base",  # Get text from docx.Document object
    "test_data_dir": "msword.tests.util",
    "test_data_posix": "msword.tests.util",
}

__all__ = [
    "write_docx",
    "FilingFormat",
    "INPI_2019",
    "FilingFormatError",
    "WriteReport",
    *_LAZY,
]


def __getattr__(name):
    from importlib import import_module

    if name in ("base", "tests"):
        return import_module(f"msword.{name}")
    if name not in _LAZY:
        raise AttributeError(f"module 'msword' has no attribute {name!r}")
    value = globals()[name] = getattr(import_module(_LAZY[name]), name)
    return value


def __dir__():
    return sorted({*globals(), *__all__})
