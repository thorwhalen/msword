"""Simple access to docx (Word Doc) elements."""

from msword.base import (
    LocalDocxStore,  # Local files store returning, as values, ``docx.document.Document`` objects.
    LocalDocxTextStore,  # Local files store returning, as values, text extracted from the documents.
    AllLocalFilesDocxStore,  # Like LocalDocxStore but doesn't filter for valid msword extensions.
    AllLocalFilesDocxTextStore,  # Like LocalDocxTextStore but doesn't filter for valid msword extensions.
    # ----------------------------------------------------------------------------------
    # Mapping wrappers (codecs)
    only_files_with_msword_extension,  # Wrap a Mapping to filter for valid msword extensions (.doc and .docx).
    with_bytes_to_text_decoding,  # Wrap a Mapping to decode bytes to text extracted from docx.Document objects
    with_bytes_to_doc_decoding,  # Wrap a Mapping to decode bytes to docx.Document objects.
    with_doc_to_text_decoding,  # Wrap a Mapping to decode docx.Document objects to text.
    bytes_to_doc,  # get a docx.Document instance from bytes content
    get_text_from_docx,  # Get text from docx.Document object
)
from msword.write import (
    write_docx,  # Write a .docx in a filing office's required structure, from restricted Markdown.
    FilingFormat,  # A filing office's rules (tags, section tags, figure/table tags, fonts), as data.
    INPI_2019,  # INPI's notice of February 2019: the default FilingFormat.
    FilingFormatError,  # Raised when a required tag is missing or out of order.
    WriteReport,  # What write_docx wrote: path, tables, figures.
)
from msword.tests.util import test_data_dir, test_data_posix
