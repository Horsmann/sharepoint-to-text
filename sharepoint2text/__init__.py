"""Extract content from SharePoint file formats into one normalized model."""

from sharepoint2text._api import (
    BatchFileResult,
    __version__,
    is_supported_file,
    read_bytes,
    read_file,
    read_many,
)
from sharepoint2text.parsing.exceptions import (
    ExtractionError,
    ExtractionFailedError,
    ExtractionFileEncryptedError,
    ExtractionFileFormatNotSupportedError,
    ExtractionFileTooLargeError,
    ExtractionLegacyMicrosoftParsingError,
    ExtractionPathTraversalError,
    ExtractionZipBombError,
    InvalidConfigurationError,
)
from sharepoint2text.parsing.extractors.util.zip_bomb import (
    ZipBombLimits,
)
from sharepoint2text.parsing.mime_types import supported_mime_types
from sharepoint2text.parsing.models import (
    Annotation,
    Attachment,
    ContentUnit,
    DocumentMetadata,
    ExtractedDocument,
    ImageAsset,
    SourceMetadata,
    Table,
    TableOfContents,
    TocEntry,
    document_from_dict,
    document_from_json,
    document_to_dict,
    document_to_json,
    render_markdown,
)
from sharepoint2text.parsing.options import ExtractionOptions
from sharepoint2text.parsing.router import supported_extensions

__all__ = [
    "Annotation",
    "Attachment",
    "BatchFileResult",
    "ContentUnit",
    "DocumentMetadata",
    "ExtractedDocument",
    "ExtractionError",
    "ExtractionFailedError",
    "ExtractionFileEncryptedError",
    "ExtractionFileFormatNotSupportedError",
    "ExtractionFileTooLargeError",
    "ExtractionLegacyMicrosoftParsingError",
    "ExtractionOptions",
    "ExtractionPathTraversalError",
    "ExtractionZipBombError",
    "ImageAsset",
    "InvalidConfigurationError",
    "SourceMetadata",
    "Table",
    "TableOfContents",
    "TocEntry",
    "ZipBombLimits",
    "__version__",
    "document_from_dict",
    "document_from_json",
    "document_to_dict",
    "document_to_json",
    "is_supported_file",
    "read_bytes",
    "read_file",
    "read_many",
    "render_markdown",
    "supported_extensions",
    "supported_mime_types",
]
