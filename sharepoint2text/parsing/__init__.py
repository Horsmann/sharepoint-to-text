"""Parsing and extraction utilities for sharepoint2text."""

from sharepoint2text.parsing.exceptions import (
    ArchiveExtractionError,
    ArchiveMemberFailure,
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
from sharepoint2text.parsing.router import is_supported_file

__all__ = [
    "ArchiveExtractionError",
    "ArchiveMemberFailure",
    "ExtractionError",
    "ExtractionFailedError",
    "ExtractionFileEncryptedError",
    "ExtractionFileFormatNotSupportedError",
    "ExtractionFileTooLargeError",
    "ExtractionLegacyMicrosoftParsingError",
    "ExtractionPathTraversalError",
    "ExtractionZipBombError",
    "InvalidConfigurationError",
    "is_supported_file",
]
