"""Shared per-call settings for document and attachment extraction."""

from dataclasses import dataclass
from typing import Literal

from sharepoint2text.parsing.exceptions import InvalidConfigurationError
from sharepoint2text.parsing.extractors.util.zip_bomb import (
    ZipBombLimits,
    _validate_zip_bomb_limits,
)

_ArchiveErrorPolicy = Literal["warn", "raise", "raise_after"]


def _validate_archive_errors(archive_errors: _ArchiveErrorPolicy) -> None:
    """Reject invalid archive policies before opening a source."""
    if not isinstance(archive_errors, str):
        raise TypeError("archive_errors must be a string")
    if archive_errors not in ("warn", "raise", "raise_after"):
        raise InvalidConfigurationError(
            "archive_errors must be 'warn', 'raise' or 'raise_after'"
        )


@dataclass(frozen=True, slots=True, kw_only=True)
class ExtractionOptions:
    """Group reusable reader settings without storing them on extracted documents.

    Args:
        max_file_size: Input limit in bytes per file or attachment. Zero disables it.
        ignore_images: Skip image extraction.
        force_plain_text: Treat every input as text regardless of its format.
        include_attachments: Retain attachment records when parsing messages.
        extract_annotations: Include supported annotations in extracted text.
        zip_bomb_limits: Custom ZIP limits, or None for library defaults.
        archive_errors: Use "warn" to log failed archive members, "raise" to
            stop at the first failure, or "raise_after" to report failures after
            yielding successful documents. Batch readers always report failures.

    Raises:
        InvalidConfigurationError: If the size is negative or the archive policy is unknown.
        TypeError: If ZIP limits or the archive policy have the wrong type.

    Example:
        >>> options = ExtractionOptions(ignore_images=True)
        >>> options.include_attachments
        True
    """

    max_file_size: int = 100 * 1024 * 1024  # 100 MiB per input
    ignore_images: bool = False
    force_plain_text: bool = False
    include_attachments: bool = True
    extract_annotations: bool = False
    zip_bomb_limits: ZipBombLimits | None = None
    archive_errors: _ArchiveErrorPolicy = "warn"

    def __post_init__(self) -> None:
        """Validate extraction settings before reading any input."""
        _validate_archive_errors(self.archive_errors)
        _validate_zip_bomb_limits(self.zip_bomb_limits)
        if self.max_file_size < 0:
            raise InvalidConfigurationError("max_file_size must be non-negative")


_DEFAULT_OPTIONS = ExtractionOptions()


def _resolve_options(options: ExtractionOptions | None) -> ExtractionOptions:
    """Return the shared immutable defaults or validate the caller's settings."""
    if options is None:
        return _DEFAULT_OPTIONS
    if not isinstance(options, ExtractionOptions):
        raise TypeError("options must be an ExtractionOptions instance or None")
    return options
