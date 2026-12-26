"""Shared per-call settings for document and attachment extraction."""

import sys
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


def _validate_byte_limit(name: str, value: int) -> None:
    """Accept integer byte counts, including zero to disable a limit."""
    if not isinstance(value, int) or isinstance(value, bool):
        raise TypeError(f"{name} must be an integer")
    if value < 0:
        raise InvalidConfigurationError(f"{name} must be non-negative")


@dataclass(frozen=True, slots=True, kw_only=True)
class ExtractionOptions:
    """Group reusable reader settings without storing them on extracted documents.

    Args:
        max_file_size: Input limit in bytes per file or attachment. Zero disables it.
        pdf_decompression_limit: PDF stream limit in bytes. None preserves the
            active pypdf settings. Zero disables these limits for trusted inputs.
        include_images: Extract images when supported by the format.
        force_plain_text: Treat every input as text regardless of its format.
        include_attachments: Retain attachment records when parsing messages.
        annotations_in_text: Append supported annotations to text. Structured
            annotation records remain available either way.
        zip_bomb_limits: Custom ZIP limits, or None for library defaults.
        archive_errors: Use "warn" to log failed archive members, "raise" to
            stop at the first failure, or "raise_after" to report failures after
            yielding successful documents. Batch readers always report failures.

    Raises:
        InvalidConfigurationError: If a limit is out of range or the archive policy is unknown.
        TypeError: If a setting has the wrong type.

    Example:
        >>> options = ExtractionOptions(include_images=False)
        >>> options.include_attachments
        True
    """

    max_file_size: int = 100 * 1024 * 1024  # 100 MiB per input
    pdf_decompression_limit: int | None = None
    include_images: bool = True
    force_plain_text: bool = False
    include_attachments: bool = True
    annotations_in_text: bool = False
    zip_bomb_limits: ZipBombLimits | None = None
    archive_errors: _ArchiveErrorPolicy = "warn"

    def __post_init__(self) -> None:
        """Validate extraction settings before reading any input."""
        _validate_archive_errors(self.archive_errors)
        _validate_zip_bomb_limits(self.zip_bomb_limits)
        _validate_byte_limit("max_file_size", self.max_file_size)
        if self.pdf_decompression_limit is not None:
            _validate_byte_limit(
                "pdf_decompression_limit", self.pdf_decompression_limit
            )
            if self.pdf_decompression_limit > sys.maxsize:
                raise InvalidConfigurationError(
                    f"pdf_decompression_limit must not exceed {sys.maxsize}"
                )
        for name in (
            "include_images",
            "force_plain_text",
            "include_attachments",
            "annotations_in_text",
        ):
            if not isinstance(getattr(self, name), bool):
                raise TypeError(f"{name} must be a boolean")


_DEFAULT_OPTIONS = ExtractionOptions()


def _resolve_options(options: ExtractionOptions | None) -> ExtractionOptions:
    """Return the shared immutable defaults or validate the caller's settings."""
    if options is None:
        return _DEFAULT_OPTIONS
    if not isinstance(options, ExtractionOptions):
        raise TypeError("options must be an ExtractionOptions instance or None")
    return options
