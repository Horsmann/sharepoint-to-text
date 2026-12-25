"""Shared per-call settings for document and attachment extraction."""

from dataclasses import dataclass
from enum import Enum
from typing import Literal, TypeVar

from sharepoint2text.parsing.exceptions import InvalidConfigurationError
from sharepoint2text.parsing.extractors.util.zip_bomb import (
    ZipBombLimits,
    _validate_zip_bomb_limits,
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

    Raises:
        InvalidConfigurationError: If max_file_size is negative.
        TypeError: If zip_bomb_limits is neither ZipBombLimits nor None.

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

    def __post_init__(self) -> None:
        """Validate input limits before extraction starts."""
        _validate_zip_bomb_limits(self.zip_bomb_limits)
        if self.max_file_size < 0:
            raise InvalidConfigurationError("max_file_size must be non-negative")


class _Unset(Enum):
    """Distinguish omitted keywords from explicit False, zero and None."""

    DEFAULT = "use options or library defaults"


_UNSET = _Unset.DEFAULT
_DEFAULTS = ExtractionOptions()
_Value = TypeVar("_Value")


def _setting(value: _Value | _Unset, default: _Value) -> _Value:
    """Use the shared setting only when the caller omitted the argument."""
    return default if isinstance(value, _Unset) else value


def _resolve_options(
    options: ExtractionOptions | None,
    *,
    max_file_size: int | _Unset,
    ignore_images: bool | _Unset,
    force_plain_text: bool | _Unset,
    include_attachments: bool | _Unset,
    extract_annotations: bool | _Unset,
    zip_bomb_limits: ZipBombLimits | None | _Unset,
) -> ExtractionOptions:
    """Overlay explicit keywords on shared settings without mutating them."""
    if options is None:
        options = _DEFAULTS
    if not isinstance(options, ExtractionOptions):
        raise TypeError("options must be an ExtractionOptions instance or None")
    return ExtractionOptions(
        max_file_size=_setting(max_file_size, options.max_file_size),
        ignore_images=_setting(ignore_images, options.ignore_images),
        force_plain_text=_setting(force_plain_text, options.force_plain_text),
        include_attachments=_setting(include_attachments, options.include_attachments),
        extract_annotations=_setting(extract_annotations, options.extract_annotations),
        zip_bomb_limits=_setting(zip_bomb_limits, options.zip_bomb_limits),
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
