"""
Implement the package's extraction entry points.

A Python library for extracting plain text content from files typically found
in SharePoint repositories. Supports both modern Office Open XML formats and
legacy binary formats, plus PDF documents.
"""

import errno
import glob
import io
import logging
import os
import sys
import threading
from contextlib import contextmanager
from dataclasses import dataclass
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path, PurePosixPath
from typing import BinaryIO, Callable, Generator, Iterator, Literal, TypeVar

from sharepoint2text.parsing.exceptions import (
    ArchiveExtractionError,
    ExtractionError,
    ExtractionFailedError,
    ExtractionFileFormatNotSupportedError,
    ExtractionFileTooLargeError,
    InvalidConfigurationError,
)
from sharepoint2text.parsing.extractors.util.zip_bomb import (
    ZipBombLimits,
    _zip_bomb_limits_scope,
)
from sharepoint2text.parsing.mime_types import _file_type_from_mime
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.parsing.options import (
    _UNSET,
    ExtractionOptions,
    _ArchiveErrorPolicy,
    _resolve_options,
    _Unset,
    _validate_archive_errors,
)
from sharepoint2text.parsing.router import (
    _COMPOUND_EXTENSIONS,
    ExtractorFunction,
    _get_extractor,
    _is_archive_file_type,
    _resolve_file_type,
    is_supported_file,
)

logger = logging.getLogger(__name__)

_T = TypeVar("_T")
_BatchErrorPolicy = Literal["continue", "raise"]

# Fall back to a second path check at lazy open on platforms without O_NOFOLLOW.
_NO_FOLLOW = getattr(os, "O_NOFOLLOW", 0)

# Default pypdf decompression limit (bytes). pypdf uses 75 MB internally.
_PYPDF_DEFAULT_DECOMPRESSION_LIMIT = 75_000_000

# Sentinel value to effectively disable pypdf limits.  pypdf checks
# lengths against configured limits, so any stream smaller than this passes. We cannot
# use ``0`` because that would make *every* stream exceed the limit.
# ``sys.maxsize`` is the platform's ``ssize_t`` max, accepted by zlib.
_PYPDF_NO_LIMIT = sys.maxsize

_PYPDF_LIMIT_ATTRIBUTES = (
    "zlib_maximum_output_length",
    "lzw_maximum_output_length",
    "run_length_maximum_output_length",
    "jbig2_maximum_output_length",
    "maximum_declared_stream_length",
    "array_based_stream_maximum_output_length",
)

# Preserve serialized PDF extraction and reentrant scopes while pypdf's
# configuration API isolates overrides to the current execution context.
_PYPDF_LIMIT_LOCK = threading.RLock()


@dataclass(slots=True)
class _BatchStatistics:
    """Track progress for one lazy folder extraction."""

    files_found: int = 0
    documents_extracted: int = 0
    files_skipped: int = 0


@dataclass(frozen=True, slots=True)
class _InMemoryExtractionPlan:
    """Describe validated routing for one in-memory extraction."""

    extractor: ExtractorFunction
    resolved_file_type: str
    virtual_path: str


def _pypdf_limit_target(max_file_size: int) -> int | None:
    """Return the pypdf override required for one extraction call.

    Args:
        max_file_size: User-supplied input size limit in bytes. Zero disables
            the limit.

    Returns:
        The context-local pypdf limit to apply, or ``None`` to retain pypdf's
        existing defaults.
    """
    if max_file_size == 0:
        return _PYPDF_NO_LIMIT
    if max_file_size > _PYPDF_DEFAULT_DECOMPRESSION_LIMIT:
        return max_file_size
    return None


@contextmanager
def _pypdf_limits_scope(max_file_size: int) -> Iterator[None]:
    """Temporarily adjust and then restore pypdf decompression limits.

    Args:
        max_file_size: User-supplied input size limit in bytes. Zero disables
            pypdf's decompression limits for the duration of this scope.

    Yields:
        Control while the per-call pypdf limits are active.
    """
    from pypdf import apply_configuration  # noqa: PLC0415

    target = _pypdf_limit_target(max_file_size)
    overrides = (
        {attribute: target for attribute in _PYPDF_LIMIT_ATTRIBUTES}
        if target is not None
        else {}
    )
    with _PYPDF_LIMIT_LOCK, apply_configuration(None, **overrides):
        yield


try:
    __version__ = version("sharepoint-to-text")
except PackageNotFoundError:  # pragma: no cover
    __version__ = "unknown"


@dataclass(frozen=True, slots=True)
class BatchFileResult:
    """Report the outcome of one selected file processed by ``read_many``.

    Attributes:
        path: Path of the selected top-level file.
        documents_extracted: Number of documents yielded before completion or
            a recoverable failure.
        error: Recoverable extraction or I/O error, or ``None`` on success.
            For partial archives, ``ArchiveExtractionError.failures`` identifies
            each failed member in encounter order.

    Example:
        >>> from pathlib import Path, PurePosixPath
        >>> result = BatchFileResult(Path("report.pdf"), 1)
        >>> result.succeeded
        True
    """

    path: Path
    documents_extracted: int
    error: Exception | None = None

    def __post_init__(self) -> None:
        """Reject a negative extracted-document count.

        Raises:
            ValueError: If ``documents_extracted`` is negative.
        """
        if self.documents_extracted < 0:
            raise ValueError("documents_extracted must be non-negative")

    @property
    def succeeded(self) -> bool:
        """Return whether the selected file completed without a recoverable error.

        Returns:
            ``True`` when ``error`` is ``None``.
        """
        return self.error is None


def _iterate_with_zip_bomb_limits(
    iterator: Iterator[_T],
    limits: ZipBombLimits | None,
) -> Generator[_T, None, None]:
    """Advance an iterator under isolated ZIP-bomb limits.

    Each iterator step leaves the scope before yielding control to the caller.
    This ensures a suspended generator cannot expose its relaxed limits to
    another extraction running in the same thread or task.

    Args:
        iterator: Underlying extractor iterator to advance.
        limits: Per-call ZIP-bomb limits, or ``None`` for library defaults.

    Yields:
        Values produced by the underlying iterator.

    Raises:
        TypeError: If ``limits`` is neither ``None`` nor ``ZipBombLimits``.
    """
    try:
        while True:
            with _zip_bomb_limits_scope(limits):
                try:
                    value = next(iterator)
                except StopIteration:
                    return
            yield value
    finally:
        close = getattr(iterator, "close", None)
        if callable(close):
            with _zip_bomb_limits_scope(limits):
                close()


def _iterate_with_pypdf_limits(
    iterator: Iterator[_T], max_file_size: int
) -> Generator[_T, None, None]:
    """Advance a PDF iterator under isolated pypdf limits.

    Args:
        iterator: Underlying PDF extractor iterator to advance.
        max_file_size: Per-call limit used to configure pypdf.

    Yields:
        Values produced by the PDF extractor after restoring configured limits.
    """
    try:
        while True:
            with _pypdf_limits_scope(max_file_size):
                try:
                    value = next(iterator)
                except StopIteration:
                    return
            yield value
    finally:
        close = getattr(iterator, "close", None)
        if callable(close):
            with _pypdf_limits_scope(max_file_size):
                close()


def read_many(
    folder_path: str | Path,
    suffixes: list[str] | None = None,
    *,
    extract_all_supported: bool = False,
    max_file_size: int | _Unset = _UNSET,
    ignore_images: bool | _Unset = _UNSET,
    force_plain_text: bool | _Unset = _UNSET,
    include_attachments: bool | _Unset = _UNSET,
    extract_annotations: bool | _Unset = _UNSET,
    recursive: bool = True,
    errors: _BatchErrorPolicy = "continue",
    on_file_result: Callable[[BatchFileResult], None] | None = None,
    zip_bomb_limits: ZipBombLimits | None | _Unset = _UNSET,
    options: ExtractionOptions | None = None,
) -> Iterator[ExtractedDocument]:
    """
    Extract content from multiple files in a folder.

    Traverses a folder (optionally recursively) and extracts content from files
    matching the specified suffixes, or all supported files if extract_all_supported
    is True. Skip symbolic links, including a linked root folder, with a warning.

    Args:
        folder_path: Path to the folder to traverse.
        suffixes: List of file suffixes to extract (e.g., [".docx", ".pdf"]).
                 Suffixes should include the leading dot.
                 Required if extract_all_supported is False.
        extract_all_supported: If True, extract all files with supported formats,
            without a suffix filter. When combined with
            ``force_plain_text=True``, extract every regular file. Default is False.
        max_file_size: Maximum file size in bytes (default: 100MB).
                      Set to 0 to disable size checking.
        ignore_images: If True, skip image extraction. Image records and
            image-derived metadata are unavailable. Default is False.
        force_plain_text: If True, treat selected files as plain text, including
            files with unknown extensions in ``extract_all_supported`` mode.
        include_attachments: If False, skip email attachment extraction.
        extract_annotations: If True, include supported document comments,
            speaker notes and cell comments in text, including in archives. DOCX
            comments follow the complete document text, including headings.
        recursive: If True, traverse subdirectories recursively. Default is True.
        errors: On a selected file's extraction or I/O failure, log its path
            and reason. The default ``"continue"`` logs a warning and moves on.
            ``"raise"`` logs an error and re-raises the original exception after
            reporting the failure to the callback. Earlier results remain valid.
            For archives, "continue" processes all supported members and reports
            failures together. "raise" stops at the first failed member.
        on_file_result: Optional callback invoked once after each selected file
            completes or encounters a recoverable extraction/I/O error. The
            callback receives its path, document count, and error. Callback
            exceptions stop iteration.
        zip_bomb_limits: ZIP-bomb limits for each selected file. When ``None``,
            enforce the library defaults independently for every file.
        options: Shared extraction settings. Explicit arguments override individual
            settings. Omit both to use the library defaults.

    Returns:
        A lazy iterator of normalized documents from successfully extracted files.

    Raises:
        InvalidConfigurationError: If ``errors`` is unsupported, the file size
            limit is negative, or both or neither selection modes are supplied.
        ExtractionError: If extraction fails with ``errors="raise"``.
        OSError: If reading a selected file fails with ``errors="raise"``.
        NotADirectoryError: If folder_path is not a directory.
        FileNotFoundError: If folder_path does not exist.
        TypeError: If a supplied callback is not callable or ``errors``,
            ``options`` or ``zip_bomb_limits`` has an invalid type.

    Example:
        >>> import sharepoint2text
        >>> # Extract only Word and PDF files
        >>> for result in sharepoint2text.read_many("/path/to/folder", [".docx", ".pdf"]):
        ...     print(f"{result.source.path}: {len(result.full_text)} chars")
        >>> # Extract all supported file types
        >>> for result in sharepoint2text.read_many("/path/to/folder", extract_all_supported=True):
        ...     print(result.full_text)
    """
    options = _resolve_options(
        options,
        max_file_size=max_file_size,
        ignore_images=ignore_images,
        force_plain_text=force_plain_text,
        include_attachments=include_attachments,
        extract_annotations=extract_annotations,
        zip_bomb_limits=zip_bomb_limits,
    )
    if not isinstance(errors, str):
        raise TypeError("errors must be a string")
    if errors not in ("continue", "raise"):
        raise InvalidConfigurationError("errors must be 'continue' or 'raise'")
    if on_file_result is not None and not callable(on_file_result):
        raise TypeError("on_file_result must be callable or None")
    folder = Path(folder_path)
    if _skip_symbolic_link(folder):
        return iter(())
    if not folder.exists():
        raise FileNotFoundError(f"Folder not found: {folder_path}")
    if not folder.is_dir():
        raise NotADirectoryError(f"Path is not a directory: {folder_path}")

    has_suffixes = suffixes is not None and len(suffixes) > 0
    if has_suffixes and extract_all_supported:
        raise InvalidConfigurationError(
            "Cannot specify both 'suffixes' and 'extract_all_supported=True'. "
            "Use either suffixes to filter specific file types, or "
            "extract_all_supported=True to extract all supported formats."
        )

    if not has_suffixes and not extract_all_supported:
        raise InvalidConfigurationError(
            "Must specify either 'suffixes' (list of file extensions to extract) "
            "or 'extract_all_supported=True' to extract all supported formats."
        )

    normalized_suffixes = _normalize_suffixes(suffixes if has_suffixes else None)
    return _iter_many(
        folder,
        normalized_suffixes,
        extract_all_supported=extract_all_supported,
        options=options,
        recursive=recursive,
        errors=errors,
        on_file_result=on_file_result,
    )


def _normalize_suffixes(suffixes: list[str] | None) -> set[str]:
    """Return lower-case suffixes with a leading dot.

    Args:
        suffixes: User-provided suffix filters, or ``None``.

    Returns:
        Normalized suffix filters.
    """
    normalized_suffixes: set[str] = set()
    for suffix in suffixes or []:
        normalized = suffix.strip().lower()
        normalized_suffixes.add(
            normalized if normalized.startswith(".") else f".{normalized}"
        )
    return normalized_suffixes


def _iter_many(
    folder: Path,
    normalized_suffixes: set[str],
    *,
    extract_all_supported: bool,
    recursive: bool,
    errors: _BatchErrorPolicy,
    on_file_result: Callable[[BatchFileResult], None] | None,
    options: ExtractionOptions,
) -> Iterator[ExtractedDocument]:
    """Yield documents from a validated folder extraction request."""
    statistics = _BatchStatistics()
    logger.info(
        "Starting batch extraction",
        extra={
            "recursive": recursive,
            "extract_all_supported": extract_all_supported,
        },
    )
    for file_path in _iter_folder_files(folder, recursive=recursive):
        statistics.files_found += 1
        if not _should_process_file(
            file_path,
            normalized_suffixes,
            extract_all_supported=extract_all_supported,
            force_plain_text=options.force_plain_text,
        ):
            statistics.files_skipped += 1
            continue
        yield from _iter_batch_file(
            file_path,
            statistics,
            options=options,
            errors=errors,
            on_file_result=on_file_result,
        )
    logger.info(
        "Batch extraction complete",
        extra={
            "files_found": statistics.files_found,
            "documents_extracted": statistics.documents_extracted,
            "files_skipped": statistics.files_skipped,
        },
    )


def _skip_symbolic_link(path: Path, *, warn: bool = True) -> bool:
    """Check the input entry itself, including links with missing targets."""
    if not path.is_symlink():
        return False
    if warn:
        logger.warning("Skipping symbolic link %r", str(path))
    return True


def _iter_folder_files(
    folder: Path, *, recursive: bool, warn_links: bool = True
) -> Iterator[Path]:
    """List one directory at a time so links are skipped before descent."""
    pending = [folder]
    while pending:
        directory = pending.pop()
        if _skip_symbolic_link(directory, warn=warn_links):
            continue
        children: list[Path] = []
        for name in glob.iglob("*", root_dir=directory):
            path = directory / name
            if _skip_symbolic_link(path, warn=warn_links):
                continue
            if path.is_dir():
                if recursive:
                    children.append(path)
            else:
                yield path
        pending.extend(reversed(children))


def _should_process_file(
    file_path: Path,
    normalized_suffixes: set[str],
    *,
    extract_all_supported: bool,
    force_plain_text: bool,
) -> bool:
    """Return whether a discovered file matches the batch selection."""
    if extract_all_supported:
        supported = force_plain_text or is_supported_file(str(file_path))
        if not supported:
            logger.debug("Skipping unsupported file")
        return supported
    path_lower = str(file_path).lower()
    return any(path_lower.endswith(suffix) for suffix in normalized_suffixes)


def _iter_batch_file(
    file_path: Path,
    statistics: _BatchStatistics,
    *,
    errors: _BatchErrorPolicy,
    on_file_result: Callable[[BatchFileResult], None] | None,
    options: ExtractionOptions,
) -> Iterator[ExtractedDocument]:
    """Yield one selected file's documents while recording recoverable failures."""
    logger.debug("Selected batch file", extra={"file_index": statistics.files_found})
    documents_extracted = 0
    try:
        for result in read_file(
            file_path,
            max_file_size=options.max_file_size,
            ignore_images=options.ignore_images,
            force_plain_text=options.force_plain_text,
            include_attachments=options.include_attachments,
            extract_annotations=options.extract_annotations,
            zip_bomb_limits=options.zip_bomb_limits,
            archive_errors="raise" if errors == "raise" else "raise_after",
        ):
            documents_extracted += 1
            statistics.documents_extracted += 1
            yield result
    except (ExtractionError, OSError) as error:
        _record_batch_failure(
            file_path,
            statistics,
            documents_extracted=documents_extracted,
            error=error,
            errors=errors,
            on_file_result=on_file_result,
        )
        if errors == "raise":
            raise
    else:
        _notify_file_result(on_file_result, file_path, documents_extracted, None)


def _record_batch_failure(
    file_path: Path,
    statistics: _BatchStatistics,
    *,
    documents_extracted: int,
    error: Exception,
    errors: _BatchErrorPolicy,
    on_file_result: Callable[[BatchFileResult], None] | None,
) -> None:
    """Log and report one recoverable batch-file failure."""
    log = logger.error if errors == "raise" else logger.warning
    reason = str(error) or type(error).__name__
    cause = error.__cause__
    if isinstance(error, ArchiveExtractionError) and cause is not None:
        # The member diagnostic already includes the immediate cause's message.
        cause = cause.__cause__
    if cause is not None:
        reason += f" ({type(cause).__name__}: {cause})"
    log(
        "sharepoint2text: %s: %s",
        file_path,
        reason,
        extra={
            "file_index": statistics.files_found,
            "file_path": str(file_path),
            "error_type": type(error).__name__,
            "error_message": reason,
            "documents_extracted": documents_extracted,
        },
    )
    statistics.files_skipped += 1
    _notify_file_result(
        on_file_result,
        file_path,
        documents_extracted,
        error,
    )


def _notify_file_result(
    callback: Callable[[BatchFileResult], None] | None,
    file_path: Path,
    documents_extracted: int,
    error: Exception | None,
) -> None:
    """Deliver one structured per-file result without retaining it."""
    if callback is not None:
        callback(BatchFileResult(file_path, documents_extracted, error))


def read_file(
    path: str | Path,
    max_file_size: int | _Unset = _UNSET,
    *,
    ignore_images: bool | _Unset = _UNSET,
    force_plain_text: bool | _Unset = _UNSET,
    include_attachments: bool | _Unset = _UNSET,
    extract_annotations: bool | _Unset = _UNSET,
    zip_bomb_limits: ZipBombLimits | None | _Unset = _UNSET,
    options: ExtractionOptions | None = None,
    archive_errors: _ArchiveErrorPolicy = "warn",
) -> Iterator[ExtractedDocument]:
    """
    Read and extract content from a file.

    Automatically detects the file type based on extension and uses
    the appropriate extractor. Skip symbolic links with a warning and return
    an empty iterator, even when the link target is missing.

    Args:
        path: Path to the file to read.
        max_file_size: Maximum file size in bytes (default: 100MB).
                      Set to 0 to disable size checking.
        ignore_images: If True, skip image extraction. Image records and
            image-derived metadata are unavailable. Default is False.
        force_plain_text: If True, route extraction to plain text handling
                      regardless of extension/MIME detection.
                      Useful for unknown or custom plain-text file formats.
        include_attachments: If False, skip extracting/storing email attachment
                      payloads for email file formats.
        extract_annotations: If True, include supported document comments,
            speaker notes and cell comments in text, including in archives. DOCX
            comments follow the complete document text, including headings.
        zip_bomb_limits: ZIP-bomb limits for this extraction call. When
            ``None``, enforce the library defaults.
        archive_errors: On a failed member, "warn" logs and continues, "raise"
            stops immediately, and "raise_after" reports all failures after
            yielding the remaining documents. Container failures always raise.
        options: Shared extraction settings. Explicit arguments override individual
            settings. Omit both to use the library defaults.

    Returns:
        A lazy iterator of normalized documents from the source file.

    Raises:
        sharepoint2text.parsing.exceptions.ExtractionFileFormatNotSupportedError:
            If the file type is not supported.
        sharepoint2text.parsing.exceptions.ExtractionFileEncryptedError:
            If the file is encrypted or password-protected.
        sharepoint2text.parsing.exceptions.ExtractionLegacyMicrosoftParsingError:
            If parsing a legacy Office file fails.
        ArchiveExtractionError: If a member fails in "raise" or "raise_after" mode.
        sharepoint2text.parsing.exceptions.ExtractionFailedError:
            If extraction fails for an unexpected reason (with `__cause__` set).
        sharepoint2text.parsing.exceptions.ExtractionFileTooLargeError:
            If the file exceeds the maximum allowed size.
        FileNotFoundError: If the file does not exist.
        InvalidConfigurationError: If the file size limit is negative or the
            archive error policy is invalid.
        TypeError: If ``options``, ``archive_errors`` or ``zip_bomb_limits`` has an invalid type.

    Example:
        >>> import sharepoint2text
        >>> for result in sharepoint2text.read_file("document.docx"):
        ...     print(result.full_text)
        >>> # Skip image extraction entirely
        >>> for result in sharepoint2text.read_file("document.docx", ignore_images=True):
        ...     print(result.full_text)
    """
    _validate_archive_errors(archive_errors)
    options = _resolve_options(
        options,
        max_file_size=max_file_size,
        ignore_images=ignore_images,
        force_plain_text=force_plain_text,
        include_attachments=include_attachments,
        extract_annotations=extract_annotations,
        zip_bomb_limits=zip_bomb_limits,
    )
    source_path = Path(path)
    if _skip_symbolic_link(source_path):
        return iter(())
    _validate_file_size(source_path.stat().st_size, options.max_file_size)
    extractor = _get_extractor(
        str(source_path),
        ignore_images=options.ignore_images,
        force_plain_text=options.force_plain_text,
        include_attachments=options.include_attachments,
        extract_annotations=options.extract_annotations,
        archive_errors=archive_errors,
    )
    resolved_file_type = _resolve_file_type(
        source_path,
        force_plain_text=options.force_plain_text,
    )
    return _iter_file(
        source_path,
        extractor,
        resolved_file_type=resolved_file_type,
        max_file_size=options.max_file_size,
        zip_bomb_limits=options.zip_bomb_limits,
    )


def _validate_file_size(file_size: int, max_file_size: int) -> None:
    """Reject content exceeding a positive configured size limit."""
    if max_file_size > 0 and file_size > max_file_size:
        raise ExtractionFileTooLargeError(
            f"File size {file_size} bytes exceeds maximum allowed size of {max_file_size} bytes",
            max_size=max_file_size,
            actual_size=file_size,
        )


def _open_no_follow(path: str, flags: int) -> int:
    """Refuse a final-component symlink atomically where the OS supports it."""
    return os.open(path, flags | _NO_FOLLOW)


def _open_input(path: Path) -> BinaryIO | None:
    """Check again at lazy open in case the original input has been replaced."""
    if not _NO_FOLLOW and _skip_symbolic_link(path):
        return None
    try:
        return open(path, "rb", opener=_open_no_follow)
    except OSError as exc:
        if exc.errno != errno.ELOOP:
            raise
        logger.warning("Skipping symbolic link %r", str(path))
        return None


def _iter_file(
    path: Path,
    extractor: ExtractorFunction,
    *,
    resolved_file_type: str | None,
    max_file_size: int,
    zip_bomb_limits: ZipBombLimits | None,
) -> Iterator[ExtractedDocument]:
    """Open and lazily extract a validated filesystem source."""
    logger.debug(
        "Starting file extraction",
        extra={
            "file_type": resolved_file_type,
            "custom_zip_limits": zip_bomb_limits is not None,
        },
    )
    file_like = _open_input(path)
    if file_like is None:
        return
    with file_like:
        try:
            records = extractor(file_like, str(path))
            if resolved_file_type == "pdf":
                records = _iterate_with_pypdf_limits(records, max_file_size)
            documents_extracted = 0
            for result in _iterate_with_zip_bomb_limits(records, zip_bomb_limits):
                documents_extracted += 1
                yield result
            logger.debug(
                "Extracted file",
                extra={
                    "file_type": resolved_file_type,
                    "documents_extracted": documents_extracted,
                },
            )
        except ExtractionError:
            raise
        except (OSError, ValueError, TypeError, UnicodeDecodeError) as exc:
            raise ExtractionFailedError(
                f"Failed to extract file: {path}", cause=exc
            ) from exc


def _source_name(filename: str | os.PathLike[str] | None) -> str | None:
    """Validate a virtual source name without looking it up on disk."""
    if filename is None:
        return None
    name = os.fspath(filename).replace("\\", "/")
    if "\0" in name or name.split("/")[-1].strip() in {"", ".", ".."}:
        raise InvalidConfigurationError("filename must contain a file name")
    return name


def _filename_suffix(name: str) -> str:
    """Use only the last component to route a named in-memory source."""
    lower = name.lower()
    for suffix in _COMPOUND_EXTENSIONS:
        if lower.endswith(suffix):
            return suffix
    return PurePosixPath(lower).suffix


def _set_source_name(
    document: ExtractedDocument, plan: _InMemoryExtractionPlan, name: str
) -> None:
    """Restore the caller's path after routing, retaining archive member names."""
    source = document.source
    if _is_archive_file_type(plan.resolved_file_type) and source.path:
        name += source.path.removeprefix(plan.virtual_path)
    path = PurePosixPath(name)
    source.path = name
    source.filename = path.name
    source.extension = path.suffix or None
    source.folder = str(path.parent) if path.parent != PurePosixPath(".") else None


def read_bytes(
    data: bytes | io.BytesIO,
    *,
    mime_type: str | None = None,
    extension: str | None = None,
    filename: str | os.PathLike[str] | None = None,
    max_file_size: int | _Unset = _UNSET,
    ignore_images: bool | _Unset = _UNSET,
    force_plain_text: bool | _Unset = _UNSET,
    include_attachments: bool | _Unset = _UNSET,
    extract_annotations: bool | _Unset = _UNSET,
    zip_bomb_limits: ZipBombLimits | None | _Unset = _UNSET,
    options: ExtractionOptions | None = None,
    archive_errors: _ArchiveErrorPolicy = "warn",
) -> Iterator[ExtractedDocument]:
    """
    Read and extract content from in-memory bytes.

    This is an alternative to ``read_file`` for content that is already loaded
    in memory. Routing prefers an explicit extension, then the filename suffix
    when no extension was supplied, with MIME type as a fallback.

    Args:
        data: Raw file bytes or a ``io.BytesIO`` buffer.
        mime_type: MIME type hint (for example ``"application/pdf"``).
        filename: Optional original name or path, preserved as source metadata.
        extension: File extension hint (for example ``"pdf"`` or ``".pdf"``).
        max_file_size: Maximum file size in bytes (default: 100MB).
                      Set to 0 to disable size checking.
        ignore_images: If True, skip image extraction. Image records and
            image-derived metadata are unavailable. Default is False.
        force_plain_text: If True, route extraction to plain text handling
                      regardless of extension/MIME detection.
                      Useful for unknown or custom plain-text file formats.
        include_attachments: If False, skip extracting/storing email attachment
            payloads for email file formats.
        extract_annotations: If True, include supported document comments,
            speaker notes and cell comments in text, including in archives. DOCX
            comments follow the complete document text, including headings.
        zip_bomb_limits: ZIP-bomb limits for this extraction call. When
            ``None``, enforce the library defaults.
        archive_errors: On a failed member, "warn" logs and continues, "raise"
            stops immediately, and "raise_after" reports all failures after
            yielding the remaining documents. Container failures always raise.
        options: Shared extraction settings. Explicit arguments override individual
            settings. Omit both to use the library defaults.

    Returns:
        A lazy iterator of normalized documents from the in-memory source.

    Raises:
        InvalidConfigurationError: If ``max_file_size`` is negative, the filename
            or archive policy is invalid, or routing hints are missing without
            ``force_plain_text=True``.
        TypeError: If ``data``, ``options``, ``archive_errors`` or ``zip_bomb_limits``
            has an invalid type.
        sharepoint2text.parsing.exceptions.ExtractionFileFormatNotSupportedError:
            If the provided extension/MIME type is unsupported.
        sharepoint2text.parsing.exceptions.ExtractionFileEncryptedError:
            If the file is encrypted or password-protected.
        sharepoint2text.parsing.exceptions.ExtractionLegacyMicrosoftParsingError:
            If parsing a legacy Office file fails.
        ArchiveExtractionError: If a member fails in "raise" or "raise_after" mode.
        sharepoint2text.parsing.exceptions.ExtractionFailedError:
            If extraction fails for an unexpected reason (with ``__cause__`` set).
        sharepoint2text.parsing.exceptions.ExtractionFileTooLargeError:
            If the file exceeds the maximum allowed size.

    Example:
        >>> import sharepoint2text
        >>> document = next(sharepoint2text.read_bytes(b"hello", extension="txt"))
        >>> document.full_text
        'hello'
    """
    _validate_archive_errors(archive_errors)
    options = _resolve_options(
        options,
        max_file_size=max_file_size,
        ignore_images=ignore_images,
        force_plain_text=force_plain_text,
        include_attachments=include_attachments,
        extract_annotations=extract_annotations,
        zip_bomb_limits=zip_bomb_limits,
    )
    if not isinstance(data, (bytes, io.BytesIO)):
        raise TypeError("data must be bytes or io.BytesIO")

    name = _source_name(filename)
    normalized_extension = extension.strip().lower() if extension else ""
    if not normalized_extension and name:
        normalized_extension = _filename_suffix(name)
    normalized_mime_type = mime_type.strip().lower() if mime_type else ""
    if normalized_extension.startswith("."):
        normalized_extension = normalized_extension[1:]

    file_size = len(data) if isinstance(data, bytes) else data.getbuffer().nbytes
    _validate_file_size(file_size, options.max_file_size)
    plan = _build_in_memory_plan(
        normalized_extension, normalized_mime_type, options, archive_errors, name
    )
    return _iter_bytes(
        data,
        plan,
        filename=name,
        max_file_size=options.max_file_size,
        zip_bomb_limits=options.zip_bomb_limits,
    )


def _build_in_memory_plan(
    extension: str,
    mime_type: str,
    options: ExtractionOptions,
    archive_errors: _ArchiveErrorPolicy,
    name: str | None,
) -> _InMemoryExtractionPlan:
    """Prefer a supported suffix and fall back to the MIME hint."""
    if options.force_plain_text:
        return _plan_for_extension("txt", options, archive_errors, name)
    if not extension and not mime_type:
        raise InvalidConfigurationError(
            "Either mime_type or extension must be provided"
        )
    extension_error: ExtractionFileFormatNotSupportedError | None = None
    if extension:
        try:
            return _plan_for_extension(extension, options, archive_errors, name)
        except ExtractionFileFormatNotSupportedError as error:
            extension_error = error
            if not mime_type:
                raise
            logger.warning(
                "Unsupported extension, trying MIME type",
                extra={"error_type": type(error).__name__, "fallback_strategy": "mime"},
            )
    mime_extension = _mime_extension(mime_type, extension_error)
    return _plan_for_extension(mime_extension, options, archive_errors, name)


def _mime_extension(
    mime_type: str, extension_error: ExtractionFileFormatNotSupportedError | None
) -> str:
    """Resolve the fallback MIME hint, preserving the original extension error."""
    resolved_file_type = _file_type_from_mime(mime_type)
    if resolved_file_type is None:
        if extension_error is not None:
            raise extension_error
        raise ExtractionFileFormatNotSupportedError(
            f"File type not supported for MIME type '{mime_type}'"
        )
    logger.debug(
        "Resolved in-memory format from MIME type",
        extra={
            "file_type": resolved_file_type,
            "extension_rejected": extension_error is not None,
        },
    )
    return resolved_file_type


def _plan_for_extension(
    extension: str,
    options: ExtractionOptions,
    archive_errors: _ArchiveErrorPolicy,
    name: str | None,
) -> _InMemoryExtractionPlan:
    """Bind the same per-call settings for named, extension and MIME sources."""
    virtual_path = f"in_memory.{extension}"
    resolved_file_type = _resolve_file_type(virtual_path)
    extractor = _get_extractor(
        virtual_path,
        ignore_images=options.ignore_images,
        force_plain_text=options.force_plain_text,
        include_attachments=options.include_attachments,
        extract_annotations=options.extract_annotations,
        archive_errors=archive_errors,
        archive_name=name,
    )
    if resolved_file_type is None:  # pragma: no cover - guarded by the router
        raise ExtractionFileFormatNotSupportedError(
            f"File type not supported for extension '{extension}'"
        )
    return _InMemoryExtractionPlan(extractor, resolved_file_type, virtual_path)


def _iter_bytes(
    data: bytes | io.BytesIO,
    plan: _InMemoryExtractionPlan,
    *,
    filename: str | None,
    max_file_size: int,
    zip_bomb_limits: ZipBombLimits | None,
) -> Iterator[ExtractedDocument]:
    """Lazily extract validated in-memory content."""
    file_like = io.BytesIO(data) if isinstance(data, bytes) else data
    file_like.seek(0)
    try:
        records = plan.extractor(file_like, plan.virtual_path)
        if plan.resolved_file_type == "pdf":
            records = _iterate_with_pypdf_limits(records, max_file_size)
        documents_extracted = 0
        for result in _iterate_with_zip_bomb_limits(records, zip_bomb_limits):
            documents_extracted += 1
            if filename is not None:
                _set_source_name(result, plan, filename)
            yield result
        logger.debug(
            "Extracted in-memory file",
            extra={
                "file_type": plan.resolved_file_type,
                "documents_extracted": documents_extracted,
            },
        )
    except ExtractionError:
        raise
    except (OSError, ValueError, TypeError, UnicodeDecodeError) as exc:
        raise ExtractionFailedError(
            f"Failed to extract in-memory data: {plan.virtual_path}",
            cause=exc,
        ) from exc
