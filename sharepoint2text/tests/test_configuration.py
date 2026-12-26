"""Verify extraction options, configuration errors, and file and ZIP limits."""

import io
import zipfile
from concurrent.futures import ThreadPoolExecutor
from email.message import EmailMessage
from pathlib import Path
from threading import Barrier
from typing import Any, cast
from unittest import TestCase

import pytest

import sharepoint2text as sp
from sharepoint2text import ZipBombLimits, read_bytes, read_file, read_many
from sharepoint2text.parsing.exceptions import ExtractionZipBombError
from sharepoint2text.parsing.extractors.util.zip_bomb import (
    _ZIP_BOMB_CHECKS_DISABLED,
    validate_zip_bytesio,
)
from sharepoint2text.parsing.models.codec import BinaryMode

tc = TestCase()


# File size limits


def test_read_file_rejects_negative_limit_immediately(tmp_path: Path) -> None:
    """Reject a negative limit before returning a file iterator.

    Args:
        tmp_path: Temporary directory for the input file.
    """
    path = tmp_path / "input.txt"
    path.write_bytes(b"hello")

    with tc.assertRaises(ValueError) as raised:
        sp.read_file(path, max_file_size=-1)
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))


def test_read_bytes_rejects_negative_limit_immediately() -> None:
    """Reject a negative limit even for an empty payload."""
    with tc.assertRaises(ValueError) as raised:
        sp.read_bytes(b"", extension="txt", max_file_size=-1)
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))


def test_read_many_rejects_negative_limit_immediately(tmp_path: Path) -> None:
    """Reject a negative limit even when no files would be selected.

    Args:
        tmp_path: Empty directory for batch extraction.
    """
    with tc.assertRaises(ValueError) as raised:
        sp.read_many(tmp_path, extract_all_supported=True, max_file_size=-1)
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))


def test_zero_and_exact_size_limits_allow_extraction(tmp_path: Path) -> None:
    """Accept unlimited and exact-size inputs across all readers.

    Args:
        tmp_path: Temporary directory containing a single text file.
    """
    path = tmp_path / "input.txt"
    data = b"hello"
    path.write_bytes(data)

    for limit in (0, len(data)):
        with tc.subTest(limit=limit):
            (file_doc,) = sp.read_file(path, max_file_size=limit)
            (bytes_doc,) = sp.read_bytes(data, extension="txt", max_file_size=limit)
            (batch_doc,) = sp.read_many(tmp_path, [".txt"], max_file_size=limit)
            tc.assertEqual("hello", file_doc.full_text)
            tc.assertEqual("hello", bytes_doc.full_text)
            tc.assertEqual("hello", batch_doc.full_text)


# Extraction options

_WORD = (
    Path(__file__).parent
    / "resources/modern_ms/word/sample_with_comment_and_table.docx"
)
_BODY = (
    "Hello World!\nAn image of space\nIncome\ntax\n119\n19\n"
    "Another sentence after the table.\n$$\\frac{3}{4}\\times4=\\sqrt{9}$$"
)
_ANNOTATED = _BODY + "\n[Comment: User@2025-12-28T09:16:57Z: Nice!]"


def _nested_mail() -> sp.ExtractedDocument:
    """Wrap an attached Word file in a second, unparsed email."""
    child = EmailMessage()
    child.set_content("Child")
    child.add_attachment(
        _WORD.read_bytes(),
        maintype="application",
        subtype="octet-stream",
        filename="report.docx",
    )
    return sp.ExtractedDocument(
        format="eml", attachments=[sp.Attachment("child.eml", data=child.as_bytes())]
    )


def test_reuse_options_across_readers(tmp_path: Path) -> None:
    """Apply one configuration to disk, memory and folder reads.

    Args:
        tmp_path: Isolated folder for a single document.
    """
    path = tmp_path / "report.docx"
    data = _WORD.read_bytes()
    path.write_bytes(data)
    options = sp.ExtractionOptions(ignore_images=True, extract_annotations=True)

    (file_doc,) = sp.read_file(path, options=options)
    (bytes_doc,) = sp.read_bytes(data, filename=path, options=options)
    (batch_doc,) = sp.read_many(tmp_path, ["docx"], options=options)

    for document in (file_doc, bytes_doc, batch_doc):
        tc.assertEqual(_ANNOTATED, document.full_text)
        tc.assertEqual([], list(document.iter_images()))


def test_nested_attachments_use_options_only_when_supplied() -> None:
    """Propagate settings to grandchildren without saving them on the message."""
    mail = _nested_mail()
    options = sp.ExtractionOptions(ignore_images=True, extract_annotations=True)
    child, word = mail.iter_attachment_documents(recursive=True, options=options)
    tc.assertEqual("Child", child.full_text)
    tc.assertEqual(_ANNOTATED, word.full_text)
    tc.assertEqual([], list(word.iter_images()))

    for defaults in (None, sp.ExtractionOptions()):
        with tc.subTest(defaults=defaults):
            (original,) = child.iter_attachment_documents(options=defaults)
            tc.assertEqual(_BODY, original.full_text)
            tc.assertEqual(1, len(list(original.iter_images())))

    (original,) = child.iter_attachment_documents()
    tc.assertEqual(_BODY, original.full_text)
    tc.assertEqual(1, len(list(original.iter_images())))


def test_attachment_keywords_override_individual_options() -> None:
    """Allow explicit default values to override individual shared settings."""
    mail = _nested_mail()
    options = sp.ExtractionOptions(ignore_images=True, extract_annotations=True)
    _, word = mail.iter_attachment_documents(
        recursive=True, options=options, ignore_images=False
    )
    tc.assertEqual(_ANNOTATED, word.full_text)
    tc.assertEqual(1, len(list(word.iter_images())))
    tc.assertTrue(options.ignore_images)

    (child,) = mail.iter_attachment_documents(recursive=True, include_attachments=False)
    tc.assertEqual([], child.attachments)
    tc.assertEqual(
        mail.attachments,
        list(mail.iter_attachments(recursive=True, include_attachments=False)),
    )


def test_attachment_iterators_enforce_input_limits_lazily() -> None:
    """Apply size limits when parsing bytes, including to discover nested records."""
    mail = _nested_mail()
    options = sp.ExtractionOptions(max_file_size=1)
    records = mail.iter_attachments(recursive=True, options=options)
    tc.assertIs(mail.attachments[0], next(records))
    with tc.assertRaises(sp.ExtractionFileTooLargeError) as raised:
        next(records)
    tc.assertEqual(1, raised.exception.max_size)
    with tc.assertRaises(sp.ExtractionFileTooLargeError):
        next(mail.iter_attachment_documents(max_file_size=1))


def test_nested_zip_limits_and_explicit_reset() -> None:
    """Check ZIP limits at the Word grandchild and allow a per-call reset."""
    mail = _nested_mail()
    options = sp.ExtractionOptions(zip_bomb_limits=sp.ZipBombLimits(max_entries=1))
    with tc.assertRaises(sp.ExtractionZipBombError):
        list(mail.iter_attachment_documents(recursive=True, options=options))
    _, word = mail.iter_attachment_documents(
        recursive=True, options=options, zip_bomb_limits=None
    )
    tc.assertEqual(_BODY, word.full_text)


def test_force_text_for_unknown_attachment_and_reuse_preparsed_child() -> None:
    """Route unknown bytes as text while preserving previously parsed children."""
    existing = sp.ExtractedDocument(format="pdf")
    mail = sp.ExtractedDocument(
        format="eml",
        attachments=[
            sp.Attachment("notes", data=b"Draft"),
            sp.Attachment("existing.pdf", extracted_document=existing),
        ],
    )
    options = sp.ExtractionOptions(force_plain_text=True)
    text, reused = mail.iter_attachment_documents(options=options)
    tc.assertEqual("Draft", text.full_text)
    tc.assertIs(existing, reused)


def test_invalid_extraction_options() -> None:
    """Reject invalid shared limits before reading any inputs."""
    with tc.assertRaises(ValueError) as raised:
        sp.ExtractionOptions(max_file_size=-1)
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))
    with tc.assertRaises(TypeError) as invalid:
        sp.read_bytes(b"hello", extension="txt", options=cast(sp.ExtractionOptions, {}))
    tc.assertEqual(
        "options must be an ExtractionOptions instance or None", str(invalid.exception)
    )


def test_default_options_match_existing_reader_defaults() -> None:
    """Keep the original settings when no configuration is supplied."""
    defaults = sp.ExtractionOptions()
    tc.assertEqual(104_857_600, defaults.max_file_size)
    tc.assertFalse(defaults.ignore_images)
    tc.assertFalse(defaults.force_plain_text)
    tc.assertTrue(defaults.include_attachments)
    tc.assertFalse(defaults.extract_annotations)
    tc.assertIsNone(defaults.zip_bomb_limits)
    (original,) = sp.read_file(_WORD)
    (explicit,) = sp.read_file(_WORD, options=defaults)
    (omitted,) = sp.read_file(_WORD, options=None)
    tc.assertEqual(original, explicit)
    tc.assertEqual(original, omitted)


def test_reader_overrides_preserve_shared_limits(tmp_path: Path) -> None:
    """Allow a zero override without disabling limits on later reads.

    Args:
        tmp_path: Isolated folder for the input file.
    """
    path = tmp_path / "input.custom"
    path.write_bytes(b"Hello")
    options = sp.ExtractionOptions(force_plain_text=True, max_file_size=1)

    (file_doc,) = sp.read_file(path, 0, options=options)
    (bytes_doc,) = sp.read_bytes(b"Hello", options=options, max_file_size=0)
    (batch_doc,) = sp.read_many(
        tmp_path, extract_all_supported=True, options=options, max_file_size=0
    )
    tc.assertEqual("Hello", file_doc.full_text)
    tc.assertEqual("Hello", bytes_doc.full_text)
    tc.assertEqual("Hello", batch_doc.full_text)
    with tc.assertRaises(sp.ExtractionFileTooLargeError):
        sp.read_file(path, options=options)
    tc.assertEqual(1, options.max_file_size)


# Configuration errors


def test_missing_batch_selection(tmp_path: Path) -> None:
    """Reject missing selection with the same exception as conflicting filters.

    Args:
        tmp_path: Existing folder to validate independently of filesystem errors.
    """
    with tc.assertRaises(sp.InvalidConfigurationError) as raised:
        sp.read_many(tmp_path)
    tc.assertEqual(
        "Must specify either 'suffixes' (list of file extensions to extract) "
        "or 'extract_all_supported=True' to extract all supported formats.",
        str(raised.exception),
    )


def test_invalid_memory_routing() -> None:
    """Distinguish missing routing hints and invalid virtual names from file errors."""
    with tc.assertRaises(sp.InvalidConfigurationError) as missing:
        sp.read_bytes(b"hello")
    tc.assertEqual(
        "Either mime_type or extension must be provided", str(missing.exception)
    )
    with tc.assertRaises(sp.InvalidConfigurationError) as invalid:
        sp.read_bytes(b"hello", filename="folder/")
    tc.assertEqual("filename must contain a file name", str(invalid.exception))
    with tc.assertRaises(sp.ExtractionFileFormatNotSupportedError):
        sp.read_bytes(b"hello", extension="xyzzy")


def test_negative_input_limit_across_readers(tmp_path: Path) -> None:
    """Validate shared and direct limits before opening any input.

    Args:
        tmp_path: Directory for batch and file paths.
    """
    with tc.assertRaises(sp.InvalidConfigurationError) as raised:
        sp.ExtractionOptions(max_file_size=-1)
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))
    tc.assertIsInstance(raised.exception, ValueError)
    with tc.assertRaises(sp.InvalidConfigurationError):
        sp.read_file(tmp_path / "missing.txt", max_file_size=-1)
    with tc.assertRaises(sp.InvalidConfigurationError):
        sp.read_many(tmp_path, [".txt"], max_file_size=-1)
    with tc.assertRaises(sp.InvalidConfigurationError):
        sp.read_bytes(b"", extension="txt", max_file_size=-1)


def test_attachment_traversal_configuration() -> None:
    """Report invalid depth and size settings when either iterator advances."""
    mail = sp.ExtractedDocument(format="eml")
    for iterate in (mail.iter_attachments, mail.iter_attachment_documents):
        with tc.subTest(iterator=iterate.__name__):
            with tc.assertRaises(sp.InvalidConfigurationError) as depth:
                next(iterate(max_depth=-1))
            tc.assertEqual("max_depth must be non-negative", str(depth.exception))
            with tc.assertRaises(sp.InvalidConfigurationError) as size:
                next(iterate(max_file_size=-1))
            tc.assertEqual("max_file_size must be non-negative", str(size.exception))


def test_invalid_binary_mode() -> None:
    """Distinguish an unsupported serialization mode from an incorrect type."""
    document = sp.ExtractedDocument(format="txt")
    for encode in (sp.document_to_dict, sp.document_to_json):
        with tc.subTest(encoder=encode.__name__):
            with tc.assertRaises(sp.InvalidConfigurationError) as raised:
                encode(document, binary=cast(BinaryMode, "raw"))
            tc.assertEqual("Unsupported binary mode: raw", str(raised.exception))
            with tc.assertRaises(TypeError) as invalid:
                encode(document, binary=cast(BinaryMode, None))
            tc.assertEqual("binary must be a string", str(invalid.exception))


def test_negative_binary_limit() -> None:
    """Classify invalid decoder limits separately from invalid document data."""
    document = sp.ExtractedDocument(format="txt")
    with tc.assertRaises(sp.InvalidConfigurationError) as raised:
        sp.document_from_dict(sp.document_to_dict(document), max_binary_bytes=-1)
    tc.assertEqual("max_binary_bytes must not be negative", str(raised.exception))
    with tc.assertRaises(sp.InvalidConfigurationError):
        sp.document_from_json(sp.document_to_json(document), max_binary_bytes=-1)
    with tc.assertRaises(ValueError) as malformed:
        sp.document_from_json("{")
    tc.assertIs(type(malformed.exception), ValueError)
    tc.assertEqual("Invalid extraction JSON", str(malformed.exception))


# ZIP bomb limits


def _make_zip_bytesio(files: dict[str, bytes]) -> io.BytesIO:
    """Build a compressed ZIP archive and rewind it for reading."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in files.items():
            zf.writestr(name, data)
    buffer.seek(0)
    return buffer


def test_zip_bomb_detection_can_use_low_thresholds__compression_ratio() -> None:
    """Reject high compression ratios only when they exceed the configured limits."""
    buffer = _make_zip_bytesio({"a.txt": b"A" * 10_000})

    with pytest.raises(ExtractionZipBombError):
        validate_zip_bytesio(
            buffer,
            limits=ZipBombLimits(
                max_entry_compression_ratio=10.0,
                max_total_compression_ratio=10.0,
            ),
            source="test",
        )

    validate_zip_bytesio(
        buffer,
        limits=ZipBombLimits(
            max_entry_compression_ratio=10_000.0,
            max_total_compression_ratio=10_000.0,
        ),
        source="test",
    )


def test_zip_bomb_detection_can_use_low_thresholds__entry_count() -> None:
    """Reject archives that exceed the configured entry count."""
    buffer = _make_zip_bytesio(
        {
            "a.txt": b"a",
            "b.txt": b"b",
            "c.txt": b"c",
        }
    )

    with pytest.raises(ExtractionZipBombError):
        validate_zip_bytesio(
            buffer,
            limits=ZipBombLimits(max_entries=2),
            source="test",
        )


def test_explicit_limits_are_honored_by_low_level_helpers() -> None:
    """Low-level helper calls should continue to honor explicit limits."""
    buffer = _make_zip_bytesio({"a.txt": b"A" * 10_000})

    validate_zip_bytesio(
        buffer,
        limits=ZipBombLimits(
            max_entry_compression_ratio=10_000.0,
            max_total_compression_ratio=10_000.0,
        ),
        source="explicit",
    )


def test_zip_bomb_detection_can_be_disabled_for_one_call() -> None:
    """The CLI marker should bypass ZIP-bomb heuristics for trusted input."""
    buffer = _make_zip_bytesio({"a.txt": b"A" * 10_000})

    validate_zip_bytesio(
        buffer,
        limits=_ZIP_BOMB_CHECKS_DISABLED,
        source="disabled",
    )

    with pytest.raises(ExtractionZipBombError):
        validate_zip_bytesio(buffer, source="defaults-restored")


def test_read_bytes_limits_apply_only_to_one_call() -> None:
    """Relaxed limits should not affect a subsequent in-memory extraction."""
    data = _make_zip_bytesio({"a.txt": b"A" * 10_000}).getvalue()
    relaxed_limits = ZipBombLimits(
        max_entry_compression_ratio=10_000.0,
        max_total_compression_ratio=10_000.0,
    )

    documents = list(read_bytes(data, extension="zip", zip_bomb_limits=relaxed_limits))
    assert documents

    with pytest.raises(ExtractionZipBombError):
        list(read_bytes(data, extension="zip"))


def test_read_file_limits_apply_only_to_one_call(tmp_path: Path) -> None:
    """Relaxed limits should not affect a subsequent file extraction."""
    archive_path = tmp_path / "trusted.zip"
    archive_path.write_bytes(_make_zip_bytesio({"a.txt": b"A" * 10_000}).getvalue())
    relaxed_limits = ZipBombLimits(
        max_entry_compression_ratio=10_000.0,
        max_total_compression_ratio=10_000.0,
    )

    assert list(read_file(archive_path, zip_bomb_limits=relaxed_limits))

    with pytest.raises(ExtractionZipBombError):
        list(read_file(archive_path))


def test_limits_reset_while_generator_is_suspended() -> None:
    """A generator paused after one result must not retain relaxed limits."""
    archive = _make_zip_bytesio(
        {
            "first.txt": b"A" * 10_000,
            "second.txt": b"second",
        }
    )
    relaxed_limits = ZipBombLimits(
        max_entry_compression_ratio=10_000.0,
        max_total_compression_ratio=10_000.0,
    )
    documents = read_bytes(
        archive.getvalue(),
        extension="zip",
        zip_bomb_limits=relaxed_limits,
    )

    next(documents)
    try:
        with pytest.raises(ExtractionZipBombError):
            validate_zip_bytesio(archive, source="suspended")
    finally:
        documents.close()


def test_limits_reset_after_extraction_failure() -> None:
    """A failed extraction must restore defaults before propagating its error."""
    moderate_archive = _make_zip_bytesio({"a.txt": b"A" * 1_000})
    strict_limits = ZipBombLimits(
        max_entry_compression_ratio=2.0,
        max_total_compression_ratio=2.0,
    )

    with pytest.raises(ExtractionZipBombError):
        list(
            read_bytes(
                moderate_archive.getvalue(),
                extension="zip",
                zip_bomb_limits=strict_limits,
            )
        )

    validate_zip_bytesio(moderate_archive, source="after-failure")


def test_concurrent_calls_keep_limits_isolated(monkeypatch: pytest.MonkeyPatch) -> None:
    """Concurrent extraction calls must resolve their own ZIP-bomb limits."""
    import sharepoint2text.parsing.extractors.util.zip_bomb as zip_bomb_module

    data = _make_zip_bytesio({"a.txt": b"A" * 10_000}).getvalue()
    relaxed_limits = ZipBombLimits(
        max_entry_compression_ratio=10_000.0,
        max_total_compression_ratio=10_000.0,
    )
    barrier = Barrier(2)
    original_validate_zipfile = zip_bomb_module.validate_zipfile

    def synchronized_validate_zipfile(*args: Any, **kwargs: Any) -> None:
        """Wait for both extractions before validating their archives."""
        barrier.wait(timeout=5)
        original_validate_zipfile(*args, **kwargs)

    monkeypatch.setattr(
        zip_bomb_module,
        "validate_zipfile",
        synchronized_validate_zipfile,
    )

    def extract(limits: ZipBombLimits | None) -> bool:
        """Report whether extraction succeeds with the supplied limits."""
        try:
            list(read_bytes(data, extension="zip", zip_bomb_limits=limits))
        except ExtractionZipBombError:
            return False
        return True

    with ThreadPoolExecutor(max_workers=2) as executor:
        relaxed_result = executor.submit(extract, relaxed_limits)
        default_result = executor.submit(extract, None)

    assert relaxed_result.result() is True
    assert default_result.result() is False


def test_read_many_forwards_limits_to_each_file(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Batch extraction should forward one limits object to every file call."""
    (tmp_path / "first.txt").write_text("first")
    (tmp_path / "second.txt").write_text("second")
    limits = ZipBombLimits(max_entries=123)
    received_limits: list[ZipBombLimits | None] = []
    original_read_file = read_many.__globals__["read_file"]

    def recording_read_file(path: Any, **kwargs: Any) -> Any:
        """Record the limits forwarded to each file extraction."""
        received_limits.append(kwargs.get("zip_bomb_limits"))
        return original_read_file(path, **kwargs)

    monkeypatch.setattr("sharepoint2text._api.read_file", recording_read_file)

    documents = list(read_many(tmp_path, suffixes=[".txt"], zip_bomb_limits=limits))

    assert len(documents) == 2
    assert received_limits == [limits, limits]


def test_process_wide_limit_helpers_are_not_public() -> None:
    """The removed process-wide configuration helpers must not be exported."""
    removed_names = {
        "get_zip_bomb_limits",
        "reset_zip_bomb_limits",
        "set_zip_bomb_limits",
    }

    assert removed_names.isdisjoint(sp.__all__)
    assert all(not hasattr(sp, name) for name in removed_names)


def test_read_bytes_rejects_invalid_limits_type() -> None:
    """Public extraction calls should validate the per-call limits type."""
    with pytest.raises(TypeError):
        list(
            read_bytes(
                b"hello",
                extension="txt",
                zip_bomb_limits=object(),  # type: ignore[arg-type]
            )
        )


def test_limit_error_message_points_to_per_call_argument() -> None:
    """Limit errors should guide callers to the isolated public argument."""
    buffer = _make_zip_bytesio({"a.txt": b"A" * 10_000})

    with pytest.raises(ExtractionZipBombError) as excinfo:
        validate_zip_bytesio(
            buffer,
            limits=ZipBombLimits(max_entry_compression_ratio=2.0),
            source="test",
        )

    message = str(excinfo.value)
    assert "zip_bomb_limits" in message
    assert "--zip-bomb-limit-multiplier" in message
    assert "[test]" in message
