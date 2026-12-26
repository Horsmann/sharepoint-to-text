"""Verify extraction options, configuration errors, and file and ZIP limits."""

import io
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import fields, replace
from email.message import EmailMessage
from pathlib import Path
from threading import Barrier
from typing import Any, cast
from unittest import TestCase

import pytest

import sharepoint2text as sp
from sharepoint2text import ZipBombLimits, read_bytes, read_file, read_folder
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
        sp.read_file(path, options=sp.ExtractionOptions(max_file_size=-1))
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))


def test_read_bytes_rejects_negative_limit_immediately() -> None:
    """Reject a negative limit even for an empty payload."""
    with tc.assertRaises(ValueError) as raised:
        sp.read_bytes(
            b"", extension="txt", options=sp.ExtractionOptions(max_file_size=-1)
        )
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))


def test_read_folder_rejects_negative_limit_immediately(tmp_path: Path) -> None:
    """Reject a negative limit even when no files would be selected.

    Args:
        tmp_path: Empty directory for batch extraction.
    """
    with tc.assertRaises(ValueError) as raised:
        sp.read_folder(
            tmp_path,
            options=sp.ExtractionOptions(max_file_size=-1),
        )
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
            (file_doc,) = sp.read_file(
                path, options=sp.ExtractionOptions(max_file_size=limit)
            )
            (bytes_doc,) = sp.read_bytes(
                data, extension="txt", options=sp.ExtractionOptions(max_file_size=limit)
            )
            (batch_doc,) = sp.read_folder(
                tmp_path, [".txt"], options=sp.ExtractionOptions(max_file_size=limit)
            )
            tc.assertEqual("hello", file_doc.full_text)
            tc.assertEqual("hello", bytes_doc.full_text)
            tc.assertEqual("hello", batch_doc.full_text)


def test_lazy_open_checks_the_current_file_size(tmp_path: Path) -> None:
    """Reject growth and replacement after the initial size check.

    Args:
        tmp_path: Directory for the selected file and its replacement.
    """
    path = tmp_path / "input.txt"
    options = sp.ExtractionOptions(max_file_size=3)
    for replace_file in (False, True):
        with tc.subTest(replace_file=replace_file):
            path.write_bytes(b"abc")
            documents = sp.read_file(path, options=options)
            if replace_file:
                replacement = tmp_path / "replacement.txt"
                replacement.write_bytes(b"abcd")
                replacement.replace(path)
            else:
                path.write_bytes(b"abcd")
            with tc.assertRaises(sp.ExtractionFileTooLargeError) as raised:
                next(documents)
            tc.assertEqual(3, raised.exception.max_size)
            tc.assertEqual(4, raised.exception.actual_size)


def test_lazy_buffer_size_uses_all_bytes_at_iteration() -> None:
    """Recheck a mutable buffer even when its cursor is at the end."""
    for limit in (0, 3, 4):
        with tc.subTest(limit=limit):
            data = io.BytesIO(b"abc")
            documents = sp.read_bytes(
                data, extension="txt", options=sp.ExtractionOptions(max_file_size=limit)
            )
            data.write(b"abcd")
            if limit == 3:
                with tc.assertRaises(sp.ExtractionFileTooLargeError) as raised:
                    next(documents)
                tc.assertEqual(3, raised.exception.max_size)
                tc.assertEqual(4, raised.exception.actual_size)
            else:
                (document,) = documents
                tc.assertEqual("abcd", document.full_text)


def test_old_extraction_option_names_are_rejected() -> None:
    """Reject the former names even when passed through a settings dictionary."""
    for name in ("ignore_images", "extract_annotations"):
        with tc.subTest(name=name), tc.assertRaises(TypeError):
            sp.ExtractionOptions(**{name: True})


def test_image_and_annotation_options_are_independent() -> None:
    """Keep annotation records available regardless of text and image choices."""
    (original,) = sp.read_file(_WORD)
    tc.assertEqual(6, len(original.annotations))
    for images in (False, True):
        for annotations in (False, True):
            with tc.subTest(images=images, annotations=annotations):
                options = sp.ExtractionOptions(
                    include_images=images, annotations_in_text=annotations
                )
                (document,) = sp.read_file(_WORD, options=options)
                tc.assertEqual(_ANNOTATED if annotations else _BODY, document.full_text)
                tc.assertEqual(original.annotations, document.annotations)
                tc.assertEqual(original.images if images else [], document.images)


def test_extraction_flags_require_booleans() -> None:
    """Reject truthy strings, numbers, and missing flag values."""
    for name in (
        "include_images",
        "force_plain_text",
        "include_attachments",
        "annotations_in_text",
    ):
        for value in ("false", "", " ", 0, 1, None):
            with (
                tc.subTest(name=name, value=value),
                tc.assertRaises(TypeError) as raised,
            ):
                sp.ExtractionOptions(**{name: value})
            tc.assertEqual(f"{name} must be a boolean", str(raised.exception))


def test_byte_limits_require_integers() -> None:
    """Reject booleans and non-integers even when they represent whole bytes."""
    for name in ("max_file_size", "pdf_decompression_limit"):
        for value in (True, False, "1", 1.0, float("nan"), float("inf")):
            with (
                tc.subTest(name=name, value=value),
                tc.assertRaises(TypeError) as raised,
            ):
                sp.ExtractionOptions(**{name: value})
            tc.assertEqual(f"{name} must be an integer", str(raised.exception))
    with tc.assertRaises(TypeError) as missing:
        sp.ExtractionOptions(max_file_size=cast(Any, None))
    tc.assertEqual("max_file_size must be an integer", str(missing.exception))
    with tc.assertRaises(sp.InvalidConfigurationError) as negative:
        sp.ExtractionOptions(pdf_decompression_limit=-1)
    tc.assertEqual(
        "pdf_decompression_limit must be non-negative", str(negative.exception)
    )


def test_zip_counts_and_sizes_require_positive_integers() -> None:
    """Reject invalid ZIP entry counts and byte thresholds at construction."""
    for name in (
        "max_entries",
        "max_single_uncompressed_bytes",
        "max_total_uncompressed_bytes",
    ):
        for value in (True, False, None, "1", 1.0, float("inf"), float("nan")):
            with (
                tc.subTest(name=name, value=value),
                tc.assertRaises(TypeError) as raised,
            ):
                sp.ZipBombLimits(**{name: value})
            tc.assertEqual(f"{name} must be an integer", str(raised.exception))
        for value in (0, -1):
            with (
                tc.subTest(name=name, value=value),
                tc.assertRaises(sp.InvalidConfigurationError) as invalid,
            ):
                sp.ZipBombLimits(**{name: value})
            tc.assertEqual(f"{name} must be positive", str(invalid.exception))
        tc.assertEqual(1, getattr(sp.ZipBombLimits(**{name: 1}), name))


def test_zip_ratios_require_finite_positive_numbers() -> None:
    """Accept positive numeric ratios and reject non-finite or mistyped limits."""
    for name in ("max_entry_compression_ratio", "max_total_compression_ratio"):
        for value in (True, False, None, "1"):
            with (
                tc.subTest(name=name, value=value),
                tc.assertRaises(TypeError) as raised,
            ):
                sp.ZipBombLimits(**{name: value})
            tc.assertEqual(f"{name} must be a number", str(raised.exception))
        for value in (0, -1, float("nan"), float("inf"), float("-inf")):
            with (
                tc.subTest(name=name, value=value),
                tc.assertRaises(sp.InvalidConfigurationError) as invalid,
            ):
                sp.ZipBombLimits(**{name: value})
            tc.assertEqual(
                f"{name} must be finite and positive", str(invalid.exception)
            )
        for value in (1, 1.5):
            tc.assertEqual(value, getattr(sp.ZipBombLimits(**{name: value}), name))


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


def test_readers_reject_individual_extraction_keywords(tmp_path: Path) -> None:
    """Require one configuration object on every public extraction path.

    Args:
        tmp_path: Temporary directory containing a valid input file.
    """
    path = tmp_path / "input.txt"
    path.write_bytes(b"hello")
    mail = sp.ExtractedDocument("eml")
    calls = (
        (sp.read_file, (path,), {}),
        (sp.read_bytes, (b"hello",), {"extension": "txt"}),
        (sp.read_folder, (tmp_path, ["txt"]), {}),
        (mail.iter_attachments, (), {}),
        (mail.iter_attachment_documents, (), {}),
    )
    options = sp.ExtractionOptions()
    for reader, args, hints in calls:
        for field in fields(options):
            with tc.subTest(reader=reader.__name__, field=field.name):
                keywords = {**hints, field.name: getattr(options, field.name)}
                with tc.assertRaises(TypeError):
                    reader(*args, **keywords)
                with tc.assertRaises(TypeError):
                    reader(*args, options=options, **keywords)


def test_read_file_requires_keyword_only_options(tmp_path: Path) -> None:
    """Reject the old positional byte limit and a misplaced options object.

    Args:
        tmp_path: Temporary directory containing the file to read.
    """
    path = tmp_path / "input.txt"
    path.write_bytes(b"hello")
    for value in (0, 100, sp.ExtractionOptions()):
        with tc.subTest(value=value):
            tc.assertRaises(TypeError, sp.read_file, path, value)


def test_derived_options_preserve_unrelated_settings() -> None:
    """Derive a reusable configuration without modifying the original."""
    limits = sp.ZipBombLimits(max_entries=1)
    original = sp.ExtractionOptions(
        max_file_size=1,
        include_images=False,
        zip_bomb_limits=limits,
        annotations_in_text=True,
        include_attachments=False,
    )
    updated = replace(
        original, max_file_size=0, include_images=True, zip_bomb_limits=None
    )
    tc.assertEqual(
        sp.ExtractionOptions(
            max_file_size=0, annotations_in_text=True, include_attachments=False
        ),
        updated,
    )
    tc.assertEqual(1, original.max_file_size)
    tc.assertFalse(original.include_images)
    tc.assertIs(limits, original.zip_bomb_limits)
    with tc.assertRaises(sp.InvalidConfigurationError) as raised:
        replace(original, max_file_size=-1)
    tc.assertEqual("max_file_size must be non-negative", str(raised.exception))


def test_archive_policy_validation_on_options() -> None:
    """Validate shared and overridden archive policies before extraction."""
    defaults = sp.ExtractionOptions()
    tc.assertEqual("warn", defaults.archive_errors)
    for policy in ("", "ignore", " "):
        with tc.subTest(policy=policy):
            with tc.assertRaises(sp.InvalidConfigurationError) as invalid:
                sp.ExtractionOptions(archive_errors=cast(Any, policy))
            tc.assertEqual(
                "archive_errors must be 'warn', 'raise' or 'raise_after'",
                str(invalid.exception),
            )
    with tc.assertRaises(TypeError) as wrong_type:
        replace(defaults, archive_errors=cast(Any, None))
    tc.assertEqual("archive_errors must be a string", str(wrong_type.exception))


def test_shared_and_derived_archive_policies(tmp_path: Path) -> None:
    """Apply the shared policy to files, bytes and raw mail attachments.

    Args:
        tmp_path: Temporary directory for the archive.
    """
    data = _make_zip_bytesio({"bad.docx": b"bad", "ok.txt": b"OK"}).getvalue()
    path = tmp_path / "bundle.zip"
    path.write_bytes(data)
    mail = sp.ExtractedDocument(
        "eml", attachments=[sp.Attachment(path.name, data=data)]
    )
    options = sp.ExtractionOptions(archive_errors="raise_after")
    for documents in (
        sp.read_file(path, options=options),
        sp.read_bytes(data, filename=path, options=options),
        mail.iter_attachment_documents(options=options),
    ):
        tc.assertEqual("OK", next(documents).full_text)
        with tc.assertRaises(sp.ArchiveExtractionError) as raised:
            next(documents)
        tc.assertEqual(
            ["bad.docx"], [item.member for item in raised.exception.failures]
        )

    (document,) = sp.read_file(path, options=replace(options, archive_errors="warn"))
    tc.assertEqual("OK", document.full_text)
    with tc.assertRaises(sp.ArchiveExtractionError):
        next(
            sp.read_bytes(
                data, filename=path, options=replace(options, archive_errors="raise")
            )
        )
    tc.assertEqual("raise_after", options.archive_errors)


def test_attachment_record_traversal_uses_archive_policy() -> None:
    """Report a failed archive when recursive traversal looks for child records."""
    data = _make_zip_bytesio({"bad.docx": b"bad"}).getvalue()
    attachment = sp.Attachment("bundle.zip", data=data)
    mail = sp.ExtractedDocument("eml", attachments=[attachment])
    options = sp.ExtractionOptions(archive_errors="raise")
    records = mail.iter_attachments(recursive=True, options=options)
    tc.assertIs(attachment, next(records))
    with tc.assertRaises(sp.ArchiveExtractionError) as raised:
        next(records)
    tc.assertEqual("bundle.zip", raised.exception.archive_path)


def test_batch_reports_archive_failure_with_shared_options(tmp_path: Path) -> None:
    """Stop a single archive early while continuing the batch by default.

    Args:
        tmp_path: Temporary directory for the archive.
    """
    path = tmp_path / "bundle.zip"
    path.write_bytes(
        _make_zip_bytesio({"bad.docx": b"bad", "ok.txt": b"OK"}).getvalue()
    )
    options = sp.ExtractionOptions(archive_errors="raise")
    reports: list[sp.BatchFileResult] = []
    documents = sp.read_folder(
        tmp_path, ["zip"], options=options, on_file_result=reports.append
    )
    tc.assertEqual([], list(documents))
    tc.assertEqual(1, len(reports))
    tc.assertEqual(path, reports[0].path)
    tc.assertEqual(0, reports[0].documents_extracted)
    tc.assertIsInstance(reports[0].error, sp.ArchiveExtractionError)

    (document,) = sp.read_folder(
        tmp_path, ["zip"], options=replace(options, archive_errors="warn")
    )
    tc.assertEqual("OK", document.full_text)
    with tc.assertRaises(sp.ArchiveExtractionError):
        next(
            sp.read_folder(
                tmp_path,
                ["zip"],
                errors="raise",
                options=sp.ExtractionOptions(archive_errors="raise_after"),
            )
        )
    tc.assertEqual("raise", options.archive_errors)


def test_reuse_options_across_readers(tmp_path: Path) -> None:
    """Apply one configuration to disk, memory and folder reads.

    Args:
        tmp_path: Isolated folder for a single document.
    """
    path = tmp_path / "report.docx"
    data = _WORD.read_bytes()
    path.write_bytes(data)
    options = sp.ExtractionOptions(include_images=False, annotations_in_text=True)

    (file_doc,) = sp.read_file(path, options=options)
    (bytes_doc,) = sp.read_bytes(data, filename=path, options=options)
    (batch_doc,) = sp.read_folder(tmp_path, ["docx"], options=options)

    for document in (file_doc, bytes_doc, batch_doc):
        tc.assertEqual(_ANNOTATED, document.full_text)
        tc.assertEqual([], list(document.iter_images()))


def test_nested_attachments_use_options_only_when_supplied() -> None:
    """Propagate settings to grandchildren without saving them on the message."""
    mail = _nested_mail()
    options = sp.ExtractionOptions(include_images=False, annotations_in_text=True)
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


def test_derived_attachment_options_preserve_other_settings() -> None:
    """Allow explicit default values to override individual shared settings."""
    mail = _nested_mail()
    options = sp.ExtractionOptions(include_images=False, annotations_in_text=True)
    _, word = mail.iter_attachment_documents(
        recursive=True, options=replace(options, include_images=True)
    )
    tc.assertEqual(_ANNOTATED, word.full_text)
    tc.assertEqual(1, len(list(word.iter_images())))
    tc.assertFalse(options.include_images)

    (child,) = mail.iter_attachment_documents(
        recursive=True, options=sp.ExtractionOptions(include_attachments=False)
    )
    tc.assertEqual([], child.attachments)
    tc.assertEqual(
        mail.attachments,
        list(
            mail.iter_attachments(
                recursive=True, options=sp.ExtractionOptions(include_attachments=False)
            )
        ),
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
        next(
            mail.iter_attachment_documents(
                options=sp.ExtractionOptions(max_file_size=1)
            )
        )


def test_nested_zip_limits_and_explicit_reset() -> None:
    """Check ZIP limits at the Word grandchild and allow a per-call reset."""
    mail = _nested_mail()
    options = sp.ExtractionOptions(zip_bomb_limits=sp.ZipBombLimits(max_entries=1))
    with tc.assertRaises(sp.ExtractionZipBombError):
        list(mail.iter_attachment_documents(recursive=True, options=options))
    _, word = mail.iter_attachment_documents(
        recursive=True, options=replace(options, zip_bomb_limits=None)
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
    tc.assertTrue(defaults.include_images)
    tc.assertFalse(defaults.force_plain_text)
    tc.assertTrue(defaults.include_attachments)
    tc.assertFalse(defaults.annotations_in_text)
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

    (file_doc,) = sp.read_file(path, options=replace(options, max_file_size=0))
    (bytes_doc,) = sp.read_bytes(b"Hello", options=replace(options, max_file_size=0))
    (batch_doc,) = sp.read_folder(tmp_path, options=replace(options, max_file_size=0))
    tc.assertEqual("Hello", file_doc.full_text)
    tc.assertEqual("Hello", bytes_doc.full_text)
    tc.assertEqual("Hello", batch_doc.full_text)
    with tc.assertRaises(sp.ExtractionFileTooLargeError):
        sp.read_file(path, options=options)
    tc.assertEqual(1, options.max_file_size)


# Configuration errors


def test_default_folder_selection(tmp_path: Path) -> None:
    """Read supported files recursively when the filter is omitted or None.

    Args:
        tmp_path: Temporary directory containing mixed file types.
    """
    child = tmp_path / "nested"
    child.mkdir()
    (tmp_path / "first.txt").write_bytes(b"First")
    (child / "second.md").write_bytes(b"Second")
    (child / "skip.unknown").write_bytes(b"Unknown")

    for documents in (
        sp.read_folder(tmp_path),
        sp.read_folder(tmp_path, extensions=None),
    ):
        tc.assertEqual(["First", "Second"], [doc.full_text for doc in documents])


def test_removed_folder_api() -> None:
    """Remove the old folder reader from the public API."""
    tc.assertFalse(hasattr(sp, "read_many"))
    tc.assertNotIn("read_many", sp.__all__)


def test_folder_rejects_malformed_extensions(tmp_path: Path) -> None:
    """Reject invalid extension filters before beginning traversal.

    Args:
        tmp_path: Existing directory for eager configuration checks.
    """
    for value in ("txt", b"txt", 1, [None], ["pdf", 1]):
        with tc.subTest(value=value), tc.assertRaises(TypeError):
            sp.read_folder(tmp_path, extensions=cast(Any, value))
    for extensions in ([], [""], ["  "], ["."], ["txt", " . "]):
        with (
            tc.subTest(extensions=extensions),
            tc.assertRaises(sp.InvalidConfigurationError),
        ):
            sp.read_folder(tmp_path, extensions=extensions)


def test_folder_filter_applies_to_forced_text(tmp_path: Path) -> None:
    """Normalize explicit filters once and report only matching files.

    Args:
        tmp_path: Temporary directory for a custom extension and a text file.
    """
    path = tmp_path / "first.Custom"
    path.write_bytes(b"First")
    (tmp_path / "second.txt").write_bytes(b"Second")
    reports: list[sp.BatchFileResult] = []
    extensions = [" CUSTOM ", ".custom"]
    documents = sp.read_folder(
        tmp_path,
        extensions=extensions,
        options=sp.ExtractionOptions(force_plain_text=True),
        on_file_result=reports.append,
    )
    extensions.clear()
    tc.assertEqual(["First"], [doc.full_text for doc in documents])
    tc.assertEqual([sp.BatchFileResult(path=path, documents_extracted=1)], reports)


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
        sp.read_file(
            tmp_path / "missing.txt", options=sp.ExtractionOptions(max_file_size=-1)
        )
    with tc.assertRaises(sp.InvalidConfigurationError):
        sp.read_folder(
            tmp_path, [".txt"], options=sp.ExtractionOptions(max_file_size=-1)
        )
    with tc.assertRaises(sp.InvalidConfigurationError):
        sp.read_bytes(
            b"", extension="txt", options=sp.ExtractionOptions(max_file_size=-1)
        )


def test_attachment_traversal_configuration() -> None:
    """Check invalid traversal depths and attachment size limits."""
    mail = sp.ExtractedDocument(format="eml")
    for iterate in (mail.iter_attachments, mail.iter_attachment_documents):
        with tc.subTest(iterator=iterate.__name__):
            with tc.assertRaises(sp.InvalidConfigurationError) as depth:
                next(iterate(max_depth=-1))
            tc.assertEqual("max_depth must be non-negative", str(depth.exception))
            with tc.assertRaises(sp.InvalidConfigurationError) as size:
                next(iterate(options=sp.ExtractionOptions(max_file_size=-1)))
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

    documents = list(
        read_bytes(
            data,
            extension="zip",
            options=sp.ExtractionOptions(zip_bomb_limits=relaxed_limits),
        )
    )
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

    assert list(
        read_file(
            archive_path, options=sp.ExtractionOptions(zip_bomb_limits=relaxed_limits)
        )
    )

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
        options=sp.ExtractionOptions(zip_bomb_limits=relaxed_limits),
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
                options=sp.ExtractionOptions(zip_bomb_limits=strict_limits),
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
            list(
                read_bytes(
                    data,
                    extension="zip",
                    options=sp.ExtractionOptions(zip_bomb_limits=limits),
                )
            )
        except ExtractionZipBombError:
            return False
        return True

    with ThreadPoolExecutor(max_workers=2) as executor:
        relaxed_result = executor.submit(extract, relaxed_limits)
        default_result = executor.submit(extract, None)

    assert relaxed_result.result() is True
    assert default_result.result() is False


def test_read_folder_forwards_limits_to_each_file(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Batch extraction should forward one limits object to every file call."""
    (tmp_path / "first.txt").write_text("first")
    (tmp_path / "second.txt").write_text("second")
    limits = ZipBombLimits(max_entries=123)
    received_limits: list[ZipBombLimits | None] = []
    original_read_file = read_folder.__globals__["read_file"]

    def recording_read_file(path: Any, **kwargs: Any) -> Any:
        """Record the limits forwarded to each file extraction."""
        received_limits.append(kwargs["options"].zip_bomb_limits)
        return original_read_file(path, **kwargs)

    monkeypatch.setattr("sharepoint2text._api.read_file", recording_read_file)

    documents = list(
        read_folder(
            tmp_path,
            extensions=[".txt"],
            options=sp.ExtractionOptions(zip_bomb_limits=limits),
        )
    )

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
                options=sp.ExtractionOptions(zip_bomb_limits=cast(Any, object())),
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
