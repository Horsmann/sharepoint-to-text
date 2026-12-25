"""Check explicit extraction settings across readers and nested attachments."""

from email.message import EmailMessage
from pathlib import Path
from typing import cast
from unittest import TestCase

import sharepoint2text as sp

tc = TestCase()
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
