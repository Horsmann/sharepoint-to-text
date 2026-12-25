"""Verify the public boundary between configuration and input errors."""

from pathlib import Path
from typing import cast
from unittest import TestCase

import sharepoint2text as sp
from sharepoint2text.parsing.models.codec import BinaryMode

tc = TestCase()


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
