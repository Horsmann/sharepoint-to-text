"""Verify input size limits across the public extraction API."""

from pathlib import Path
from unittest import TestCase

import sharepoint2text as sp

tc = TestCase()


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
