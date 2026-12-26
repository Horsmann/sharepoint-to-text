"""Check public format discovery and in-memory source identity."""

import io
import tarfile
from pathlib import Path
from unittest import TestCase

import sharepoint2text as sp
from sharepoint2text.tests.test_cli import EXPECTED_FORMATS

tc = TestCase()


def test_format_discovery_matches_advertised_formats() -> None:
    """Expose the complete CLI catalog, including aliases and compound extensions."""
    lines = EXPECTED_FORMATS.splitlines()[1:]
    extensions = [ext for line in lines if line[0] == "." for ext in line.split(", ")]
    media = [line[2:] for line in lines if line[0] == " "]
    tc.assertEqual(tuple(sorted(extensions)), sp.supported_extensions())
    tc.assertEqual(tuple(sorted(media)), sp.supported_mime_types())
    tc.assertTrue({"supported_extensions", "supported_mime_types"} <= set(sp.__all__))


def test_keep_supplied_filename_and_path() -> None:
    """Route by suffix and preserve source spelling without resolving local files."""
    (doc,) = sp.read_bytes(b"Title", filename=Path("Documents/Case/Report.TXT"))
    tc.assertEqual("txt", doc.format)
    tc.assertEqual("Report.TXT", doc.source.filename)
    tc.assertEqual(".TXT", doc.source.extension)
    tc.assertEqual("Documents/Case/Report.TXT", doc.source.path)
    tc.assertEqual("Documents/Case", doc.source.folder)
    tc.assertEqual("Title", doc.full_text)


def test_filename_and_routing_are_independent() -> None:
    """Honor explicit routing, MIME fallback and forced text while keeping the name."""
    for name, options, expected in (
        ("A.TXT", {"extension": "md"}, "md"),
        ("A.TXT", {"mime_type": "text/markdown"}, "txt"),
        ("A.unknown", {"mime_type": "text/plain"}, "txt"),
        ("Report", {"mime_type": "text/plain"}, "txt"),
        ("A.pdf", {"options": sp.ExtractionOptions(force_plain_text=True)}, "txt"),
    ):
        with tc.subTest(name=name, options=options):
            (doc,) = sp.read_bytes(b"abc", filename=name, **options)
            tc.assertEqual(expected, doc.format)
            tc.assertEqual(name, doc.source.path)
            tc.assertEqual(name, doc.source.filename)
            tc.assertIsNone(doc.source.folder)


def test_filename_for_compound_archive_keeps_member_paths() -> None:
    """Keep both container and member identity for in-memory archives."""
    data = io.BytesIO()
    with tarfile.open(fileobj=data, mode="w:gz") as archive:
        info = tarfile.TarInfo("Team/Note.TXT")
        info.size = 3
        archive.addfile(info, io.BytesIO(b"abc"))
    (doc,) = sp.read_bytes(data, filename="Sales/Docs.TAR.GZ")
    tc.assertEqual("Sales/Docs.TAR.GZ!/Team/Note.TXT", doc.source.path)
    tc.assertEqual("Sales/Docs.TAR.GZ!/Team", doc.source.folder)
    tc.assertEqual("Note.TXT", doc.source.filename)


def test_invalid_filename() -> None:
    """Reject missing names and leave the original hint-only API unchanged."""
    for name in ("", "  ", "dir/", "a\x00b"):
        with tc.subTest(name=name), tc.assertRaises(ValueError) as raised:
            sp.read_bytes(b"abc", filename=name, extension="txt")
        tc.assertEqual("filename must contain a file name", str(raised.exception))
    (doc,) = sp.read_bytes(b"abc", extension=".TXT")
    tc.assertEqual("in_memory.txt", doc.source.filename)
