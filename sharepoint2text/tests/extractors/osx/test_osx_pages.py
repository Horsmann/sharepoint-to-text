"""Verify Apple Pages extraction through the public API."""

import io
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp
from sharepoint2text.tests.extractors.osx.test_osx_numbers import _field, _record, _ref

tc = TestCase()
_SAMPLE = Path("sharepoint2text/tests/resources/osx_formats/pages_sample.pages")
_INTRO = "This is a text file\n\nTitle\nThis is a title\n\n"
_FIRST = (
    "Chapter 1\nThis is a chapter\n\nSection 1.1\nThis is a section in the chapter\n"
    "[image-24.png]\n[table-1.csv]\n\n\n[chart-1.csv]\n"
)
_SECOND = "Chapter 2\nAnother chapter\n\n"


def test_pages_document() -> None:
    """Check body markers, heading hierarchy and the selected contents styles."""
    (doc,) = sp.read_file(_SAMPLE)
    tc.assertEqual("pages", doc.format)
    tc.assertEqual("application/vnd.apple.pages", doc.source.media_type)
    tc.assertEqual("Title", doc.metadata.title)
    tc.assertEqual(_INTRO + _FIRST + _SECOND, doc.full_text)
    (unit,) = doc.units
    tc.assertEqual("document", unit.kind)
    tc.assertEqual(["Title"], unit.properties["pages.titles"])
    tc.assertEqual(
        [
            {
                "text": "Chapter 1",
                "level": 1,
                "children": [{"text": "Section 1.1", "level": 2, "children": []}],
            },
            {"text": "Chapter 2", "level": 1, "children": []},
        ],
        unit.properties["pages.outline"],
    )
    tc.assertEqual(
        [
            sp.TableOfContents(
                name="Standard TOC",
                entries=[
                    sp.TocEntry(name="Chapter 1", text=_FIRST),
                    sp.TocEntry(name="Chapter 2", text=_SECOND),
                ],
            )
        ],
        doc.tables_of_contents,
    )


def test_pages_objects() -> None:
    """Check original image bytes, typed table cells and cached chart values."""
    (doc,) = sp.read_file(_SAMPLE, options=sp.ExtractionOptions(include_images=True))
    (unit,) = doc.units
    (image,) = unit.images
    filename = "Bildschirmfoto 2026-12-26 um 10.37.16-24.png"
    tc.assertEqual(filename, image.filename)
    tc.assertEqual("image/png", image.media_type)
    with ZipFile(_SAMPLE) as package:
        tc.assertEqual(package.read("Data/" + filename), image.data)
    tc.assertEqual(
        [
            sp.Table(
                name="Tabelle 1",
                rows=[["A", "B"], [100, 6000], [200, 7000], [300, 9000]],
            )
        ],
        unit.tables,
    )
    tc.assertEqual(
        [
            {
                "categories": ["April", "Mai", "Juni", "Juli"],
                "series": [
                    {"name": "Region 1", "values": [17, 26, 53, 96]},
                    {"name": "Region 2", "values": [55, 43, 70, 58]},
                ],
            }
        ],
        unit.properties["pages.charts"],
    )


def test_pages_mime_without_images() -> None:
    """Preserve text positions when image bytes are skipped."""
    (doc,) = sp.read_bytes(
        _SAMPLE.read_bytes(),
        mime_type="application/vnd.apple.pages",
        options=sp.ExtractionOptions(include_images=False),
    )
    tc.assertEqual([], doc.units[0].images)
    tc.assertEqual(_INTRO + _FIRST + _SECOND, doc.full_text)


def test_invalid_pages() -> None:
    """Reject malformed input and ZIPs without a Pages document."""
    stream = io.BytesIO()
    with ZipFile(stream, "w"):
        pass
    for data in (b"invalid", stream.getvalue()):
        with tc.subTest(data=data), tc.assertRaises(sp.ExtractionFailedError):
            list(sp.read_bytes(data, extension="pages"))


def test_pages_storage_offsets() -> None:
    """Count UTF-16 offsets and preserve a heading whose parent is absent."""
    style = _field(1, _field(2, b"paragraphstyle-Heading 2"))
    run = _field(1, _field(1, 1 + 2) + _ref(2, 3))
    body = _field(3, "😀\nHeading".encode()) + _field(5, run)
    records = (
        _record(1, 10000, b"")
        + _record(2, 2001, body)
        + _record(3, 2022, style)
        + _record(4, 2001, _field(1, 1) + _field(3, b"Note"))
    )
    stream = io.BytesIO()
    with ZipFile(stream, "w") as package:
        package.writestr("Index/Document.iwa", records)
    (doc,) = sp.read_bytes(stream.getvalue(), filename="Example.PAGES")
    tc.assertEqual("😀\nHeading", doc.full_text)
    tc.assertIsNone(doc.metadata.title)
    tc.assertEqual([], doc.tables_of_contents)
    tc.assertEqual(
        [{"text": "Heading", "level": 2, "children": []}],
        doc.units[0].properties["pages.outline"],
    )
    tc.assertEqual(
        [{"id": 4, "text": "Note"}], doc.units[0].properties["pages.additional_text"]
    )


def test_pages_zip_limits() -> None:
    """Apply configured archive limits before reading the Pages index."""
    with tc.assertRaises(sp.ExtractionZipBombError):
        list(
            sp.read_file(
                _SAMPLE,
                options=sp.ExtractionOptions(
                    zip_bomb_limits=sp.ZipBombLimits(max_single_uncompressed_bytes=1)
                ),
            )
        )
