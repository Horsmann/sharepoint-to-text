"""Verify pypdf limit isolation, PDF table extraction, and table utilities."""

from __future__ import annotations

import sys
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from threading import Event
from typing import BinaryIO, Generator
from unittest import TestCase
from unittest.mock import ANY, patch

import pypdf.filters
import pytest
from pypdf import PageObject, PdfWriter, apply_configuration, get_configuration
from pypdf.generic import (
    ArrayObject,
    ContentStream,
    DecodedStreamObject,
    DictionaryObject,
    NameObject,
    NullObject,
    NumberObject,
    RectangleObject,
)

import sharepoint2text as sp
import sharepoint2text._api as extraction_api
from sharepoint2text import (
    ExtractedDocument,
    ExtractionFailedError,
    read_bytes,
    read_file,
)
from sharepoint2text.parsing.extractors.pdf.pdf_extractor import read_pdf
from sharepoint2text.parsing.extractors.pdf.tables import pdf_layout
from sharepoint2text.parsing.extractors.pdf.tables.pdf_layout import (
    Fragment,
    Rule,
    read_layout,
)
from sharepoint2text.parsing.extractors.pdf.tables.table_extractor import (
    _cell_text,
    _extra_cuts,
    _make_table,
    _matrix_grid,
    _visible_layout,
    extract_page_tables,
)
from sharepoint2text.parsing.models import ContentUnit, Table

tc = TestCase()


def _current_pypdf_limits() -> dict[str, object]:
    """Return the active pypdf decompression limits."""
    return {
        attribute: getattr(get_configuration(), attribute)
        for attribute in extraction_api._PYPDF_LIMIT_ATTRIBUTES
    }


def _failing_extractor(
    file_like: BinaryIO, path: str | None
) -> Generator[ExtractedDocument, None, None]:
    """Fail while asserting that the relaxed limit is active."""
    del file_like, path
    assert set(_current_pypdf_limits().values()) == {sys.maxsize}
    raise ValueError("simulated PDF failure")
    yield  # pragma: no cover


@dataclass
class _ConcurrentLimitProbe:
    """Coordinate two fake PDF extractors and record their active limits."""

    relaxed_started: Event = field(default_factory=Event)
    release_relaxed: Event = field(default_factory=Event)
    strict_started: Event = field(default_factory=Event)
    observed_limits: dict[bytes, dict[str, object]] = field(default_factory=dict)

    def extract(
        self, file_like: BinaryIO, path: str | None
    ) -> Generator[ExtractedDocument, None, None]:
        """Record active limits and pause the relaxed extraction."""
        del path
        marker = file_like.read()
        self.observed_limits[marker] = _current_pypdf_limits()
        if marker == b"relaxed":
            self.relaxed_started.set()
            assert self.release_relaxed.wait(timeout=2)
        else:
            self.strict_started.set()
        yield ExtractedDocument(format="pdf")


def _run_concurrent_extractions(probe: _ConcurrentLimitProbe) -> None:
    """Run a relaxed PDF call concurrently with a strict PDF call."""
    with ThreadPoolExecutor(max_workers=2) as executor:
        relaxed = executor.submit(
            list,
            read_bytes(
                b"relaxed",
                extension="pdf",
                options=sp.ExtractionOptions(
                    max_file_size=0, pdf_decompression_limit=0
                ),
            ),
        )
        assert probe.relaxed_started.wait(timeout=1)
        strict = executor.submit(
            list,
            read_bytes(
                b"strict",
                extension="pdf",
                options=sp.ExtractionOptions(max_file_size=10),
            ),
        )
        try:
            assert not probe.strict_started.wait(timeout=0.1)
        finally:
            probe.release_relaxed.set()
        relaxed.result(timeout=2)
        strict.result(timeout=2)


def test_input_size_never_changes_active_pdf_limits() -> None:
    """Honor a caller's strict pypdf limit even with input size checks disabled."""
    path = Path(__file__).parent / "resources" / "pdf" / "sample.pdf"
    data = path.read_bytes()
    with apply_configuration(zlib_maximum_output_length=1):
        for limit in (0, 100 * 1024**2, 500 * 1024**2):
            options = sp.ExtractionOptions(max_file_size=limit)
            with tc.subTest(limit=limit):
                with tc.assertRaises(sp.ExtractionFileTooLargeError):
                    next(sp.read_file(path, options=options))
                with tc.assertRaises(sp.ExtractionFileTooLargeError):
                    next(sp.read_bytes(data, extension="pdf", options=options))
                tc.assertEqual(1, get_configuration().zlib_maximum_output_length)


def test_independent_pdf_limit_applies_to_archive_members() -> None:
    """Reject an oversized PDF stream and restore limits before the next yield."""
    path = Path(__file__).parent / "resources" / "pdf" / "sample.pdf"
    data = BytesIO()
    with zipfile.ZipFile(data, "w") as archive:
        archive.write(path, "sample.pdf")
        archive.writestr("last.txt", "Last")
    options = sp.ExtractionOptions(
        max_file_size=0, pdf_decompression_limit=1, archive_errors="raise_after"
    )
    original = _current_pypdf_limits()
    documents = sp.read_bytes(data, filename="bundle.zip", options=options)
    tc.assertEqual("Last", next(documents).full_text)
    tc.assertEqual(original, _current_pypdf_limits())
    with tc.assertRaises(sp.ArchiveExtractionError) as raised:
        next(documents)
    (failure,) = raised.exception.failures
    tc.assertEqual("sample.pdf", failure.member)
    tc.assertEqual("ExtractionFileTooLargeError", failure.error_type)
    tc.assertEqual(original, _current_pypdf_limits())


def test_pdf_limit_fits_platform_stream_size() -> None:
    """Reject limits that would overflow the native decompressor."""
    options = sp.ExtractionOptions(pdf_decompression_limit=sys.maxsize)
    tc.assertEqual(sys.maxsize, options.pdf_decompression_limit)
    with tc.assertRaises(sp.InvalidConfigurationError) as raised:
        sp.ExtractionOptions(pdf_decompression_limit=sys.maxsize + 1)
    tc.assertEqual(
        f"pdf_decompression_limit must not exceed {sys.maxsize}", str(raised.exception)
    )


def test_non_pdf_extraction_does_not_modify_pypdf_limits() -> None:
    """Verify non-PDF calls cannot relax process-wide pypdf settings."""
    original_limits = _current_pypdf_limits()

    assert list(
        read_bytes(
            b"plain text",
            extension="txt",
            options=sp.ExtractionOptions(max_file_size=0, pdf_decompression_limit=0),
        )
    )

    assert _current_pypdf_limits() == original_limits


@pytest.mark.parametrize(
    ("max_file_size", "pdf_decompression_limit"),
    [(0, 0), (100 * 1024 * 1024, 100 * 1024 * 1024), (10, None)],
)
def test_pdf_scope_uses_configuration_without_mutating_legacy_limits(
    max_file_size: int,
    pdf_decompression_limit: int | None,
) -> None:
    """Verify overrides use pypdf's public configuration and restore it.

    Args:
        max_file_size: Input size limit in bytes.
        pdf_decompression_limit: Independent PDF setting for each original scenario.

    Returns:
        None.
    """
    legacy_limit = pypdf.filters.ZLIB_MAX_OUTPUT_LENGTH
    with apply_configuration(zlib_maximum_output_length=1234):
        original = get_configuration()
        expected = sys.maxsize if max_file_size == 0 else max_file_size
        if max_file_size == 10:
            expected = original.zlib_maximum_output_length
        options = sp.ExtractionOptions(
            max_file_size=max_file_size, pdf_decompression_limit=pdf_decompression_limit
        )
        with extraction_api._pypdf_limits_scope(options):
            assert get_configuration().zlib_maximum_output_length == expected
            assert pypdf.filters.ZLIB_MAX_OUTPUT_LENGTH == legacy_limit
            assert (
                get_configuration().array_maximum_element_count
                == original.array_maximum_element_count
            )
        assert get_configuration() is original


def test_pdf_limits_are_restored_before_a_result_is_yielded() -> None:
    """Verify a suspended public generator exposes no relaxed pypdf limits."""
    original_limits = _current_pypdf_limits()
    pdf_path = Path(__file__).parent / "resources" / "pdf" / "sample.pdf"
    documents = read_file(
        pdf_path,
        options=sp.ExtractionOptions(max_file_size=0, pdf_decompression_limit=0),
    )

    try:
        assert next(documents).format == "pdf"
        assert _current_pypdf_limits() == original_limits
    finally:
        documents.close()

    assert _current_pypdf_limits() == original_limits


def test_pdf_limits_are_restored_after_extraction_failure(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verify extractor exceptions cannot leak relaxed pypdf limits."""
    original_limits = _current_pypdf_limits()

    monkeypatch.setattr(
        extraction_api, "_get_extractor", lambda *args, **kwargs: _failing_extractor
    )

    with pytest.raises(ExtractionFailedError, match="Failed to extract"):
        list(
            read_bytes(
                b"%PDF",
                extension="pdf",
                options=sp.ExtractionOptions(
                    max_file_size=0, pdf_decompression_limit=0
                ),
            )
        )

    assert _current_pypdf_limits() == original_limits


def test_concurrent_pdf_calls_cannot_observe_relaxed_limits(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Verify strict PDF parsing waits for a concurrent relaxed call."""
    original_limits = _current_pypdf_limits()
    probe = _ConcurrentLimitProbe()

    monkeypatch.setattr(
        extraction_api, "_get_extractor", lambda *args, **kwargs: probe.extract
    )
    _run_concurrent_extractions(probe)

    assert set(probe.observed_limits[b"relaxed"].values()) == {sys.maxsize}
    assert probe.observed_limits[b"strict"] == original_limits
    assert _current_pypdf_limits() == original_limits


# PDF table extraction

# Two 16-point rows, with room for three blank bands on either side.
_GRID = (
    b"10 120 m 160 120 l 10 104 m 160 104 l 10 88 m 160 88 l "
    b"10 88 m 10 120 l 80 88 m 80 120 l 160 88 m 160 120 l S "
)
_TEXT = (
    b"BT /F1 10 Tf 20 108 Td (Item) Tj 70 0 Td (Code) Tj "
    b"-70 -16 Td (Hat) Tj 70 0 Td (001) Tj ET "
)


def _cropped_page(operations: bytes) -> PageObject:
    """Build a cropped PDF page with a Helvetica text resource."""
    page = PdfWriter().add_blank_page(width=200, height=200)
    page.cropbox = RectangleObject([11, 20, 160, 180])
    font = DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    page[NameObject("/Resources")] = DictionaryObject(
        {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font})}
    )
    content = DecodedStreamObject()
    content.set_data(operations)
    page[NameObject("/Contents")] = content
    return page


def _font(glyph: str) -> DictionaryObject:
    """Map the H in Hat to the specified Type 1 glyph."""
    encoding = DictionaryObject(
        {
            NameObject("/Differences"): ArrayObject(
                [NumberObject(ord("H")), NameObject(glyph)]
            )
        }
    )
    return DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
            NameObject("/Encoding"): encoding,
        }
    )


def _report(glyph: str) -> BytesIO:
    """Reuse a font under two names, then rebind the first name to another font."""
    writer = PdfWriter()
    shared = writer._add_object(_font(glyph))
    other = writer._add_object(_font("/B"))
    for alias, reference in (("/F1", shared), ("/F2", shared), ("/F1", other)):
        page = writer.add_page(
            _cropped_page(_GRID + _TEXT.replace(b"/F1", alias.encode()))
        )
        page["/Resources"][NameObject("/Font")] = DictionaryObject(
            {NameObject(alias): reference}
        )
    stream = BytesIO()
    writer.write(stream)
    return stream


def test_layout_builds_each_shared_font_once() -> None:
    """Resolve aliases by reference and keep same-name font subsets distinct."""
    stream = _report("/C")
    with patch.object(
        pdf_layout, "_layout_font", wraps=pdf_layout._layout_font
    ) as build:
        (document,) = read_pdf(stream)

    first, second, third = document.units
    cat = Table(rows=[["Item", "Code"], ["Cat", "001"]])
    tc.assertEqual([cat], first.tables)
    tc.assertEqual([cat], second.tables)
    tc.assertEqual([Table(rows=[["Item", "Code"], ["Bat", "001"]])], third.tables)
    tc.assertEqual(2, build.call_count)


def test_font_numbers_are_local_to_each_pdf() -> None:
    """Decode identical object numbers with the current document's glyph map."""
    (first,) = read_pdf(_report("/C"))
    (second,) = read_pdf(_report("/R"))

    tc.assertEqual(
        [Table(rows=[["Item", "Code"], ["Cat", "001"]])], first.units[0].tables
    )
    tc.assertEqual(
        [Table(rows=[["Item", "Code"], ["Rat", "001"]])], second.units[0].tables
    )


def test_direct_and_invalid_font_resources_stay_out_of_cache() -> None:
    """Decode inline font dictionaries locally and ignore malformed entries."""
    page = _cropped_page(_GRID + _TEXT)
    fonts = page["/Resources"]["/Font"]
    fonts[NameObject("/F1")] = _font("/C")
    fonts[NameObject("/Invalid")] = NumberObject(0)
    cache: pdf_layout.FontCache = {}

    tables = extract_page_tables(page, font_cache=cache)

    tc.assertEqual([Table(rows=[["Item", "Code"], ["Cat", "001"]])], tables)
    tc.assertEqual({}, cache)


def _table_pdf() -> BytesIO:
    """Put the grid and text in separate streams and append a blank page."""
    page = _cropped_page(
        b"10 120 m 160 120 l 10 104 m 160 104 l 10 88 m 160 88 l "
        b"10 88 m 10 120 l 80 88 m 80 120 l 160 88 m 160 120 l S"
    )
    text = DecodedStreamObject()
    text.set_data(
        b"BT /F1 10 Tf 20 108 Td (Item) Tj 70 0 Td (Code) Tj "
        b"-70 -16 Td (Hat) Tj 70 0 Td (001) Tj ET"
    )
    writer = PdfWriter()
    page = writer.add_page(page)
    page[NameObject("/Contents")] = ArrayObject(
        [page.raw_get("/Contents"), writer._add_object(text)]
    )
    writer.add_blank_page(width=200, height=200)
    stream = BytesIO()
    writer.write(stream)
    return stream


def test_text_and_table_share_one_parse() -> None:
    """Parse a multi-stream page once while preserving text and table boundaries."""
    stream = _table_pdf()
    with patch.object(
        ContentStream,
        "_parse_content_stream",
        autospec=True,
        side_effect=ContentStream._parse_content_stream,
    ) as parse:
        (document,) = read_pdf(stream)

    first, blank = document.units
    tc.assertEqual("Item Code\nHat 001", first.text)
    tc.assertEqual([Table(rows=[["Item", "Code"], ["Hat", "001"]])], first.tables)
    tc.assertEqual(ContentUnit(number=2, kind="page"), blank)
    parse.assert_called_once()


def test_null_contents_keep_an_empty_page() -> None:
    """Treat an explicit null content stream like a missing stream."""
    writer = PdfWriter()
    page = writer.add_page(_cropped_page(b""))
    page[NameObject("/Contents")] = NullObject()
    stream = BytesIO()
    writer.write(stream)

    (document,) = read_pdf(stream)

    tc.assertEqual([ContentUnit(number=1, kind="page")], document.units)


def test_image_captions_share_the_table_stream() -> None:
    """Parse once and decode PDFDocEncoding and UTF-16 captions in paint order."""
    page = _cropped_page(
        _GRID + _TEXT + b"/Figure <</MCID 0>> BDC /Photo Do EMC "
        b"/P <</MCID 1>> BDC BT /F1 10 Tf [(Caf) 10 <E9>] TJ ET EMC "
        b"/Figure <</MCID 2 /ActualText <FEFF03A9>>> BDC /Photo Do "
        b"BT /F1 10 Tf (placeholder) Tj ET EMC"
    )
    image = DecodedStreamObject()
    image[NameObject("/Subtype")] = NameObject("/Image")
    image.set_data(b"image")
    page["/Resources"][NameObject("/XObject")] = DictionaryObject(
        {NameObject("/Photo"): image}
    )
    writer = PdfWriter()
    writer.add_page(page)
    stream = BytesIO()
    writer.write(stream)
    with patch.object(
        ContentStream,
        "_parse_content_stream",
        autospec=True,
        side_effect=ContentStream._parse_content_stream,
    ) as parse:
        (document,) = read_pdf(stream)

    first, second = document.units[0].images
    tc.assertEqual(
        [Table(rows=[["Item", "Code"], ["Hat", "001"]])], document.units[0].tables
    )
    tc.assertEqual("Café", first.caption)
    tc.assertEqual("Ω", second.caption)
    tc.assertEqual(b"image", first.data)
    tc.assertEqual(b"image", second.data)
    parse.assert_called_once()


def test_short_glyph_measurements_are_local_to_page_and_spacing() -> None:
    """Reuse identical glyphs while measuring different spacing and pages separately."""
    page = _cropped_page(b"BT /F1 10 Tf 20 100 Td (A) Tj (A) Tj 2 Tc (A) Tj (A) Tj ET")
    font = pdf_layout.Font
    with patch.object(font, "decode", autospec=True, side_effect=font.decode) as decode:
        parts, _, _ = read_layout(page)
        again, _, _ = read_layout(page)

    tc.assertEqual(["A", "A", "A", "A"], [part.text for part in parts])
    tc.assertEqual(parts, again)
    tc.assertAlmostEqual(parts[0].width, parts[1].x - parts[0].x)
    tc.assertAlmostEqual(parts[2].width + 2, parts[3].x - parts[2].x)
    tc.assertEqual(4, decode.call_count)


def test_page_text_uses_no_spatial_visitor() -> None:
    """Extract raw page text once without collecting unused visitor positions."""
    writer = PdfWriter()
    writer.add_page(_cropped_page(b"BT /F1 10 Tf 20 108 Td (Hello) Tj ET"))
    stream = BytesIO()
    writer.write(stream)

    with patch.object(
        PageObject, "extract_text", autospec=True, side_effect=PageObject.extract_text
    ) as extract:
        (document,) = read_pdf(stream)

    tc.assertEqual([ContentUnit(number=1, kind="page", text="Hello")], document.units)
    extract.assert_called_once_with(ANY)


def test_extra_cuts_partition_a_single_pass_of_fragments() -> None:
    """Assign shared edges to the next band and exclude outer boundaries."""
    parts = [
        Fragment(x, y, 5, 10, "1", 0)
        for y in (10, 30, 50)
        for x in (-20, 0, 25, 50, 75, 100)
    ]
    parts.extend(Fragment(15, y, 5, 10, "A", 1) for y in (10, 30, 50))
    parts.extend(Fragment(10, y, 30, 10, "Title", 0) for y in (0, 60))
    tc.assertEqual([7, 57], _extra_cuts(iter(parts), [0, 50, 100], 0, 60))


def test_cell_text_normalizes_isolated_fragments() -> None:
    """Preserve Unicode composition and cleanup in every reading direction."""
    tc.assertEqual("", _cell_text([]))
    for direction in (-1, 0, 1):
        with tc.subTest(direction=direction):
            part = Fragment(0, 10, 5, 10, "  e\u0301\xadX  ", direction)
            tc.assertEqual("éX", _cell_text([part]))


def test_cropped_table_preserves_visible_rows() -> None:
    """Recover both rows when the crop removes the left border by one point."""
    page = _cropped_page(
        b"10 172 m 160 172 l 10 156 m 160 156 l 10 140 m 160 140 l "
        b"10 140 m 10 172 l 80 140 m 80 172 l 160 140 m 160 172 l S "
        b"BT /F1 10 Tf 20 160 Td (Item) Tj 70 0 Td (Code) Tj "
        b"-70 -16 Td (Hat) Tj 70 0 Td (001) Tj ET"
    )
    tables = extract_page_tables(page)
    tc.assertEqual(1, len(tables))
    tc.assertEqual([["Item", "Code"], ["Hat", "001"]], tables[0].rows)


def test_crop_intersects_rule_segments() -> None:
    """Keep positive lengths on crop edges and exclude point contacts and outside lines."""
    page = _cropped_page(
        b"BT /F1 10 Tf 30 60 Td (Text) Tj ET "
        b"0 20 m 190 20 l 50 180 m 190 180 l 0 90 m 11 90 l 20 19 m 40 19 l "
        b"11 190 m 11 0 l 160 0 m 160 50 l 60 180 m 60 200 l 161 30 m 161 90 l S"
    )
    _, horizontal, vertical = _visible_layout(page)
    tc.assertEqual([Rule(20, 11, 160), Rule(180, 50, 160)], horizontal)
    tc.assertEqual([Rule(11, 20, 180), Rule(160, 20, 50)], vertical)


def test_crop_intersects_oriented_fragments() -> None:
    """Clip word boxes in reading direction and preserve partially visible text."""
    page = _cropped_page(
        b"BT /F1 10 Tf 1 0 0 1 157 175 Tm (ABC) Tj "
        b"0 1 -1 0 165 177 Tm (DEF) Tj 0 -1 1 0 6 23 Tm (GHI) Tj "
        b"1 0 0 1 160 90 Tm (Outside) Tj 1 0 0 1 30 10 Tm (Below) Tj ET"
    )
    parts, _, _ = _visible_layout(page)
    tc.assertEqual(
        [
            Fragment(157, 175, 3, 5, "ABC", 0),
            Fragment(160, 177, 3, 5, "DEF", 1),
            Fragment(11, 23, 3, 5, "GHI", -1),
        ],
        parts,
    )


def test_matrix_preserves_mixed_dingbats_without_ticks() -> None:
    """Keep distinct symbols and empty cells under the correct headers."""
    parts = [
        Fragment(60, 60, 10, 8, "A", 1),
        Fragment(80, 60, 10, 8, "B", 1),
        Fragment(100, 60, 10, 8, "C", 1),
        Fragment(10, 45, 20, 8, "First", 0),
        Fragment(56, 45, 8, 8, "✗", 0),
        Fragment(96, 45, 8, 8, "★", 0),
        Fragment(10, 25, 20, 8, "Last", 0),
        Fragment(76, 25, 8, 8, "❶", 0),
    ]
    grid = _matrix_grid(parts, 0, 110, [20, 40, 60])
    tc.assertEqual(([0, 50, 70, 90, 110], [20, 40, 60, 70]), grid)
    assert grid is not None
    table = _make_table(parts, *grid)
    assert table is not None
    tc.assertEqual(
        [["", "A", "B", "C"], ["First", "✗", None, "★"], ["Last", None, "❶", None]],
        table.rows,
    )


def test_drawn_symbols_use_actual_text_and_recognize_unlabelled_dot() -> None:
    """Prefer a tagged character to its outline and ignore discarded paths."""
    page = PdfWriter().add_blank_page(width=200, height=200)
    font = DictionaryObject(
        {
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    page[NameObject("/Resources")] = DictionaryObject(
        {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font})}
    )
    content = DecodedStreamObject()
    content.set_data(
        b"BT /F1 10 Tf 0 1 -1 0 64 100 Tm (A) Tj ET "
        b"/Span << /ActualText <FEFF2718> >> BDC "
        b"40 40 m 48 48 l S 48 40 m 40 48 l S EMC "
        b"/Span << /ActualText <FEFF272A> >> BDC 20 20 8 8 re n EMC "
        b"20 44 m 20 46 22 48 24 48 c 26 48 28 46 28 44 c "
        b"28 42 26 40 24 40 c 22 40 20 42 20 44 c f "
        b"60 44 m 60 46 62 48 64 48 c 66 48 68 46 68 44 c "
        b"68 42 66 40 64 40 c 62 40 60 42 60 44 c f"
    )
    page[NameObject("/Contents")] = content

    fragments, horizontal, vertical = read_layout(page)

    tc.assertEqual(
        [Fragment(40, 40, 8, 8, "✘", 0), Fragment(60, 40, 8, 8, "●", 0)],
        fragments[1:],
    )
    tc.assertEqual([], horizontal)
    tc.assertEqual([], vertical)


# Table utilities


def test_table_headers_preserve_every_column() -> None:
    """Avoid collisions with duplicate, missing, typed and pre-suffixed names."""
    table = sp.Table(
        [
            ["Name", "Name", "Name_2", None, "  ", 0, False, "column_4"],
            ["A", "B", 3, 4, 5, 6, 7, 8, 9],
            [True, None],
        ]
    )
    tc.assertEqual(
        [
            "Name",
            "Name_3",
            "Name_2",
            "column_4_2",
            "column_5",
            "0",
            "False",
            "column_4",
            "column_9",
        ],
        table.headers,
    )
    first, second = table.to_dicts()
    tc.assertEqual(
        {
            "Name": "A",
            "Name_3": "B",
            "Name_2": 3,
            "column_4_2": 4,
            "column_5": 5,
            "0": 6,
            "False": 7,
            "column_4": 8,
            "column_9": 9,
        },
        first,
    )
    tc.assertEqual(
        {
            "Name": True,
            "Name_3": None,
            "Name_2": None,
            "column_4_2": None,
            "column_5": None,
            "0": None,
            "False": None,
            "column_4": None,
            "column_9": None,
        },
        second,
    )
    tc.assertIs(True, second["Name"])
    tc.assertEqual([True, None], table.rows[2])


def test_row_iteration_and_headerless_records() -> None:
    """Keep raw ragged rows in order and allow all rows to be treated as data."""
    table = sp.Table([[1, 2.5], [], [False]])
    tc.assertEqual([[1, 2.5], [], [False]], list(table.iter_rows()))
    tc.assertIs(table.rows[0], next(table.iter_rows()))
    tc.assertEqual([[], [False]], list(table.iter_rows(include_header=False)))
    tc.assertEqual(
        [
            {"column_1": 1, "column_2": 2.5},
            {"column_1": None, "column_2": None},
            {"column_1": False, "column_2": None},
        ],
        table.to_dicts(has_header=False),
    )
    tc.assertEqual(
        [{"1": None, "2.5": None}, {"1": False, "2.5": None}], table.to_dicts()
    )


def test_empty_and_header_only_tables() -> None:
    """Handle absent rows, missing cells and tables without data rows."""
    table = sp.Table()
    tc.assertEqual([], table.headers)
    tc.assertEqual([], list(table.iter_rows()))
    tc.assertEqual([], list(table.iter_rows(include_header=False)))
    tc.assertEqual([], table.to_dicts())
    tc.assertEqual("", table.to_csv())
    tc.assertEqual("", table.to_markdown())
    table.rows.extend([[], []])
    tc.assertEqual([], table.headers)
    tc.assertEqual([{}], table.to_dicts())
    tc.assertEqual("\r\n\r\n", table.to_csv())
    tc.assertEqual("", table.to_markdown())
    table.rows = [["A", "B"]]
    table.headers.clear()
    tc.assertEqual(["A", "B"], table.headers)
    tc.assertEqual([], table.to_dicts())
    tc.assertEqual("A,B\r\n", table.to_csv())
    tc.assertEqual("", table.to_csv(include_header=False))


def test_csv_round_trip_and_quoting() -> None:
    """Use conventional CSV quoting with raw header cells and ragged rows."""
    table = sp.Table(
        [["A", "A", ""], ["one,two", 'say "hi"', None], ["a\nb", False], [3.5]]
    )
    tc.assertEqual(
        'A,A,\r\n"one,two","say ""hi""",\r\n"a\nb",False\r\n3.5\r\n',
        table.to_csv(),
    )
    tc.assertEqual(
        'one,two\t"say ""hi"""\t\r\n"a\nb"\tFalse\r\n3.5\r\n',
        table.to_csv(delimiter="\t", include_header=False),
    )
    with tc.assertRaises(TypeError):
        table.to_csv(delimiter="::")


def test_table_markdown_matches_document_rendering() -> None:
    """Render captions, escaped cells and missing columns with the shared renderer."""
    table = sp.Table(
        [["A", "B"], ["a|b", "c\nd"], [None]], name="Data", caption="Totals"
    )
    expected = (
        "### Totals\n\n*Data*\n\n"
        "| A    | B      |\n|------|--------|\n"
        "| a\\|b | c<br>d |\n|      |        |"
    )
    tc.assertEqual(expected, table.to_markdown())
    doc = sp.ExtractedDocument("csv")
    doc.units[0].tables.append(table)
    tc.assertEqual("## Tables\n\n" + expected, doc.to_markdown())
