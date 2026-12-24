"""Verify symbol values in PDF matrices with rotated headers."""

from unittest import TestCase

from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

from sharepoint2text.parsing.extractors.pdf.tables.pdf_layout import (
    Fragment,
    read_layout,
)
from sharepoint2text.parsing.extractors.pdf.tables.table_extractor import (
    _make_table,
    _matrix_grid,
)

tc = TestCase()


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
