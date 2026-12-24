"""Check PDF table detection at cell and column boundaries."""

from unittest import TestCase

from sharepoint2text.parsing.extractors.pdf.tables.pdf_layout import Fragment
from sharepoint2text.parsing.extractors.pdf.tables.table_extractor import (
    _cell_text,
    _extra_cuts,
)

tc = TestCase()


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
