"""Verify the sequence interface shared by all tables of contents."""

from collections.abc import Sequence
from typing import assert_type
from unittest import TestCase

from sharepoint2text import TableOfContents, TocEntry

tc = TestCase()


def test_toc_sequence_uses_top_level_entries_in_reading_order() -> None:
    """Keep nested sections under their parent and reflect edits to entries."""
    section = TocEntry("Sampling")
    methods = TocEntry("Methods", sections=[section])
    results = TocEntry("Results")
    toc = TableOfContents(entries=[methods, results])

    tc.assertIsInstance(toc, Sequence)
    tc.assertEqual(2, len(toc))
    tc.assertTrue(toc)
    tc.assertEqual([methods, results], list(toc))
    tc.assertEqual([results, methods], list(reversed(toc)))
    tc.assertIs(methods, assert_type(toc[0], TocEntry))
    tc.assertIs(results, toc[-1])
    tc.assertIs(section, toc[0].sections[0])
    tc.assertEqual(0, toc.count(section))
    tc.assertEqual(1, toc.index(results))

    toc.entries.pop()
    tc.assertEqual(1, len(toc))
    tc.assertEqual([methods], list(toc))
    with tc.assertRaises(IndexError):
        _ = toc[1]


def test_toc_slices_return_independent_lists_of_original_entries() -> None:
    """Preserve list slicing semantics and entry identity in either direction."""
    first = TocEntry("Introduction")
    middle = TocEntry("Methods")
    last = TocEntry("Results")
    toc = TableOfContents(entries=[first, middle, last])

    selection = assert_type(toc[1:], list[TocEntry])
    tc.assertEqual([middle, last], selection)
    tc.assertIs(middle, selection[0])
    tc.assertEqual([last, first], toc[::-2])
    tc.assertEqual([], toc[3:])
    with tc.assertRaises(ValueError):
        _ = toc[::0]
    selection.clear()
    tc.assertEqual([first, middle, last], list(toc))
    tc.assertEqual(3, len(toc))


def test_empty_toc_is_an_empty_sequence() -> None:
    """Treat a named table without entries as empty for all sequence operations."""
    toc = TableOfContents(name="Contents")
    tc.assertFalse(toc)
    tc.assertEqual(0, len(toc))
    tc.assertEqual([], list(toc))
    tc.assertEqual([], list(reversed(toc)))
    tc.assertEqual([], toc[:])
    with tc.assertRaises(IndexError):
        _ = toc[-1]
