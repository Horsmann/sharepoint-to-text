"""Specify row, header and export behavior for normalized tables."""

from unittest import TestCase

import sharepoint2text as sp

tc = TestCase()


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
