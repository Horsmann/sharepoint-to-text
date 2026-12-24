"""Check table boundaries, ownership and Markdown fidelity."""

from io import BytesIO
from unittest import TestCase
from unittest.mock import patch

from pypdf.errors import LimitReachedError

from sharepoint2text.parsing.extractors.html_extractor import read_html
from sharepoint2text.parsing.extractors.pdf.tables import table_extractor as pdf
from sharepoint2text.parsing.models import (
    ContentUnit,
    ExtractedDocument,
    Table,
    render_markdown,
)
from sharepoint2text.tests.extractors.test_pdf_table_detection import _cropped_page

tc = TestCase()
# Two 16-point rows, with room for three blank bands on either side.
_GRID = (
    b"10 120 m 160 120 l 10 104 m 160 104 l 10 88 m 160 88 l "
    b"10 88 m 10 120 l 80 88 m 80 120 l 160 88 m 160 120 l S "
)
_TEXT = (
    b"BT /F1 10 Tf 20 108 Td (Item) Tj 70 0 Td (Code) Tj "
    b"-70 -16 Td (Hat) Tj 70 0 Td (001) Tj ET "
)


def test_pdf_empty_edge_bands() -> None:
    """Keep dense content with empty outer rows and reject sparse interiors."""
    for bands in (
        b"10 136 m 160 136 l 10 152 m 160 152 l 10 168 m 160 168 l S ",
        b"10 72 m 160 72 l 10 56 m 160 56 l 10 40 m 160 40 l S ",
    ):
        with tc.subTest(bands=bands):
            page = _cropped_page(_GRID + bands + _TEXT)
            tc.assertEqual(
                [Table(rows=[["Item", "Code"], ["Hat", "001"]])],
                pdf.extract_page_tables(page),
            )
    sparse = _TEXT.replace(b"-70 -16", b"-70 -64")
    tc.assertEqual([], pdf.extract_page_tables(_cropped_page(_GRID + bands + sparse)))


def test_pdf_caption_below() -> None:
    """Prefer a heading above and only accept an adjacent label below."""
    below = b"BT /F1 10 Tf 20 74 Td (Table 1: Stock) Tj ET "
    above = b"BT /F1 10 Tf 20 134 Td (Table 2: Items) Tj ET "
    for extra, expected in (
        (below, "Table 1: Stock"),
        (above + below, "Table 2: Items"),
        (below.replace(b"Table 1: ", b""), None),
        (below.replace(b"74", b"30"), None),
        (b"BT /F1 10 Tf 20 81 Td (Notes) Tj ET " + below, None),
    ):
        with tc.subTest(extra=extra):
            (table,) = pdf.extract_page_tables(_cropped_page(_GRID + _TEXT + extra))
            tc.assertEqual(expected, table.caption)


def test_pdf_candidate_failure() -> None:
    """Keep valid neighbors around an unreadable candidate and propagate limits."""
    page = _cropped_page(_GRID + _TEXT)
    first = Table(rows=[["First"]])
    last = Table(rows=[["Last"]])
    grids = [([10, 80, 160], [top - 32, top - 16, top]) for top in (168, 120, 72)]
    with (
        patch.object(pdf, "_rule_grids", return_value=grids),
        patch.object(
            pdf,
            "_make_table",
            side_effect=[first, ValueError("invalid candidate"), last],
        ),
    ):
        tc.assertEqual([first, last], pdf.extract_page_tables(page))
    with patch.object(pdf, "_make_table", side_effect=LimitReachedError("limit")):
        with tc.assertRaises(LimitReachedError):
            pdf.extract_page_tables(page)


def test_html_table_caption() -> None:
    """Preserve direct captions with inline formatting and ignore blank captions."""
    html = b"<table><caption> Stock  <b>list</b> </caption><tr><td>Hat</td></tr></table><table><caption> </caption><tr><td>Bag</td></tr></table>"
    document = next(read_html(BytesIO(html)))
    tc.assertEqual(
        [Table(rows=[["Hat"]], caption="Stock list"), Table(rows=[["Bag"]])],
        list(document.iter_tables()),
    )


def test_html_nested_tables() -> None:
    """Keep nested tables separate while preserving the parent cell's trailing text."""
    html = (
        b"<table><thead><tr><th>Label</th></tr></thead><tbody><tr><td>Before "
        b"<div><table><caption>Details</caption><tr><td>Inner</td></tr></table></div>"
        b" After</td></tr></tbody></table>"
    )
    document = next(read_html(BytesIO(html)))
    tc.assertEqual(
        [
            Table(rows=[["Label"], ["Before After"]]),
            Table(rows=[["Inner"]], caption="Details"),
        ],
        list(document.iter_tables()),
    )
    tc.assertEqual("Label\nBefore After\n\nInner", document.units[0].text)


def _markdown(table: Table) -> str:
    """Render a single table without surrounding document text."""
    return render_markdown(
        ExtractedDocument(
            format="html",
            units=[ContentUnit(number=1, kind="document", text="", tables=[table])],
        )
    )


def test_markdown_table_cells() -> None:
    """Escape pipes and line breaks before padding without mutating cells."""
    table = Table(rows=[["A|B"], ["a\r\nb"], ["c\rd"], ["e\nf"]])
    tc.assertEqual(
        "## Tables\n\n| A\\|B   |\n|--------|\n| a<br>b |\n| c<br>d |\n| e<br>f |",
        _markdown(table),
    )
    tc.assertEqual([["A|B"], ["a\r\nb"], ["c\rd"], ["e\nf"]], table.rows)


def test_markdown_table_labels() -> None:
    """Render captions as headings and distinct names as subtitles."""
    for name, caption, expected in (
        ("Q1", "Stock", "### Stock\n\n*Q1*"),
        ("Q1", None, "### Q1"),
        (None, "Stock", "### Stock"),
        ("Stock", "Stock", "### Stock"),
    ):
        with tc.subTest(name=name, caption=caption):
            tc.assertEqual(
                f"## Tables\n\n{expected}\n\n| Hat |\n|-----|",
                _markdown(Table(rows=[["Hat"]], name=name, caption=caption)),
            )


def test_pdf_detection_pass_failure() -> None:
    """Retain ruled tables if form detection or borderless detection fails."""
    page = _cropped_page(_GRID + _TEXT)
    for detector in ("_form_table", "_text_grids"):
        with (
            tc.subTest(detector=detector),
            patch.object(pdf, detector, side_effect=ValueError("invalid layout")),
        ):
            tc.assertEqual(
                [Table(rows=[["Item", "Code"], ["Hat", "001"]])],
                pdf.extract_page_tables(page),
            )
