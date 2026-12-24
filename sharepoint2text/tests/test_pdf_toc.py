"""Check PDF contents extraction independently of the report fixture."""

from io import BytesIO

from pypdf import PdfReader, PdfWriter
from pypdf.generic import (
    DecodedStreamObject,
    DictionaryObject,
    NameObject,
    NumberObject,
)

from sharepoint2text.parsing.extractors.pdf.pdf_extractor import read_pdf
from sharepoint2text.parsing.extractors.pdf.pdf_toc import extract_tables_of_contents
from sharepoint2text.parsing.models import (
    ContentUnit,
    document_from_dict,
    document_to_dict,
)


def test_pdf_bookmark_hierarchy() -> None:
    """Preserve bookmark hierarchy and destination labels without a printed index."""
    writer = PdfWriter()
    for _ in range(3):
        writer.add_blank_page(width=200, height=200)
    parent = writer.add_outline_item(title="1. Introduction", page_number=0)
    writer.add_outline_item(title="1.1\tScope", page_number=1, parent=parent)
    writer.add_outline_item(title="2. Summary", page_number=2)
    stream = BytesIO()
    writer.write(stream)
    (document,) = read_pdf(stream)
    (table,) = document.tables_of_contents
    assert table.name == ""
    assert table[0] is table.entries[0]
    assert (table[0].name, table[0].level, table[0].start_page) == (
        "Introduction",
        "1",
        "1",
    )
    (child,) = table[0].sections
    assert (child.name, child.level, child.start_page) == ("Scope", "1.1", "2")
    assert table[1].name == "Summary"
    assert document_from_dict(document_to_dict(document)).tables_of_contents == [table]


def test_pdf_without_bookmarks() -> None:
    """Leave a blank document without any tables of contents."""
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    stream = BytesIO()
    writer.write(stream)
    (document,) = read_pdf(stream)
    assert document.tables_of_contents == []


def test_pdf_printed_contents() -> None:
    """Exclude nonlisted bookmarks and split nested sections on the same page."""
    writer = PdfWriter()
    for _ in range(5):
        writer.add_blank_page(width=200, height=200)
    writer.add_outline_item(title="Cover", page_number=0)
    writer.add_outline_item(title="Index", page_number=1)
    parent = writer.add_outline_item(title="1. Start", page_number=2)
    writer.add_outline_item(title="1.1 Detail", page_number=2, parent=parent)
    writer.add_outline_item(title="2. End", page_number=3)
    writer.add_outline_item(title="Credits", page_number=4)
    stream = BytesIO()
    writer.write(stream)
    pages = [
        "Cover",
        "Index\n1. Start ... 3\n1.1 Detail ... 3\n2. End ... 4",
        "1. Start\nBody\n1.1 Detail\nMore",
        "2. End\nLast",
        "Credits",
    ]
    units = [
        ContentUnit(number=i, kind="page", text=text) for i, text in enumerate(pages, 1)
    ]
    (table,) = extract_tables_of_contents(PdfReader(stream), units)
    assert table.name == "Index"
    first, last = table.entries
    assert first.text == pages[2]
    assert first.sections[0].text == "1.1 Detail\nMore"
    assert last.text == pages[3]


def test_pdf_wrapped_section_heading() -> None:
    """Start at a hyphenated heading after the page header."""
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    writer.add_outline_item(title="1. Introduction", page_number=0)
    stream = BytesIO()
    writer.write(stream)
    heading = "1. Intro-\nduction\nBody"
    page = ContentUnit(number=1, kind="page", text="Header\n" + heading)
    (table,) = extract_tables_of_contents(PdfReader(stream), [page])
    assert table[0].text == heading


def _tagged_pdf() -> BytesIO:
    """Build a page with a tagged note above a numbered body paragraph."""
    writer = PdfWriter()
    page = writer.add_blank_page(width=200, height=200)
    writer.add_outline_item(title="Start", page_number=0)
    page[NameObject("/Resources")] = DictionaryObject.read_from_stream(
        BytesIO(
            b"<< /Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>"
        ),
        writer,
    )
    contents = DecodedStreamObject()
    contents.set_data(
        b"BT /F 10 Tf 10 150 Td (Start) Tj ET "
        b"/P <</MCID 0>> BDC BT /F 10 Tf 10 130 Td (Aside) Tj ET EMC "
        b"BT /F 10 Tf 10 110 Td (1 Main paragraph) Tj ET "
        b"BT /F 10 Tf 10 90 Td (Aside) Tj ET"
    )
    page[NameObject("/Contents")] = writer._add_object(contents)
    writer.root_object[NameObject("/StructTreeRoot")] = DictionaryObject(
        {
            NameObject("/K"): DictionaryObject(
                {
                    NameObject("/S"): NameObject("/Note"),
                    NameObject("/Pg"): page.indirect_reference,
                    NameObject("/K"): NumberObject(0),
                }
            )
        }
    )
    stream = BytesIO()
    writer.write(stream)
    return stream


def test_pdf_tagged_note() -> None:
    """Separate an unnumbered note and retain a numbered body paragraph."""
    (document,) = read_pdf(_tagged_pdf())
    entry = document.tables_of_contents[0][0]
    assert entry.text == "Start\n1 Main paragraph\nAside"
    assert entry.footnote == ["Aside"]
    assert document.units[0].text == "Start\nAside\n1 Main paragraph\nAside"
    assert (
        document_from_dict(document_to_dict(document)).tables_of_contents
        == document.tables_of_contents
    )
