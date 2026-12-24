"""Verify the navigation model for EPUB 2 and EPUB 3 books."""

import io
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp
from sharepoint2text.parsing.models import TableOfContents, TocEntry

tc = TestCase()
BOOKS = Path(__file__).parent / "resources/epub"


def _book(nav: str = "", ncx: str = "") -> bytes:
    """Package one spine document with optional EPUB 3 and EPUB 2 navigation."""
    data = io.BytesIO()
    with ZipFile(data, "w") as archive:
        archive.writestr(
            "META-INF/container.xml",
            '<container><rootfiles><rootfile full-path="Book/content.opf"/></rootfiles></container>',
        )
        manifest = '<item id="body" href="Text/part%201.xhtml" media-type="application/xhtml+xml"/>'
        if nav:
            archive.writestr("Book/Menu/index.xhtml", nav)
            manifest += '<item id="menu" href="Menu/index.xhtml" properties="nav" media-type="application/xhtml+xml"/>'
        if ncx:
            archive.writestr("Book/contents.ncx", ncx)
            manifest += '<item id="toc" href="contents.ncx" media-type="application/x-dtbncx+xml"/>'
        archive.writestr(
            "Book/content.opf",
            f'<package><manifest>{manifest}</manifest><spine><itemref idref="body"/></spine></package>',
        )
        archive.writestr(
            "Book/Text/part 1.xhtml",
            '<html><body><h1 id="one">Intro</h1><p>First.</p>'
            '<h2 id="two">Detail</h2><p>Second.</p></body></html>',
        )
    return data.getvalue()


def test_epub3_navigation_preserves_hierarchy_and_section_boundaries() -> None:
    """Resolve relative fragment links and exclude unrelated navigation lists."""
    nav = """<html xmlns:epub="http://www.idpf.org/2007/ops"><body>
    <nav epub:type="landmarks"><ol><li><a href="other">Ignore</a></li></ol></nav>
    <nav epub:type="toc"><h2>Contents</h2><ol>
    <li><a href="../Text/part%201.xhtml#one">The <b>intro</b></a><ol>
    <li><a href="../Text/part%201.xhtml#two">Detail</a></li></ol></li>
    <li><a href="../Text/part%201.xhtml#missing">Missing</a></li>
    </ol></nav></body></html>"""
    (document,) = sp.read_bytes(_book(nav), extension="epub")
    tc.assertEqual(
        [
            TableOfContents(
                "Contents",
                [
                    TocEntry(
                        "The intro",
                        text="Intro\n\nFirst.",
                        sections=[TocEntry("Detail", text="Detail\n\nSecond.")],
                    ),
                    TocEntry("Missing"),
                ],
            )
        ],
        document.tables_of_contents,
    )
    tc.assertEqual(
        [
            {"title": "The intro", "href": "../Text/part%201.xhtml#one"},
            {"title": "Detail", "href": "../Text/part%201.xhtml#two"},
            {"title": "Missing", "href": "../Text/part%201.xhtml#missing"},
        ],
        document.properties["epub.toc"],
    )
    tc.assertEqual(document, sp.document_from_json(sp.document_to_json(document)))


def test_epub2_navigation_fallback() -> None:
    """Preserve nested NCX points when the EPUB 3 navigation file is malformed."""
    ncx = """<ncx><navMap><navPoint><navLabel><text>Part</text></navLabel>
    <content src="Text/part%201.xhtml"/>
    <navPoint><navLabel><text>More</text></navLabel>
    <content src="Text/part%201.xhtml#two"/></navPoint></navPoint></navMap></ncx>"""
    (document,) = sp.read_bytes(_book("<broken>", ncx), extension="epub")
    tc.assertEqual(
        [
            TableOfContents(
                entries=[
                    TocEntry(
                        "Part",
                        text="Intro\n\nFirst.",
                        sections=[TocEntry("More", text="Detail\n\nSecond.")],
                    )
                ]
            )
        ],
        document.tables_of_contents,
    )
    tc.assertEqual(
        [
            {"title": "Part", "href": "Text/part%201.xhtml"},
            {"title": "More", "href": "Text/part%201.xhtml#two"},
        ],
        document.properties["epub.toc"],
    )


def test_epub_without_navigation_retains_chapter() -> None:
    """Leave the TOC empty when there is no authored navigation."""
    (document,) = sp.read_bytes(_book(), extension="epub")
    tc.assertEqual([], document.tables_of_contents)
    tc.assertEqual({}, document.properties)
    tc.assertEqual("Intro\n\nFirst.\n\nDetail\n\nSecond.", document.full_text)


def test_epub_sample_maps_links_to_spine_text() -> None:
    """Map the sample's two links to their respective chapter documents."""
    (document,) = sp.read_file(BOOKS / "sample.epub")
    tc.assertEqual(1, len(document.tables_of_contents))
    toc = document.tables_of_contents[0]
    tc.assertEqual("Table of Contents", toc.name)
    tc.assertEqual(2, len(toc.entries))
    tc.assertEqual("Chapter 1: Introduction", toc.entries[0].name)
    tc.assertEqual(
        "Chapter 1: Introduction\n\n\nWelcome to the test EPUB book. This is the first chapter."
        "\n\n\nThis paragraph contains some sample text for extraction testing."
        "\n\n\nSection 1.1\n\n\nHere is a simple table:",
        toc.entries[0].text,
    )
    tc.assertEqual("Chapter 2: Getting Started", toc.entries[1].name)
    tc.assertEqual(
        "Chapter 2: Getting Started\n\n\nThis is the second chapter of our test book."
        "\n\n\n\n\nFirst item in the list\n\n\nSecond item in the list"
        "\n\n\nThird item in the list\n\n\n\n\nThe end of chapter 2.",
        toc.entries[1].text,
    )


def test_epub_unlisted_navigation_links_remain_available() -> None:
    """Keep reading simple navigation documents without ordered-list markup."""
    nav = '<html><body><nav><a href="../Text/part%201.xhtml">Start</a></nav></body></html>'
    (document,) = sp.read_bytes(_book(nav), extension="epub")
    tc.assertEqual(
        [{"title": "Start", "href": "../Text/part%201.xhtml"}],
        document.properties["epub.toc"],
    )
    tc.assertEqual(
        [
            TableOfContents(
                entries=[TocEntry("Start", text="Intro\n\nFirst.\n\nDetail\n\nSecond.")]
            )
        ],
        document.tables_of_contents,
    )
