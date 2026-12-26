"""Verify ODT extraction."""

from unittest import TestCase

from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.open_office.odt_extractor import read_odt
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.open_office.utils import (
    _annotations,
    _assert_image,
)
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_password_protected__odt() -> None:
    """Verify that encrypted ODT input raises the encryption error."""
    path = "sharepoint2text/tests/resources/open_office/password_protected/odt-password-protected-pw123.odt"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_odt(file_like=read_file_to_file_like(path=path), path=path))


def test_read_open_office__document() -> None:
    """Verify document text, annotations, tables, and images."""
    path = "sharepoint2text/tests/resources/open_office/text_odt/sample_document.odt"
    odt: ExtractedDocument = next(
        read_odt(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual(".odt", odt.source.extension)
    tc.assertEqual("sample_document.odt", odt.source.filename)

    # comments
    comments = _annotations(odt, "comment")
    tc.assertEqual(1, len(comments))
    tc.assertEqual("User", comments[0].author)
    tc.assertEqual("2025-12-28T12:00:00", comments[0].properties["odt.date"])
    tc.assertEqual("This is a comment by User on the sample text.", comments[0].text)

    # footer/headers
    tc.assertListEqual(
        ["Document Header - My ODT Document"],
        [annotation.text for annotation in _annotations(odt, "header")],
    )
    tc.assertListEqual(
        ["Footer - Page 1 | Confidential"],
        [annotation.text for annotation in _annotations(odt, "footer")],
    )

    # endnote
    endnotes = _annotations(odt, "endnote")
    tc.assertEqual(1, len(endnotes))
    tc.assertEqual("en1", endnotes[0].properties["odt.id"])
    tc.assertEqual(
        "This is an endnote that appears at the end of the document.",
        endnotes[0].text,
    )

    # footnote
    footnotes = _annotations(odt, "footnote")
    tc.assertEqual(1, len(footnotes))
    tc.assertEqual("fn1", footnotes[0].properties["odt.id"])
    tc.assertEqual(
        "This is a footnote explaining additional details.",
        footnotes[0].text,
    )

    # images
    tc.assertEqual(0, len(list(odt.iter_images())))

    # tables
    tc.assertEqual(1, len(list(odt.iter_tables())))
    tc.assertListEqual(
        [["Header 1", "Header 2"], ["Cell A", "Cell B"]],
        list(odt.iter_tables())[0].rows,
    )
    tc.assertEqual((2, 2), list(odt.iter_tables())[0].dimensions)

    # full text with defaults
    tc.assertEqual(
        "Hello World Document\n"
        "Hello World! This is a sample ODT document created with Python.\n"
        "This paragraph contains an endnote reference for demonstration purposes.\n"
        "Header 1\n"
        "Header 2\n"
        "Cell A\n"
        "Cell B\n"
        "End of document.",
        odt.full_text,
    )

    tc.assertEqual(
        "Hello World Document\n"
        "Hello World! This is a sample ODT document created with Python.\n"
        "This paragraph contains an endnote reference for demonstration purposes.\n"
        "Header 1\n"
        "Header 2\n"
        "Cell A\n"
        "Cell B\n"
        "End of document.",
        odt.full_text,
    )

    tc.assertEqual(0, len(list(odt.iter_images())))
    tc.assertEqual(
        [["Header 1", "Header 2"], ["Cell A", "Cell B"]],
        list(odt.iter_tables())[0].rows,
    )
    tc.assertEqual((2, 2), list(odt.iter_tables())[0].dimensions)

    #########
    # Units #
    #########
    units = list(odt.units)
    tc.assertEqual(1, len(units))
    tc.assertListEqual(
        [["Header 1", "Header 2"], ["Cell A", "Cell B"]],
        units[0].tables[0].rows,
    )
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("section", units[0].kind)
    tc.assertListEqual(["Hello World Document"], units[0].heading_path)


def test_read_open_office__document_aoo() -> None:
    # the dialects are not fully compatible
    """Verify text, table cells, and images in an Apache OpenOffice document."""
    path = "sharepoint2text/tests/resources/open_office/apache_oo/aoo_document.odt"
    odt: ExtractedDocument = next(
        read_odt(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("Apache OO document\nA\nB\n1\n2", odt.full_text)
    tc.assertListEqual([["A", "B"], ["1", "2"]], list(odt.iter_tables())[0].rows)
    tc.assertEqual(1, len(list(odt.iter_images())))


def test_read_open_office__heading_units() -> None:
    """Verify heading units and image placement."""
    path = "sharepoint2text/tests/resources/open_office/text_odt/headings.odt"
    odt: ExtractedDocument = next(
        read_odt(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual(1, len(list(odt.iter_tables())))
    tc.assertEqual(1, len(list(odt.iter_images())))

    # unit extraction
    units = list(odt.units)
    tc.assertEqual(5, len(units))

    # 1
    tc.assertListEqual(["Intro"], units[0].heading_path)
    tc.assertEqual("This is the intro text.", units[0].text)
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("section", units[0].kind)
    tc.assertEqual(1, units[0].properties["odt.outline_level"])

    # 2
    tc.assertListEqual(["Chapter 1"], units[1].heading_path)
    tc.assertEqual("Welcome to chapter 1", units[1].text)

    # 3
    tc.assertListEqual(["Chapter 1", "Subsection in Chapter 1"], units[2].heading_path)
    tc.assertEqual("This is a subsection in chapter 1", units[2].text)
    tc.assertListEqual(
        [["A", "B", "C", "D"], ["1", "2", "3", "4"]],
        units[3].tables[0].rows,
    )

    # 4
    tc.assertListEqual(["Chapter 2"], units[3].heading_path)
    tc.assertEqual("Welcome to chapter 2", units[3].text)
    tc.assertEqual(1, len(list(units[3].images)))
    image = units[3].images[0]
    tc.assertEqual(62421, len(image.data or b""))
    _assert_image(
        image,
        number=1,
        unit_number=4,
        media_type="image/png",
        width=412,
        height=195,
        format_name="odt",
    )

    # 5
    tc.assertListEqual(["Chapter 2", "Subsection in Chapter 2"], units[4].heading_path)
    tc.assertEqual("This is a subsection in chapter 2", units[4].text)


def test_open_office__document_image_interface() -> None:
    """Verify ODT image content through the canonical image model."""
    path = "sharepoint2text/tests/resources/open_office/text_odt/image_extraction.odt"
    odt: ExtractedDocument = next(
        read_odt(file_like=read_file_to_file_like(path=path), path=path)
    )

    images = list(odt.iter_images())
    tc.assertEqual(2, len(images))
    tc.assertEqual(2, len(images))
    tc.assertEqual(0, len(list(odt.iter_tables())))
    tc.assertEqual(
        "Illustration 1: Screenshot from the Open Office download website",
        images[0].caption,
    )
    _assert_image(
        images[0],
        number=1,
        unit_number=1,
        media_type="image/png",
        width=643,
        height=92,
        format_name="odt",
    )
    tc.assertEqual(90038, len(images[0].data or b""))
    tc.assertEqual(
        "Illustration 2: Another Image from the download website",
        images[1].caption,
    )
    _assert_image(
        images[1],
        number=2,
        unit_number=1,
        media_type="image/png",
        width=643,
        height=70,
        format_name="odt",
    )
    tc.assertEqual(82881, len(images[1].data or b""))


def test_open_office__document_image_interface__no_images() -> None:
    """Verify that excluding images leaves canonical ODT image collections empty."""
    path = "sharepoint2text/tests/resources/open_office/text_odt/image_extraction.odt"
    odt: ExtractedDocument = next(
        read_odt(
            file_like=read_file_to_file_like(path=path), path=path, ignore_images=True
        )
    )

    tc.assertEqual(0, len(list(odt.iter_images())))


def test_read_odt__unit_structure() -> None:
    """Verify the structure of document units."""
    path = "sharepoint2text/tests/resources/open_office/text_odt/word_structure.odt"
    doc: ExtractedDocument = next(read_odt(file_like=read_file_to_file_like(path=path)))

    units = list(doc.units)
    tc.assertEqual(5, len(units))

    unit1 = units[0]
    tc.assertListEqual(["A title"], unit1.heading_path)
    tc.assertEqual("blabla", unit1.text)

    unit2 = units[1]
    tc.assertListEqual(["A title", "Chapter 1"], unit2.heading_path)
    tc.assertEqual("A chapter", unit2.text)

    unit3 = units[2]
    tc.assertListEqual(
        ["A title", "Chapter 1", "Section 1.1"],
        unit3.heading_path,
    )
    tc.assertEqual("A section", unit3.text)

    unit4 = units[3]
    tc.assertListEqual(
        ["A title", "Chapter 1", "Section 1.1", "Sub-Section 1.1.1"],
        unit4.heading_path,
    )
    tc.assertEqual("A sub-section", unit4.text)

    unit5 = units[4]
    tc.assertListEqual(["A title", "Chapter 2"], unit5.heading_path)
    tc.assertEqual("The text of chapter 2", unit5.text)


def test_odt_toc_content() -> None:
    """Verify every entry, nested section, and footnote in the LibreOffice TOC."""
    path = "sharepoint2text/tests/resources/open_office/text_odt/odt-libre-toc.odt"
    odt: ExtractedDocument = next(read_odt(read_file_to_file_like(path=path)))

    tc.assertEqual(1, len(odt.tables_of_contents))

    toc = odt.tables_of_contents[0]
    tc.assertEqual("Table of Contents", toc.name)
    tc.assertEqual(2, len(toc.entries))

    chapter = toc.entries[0]
    tc.assertEqual("Chapter", chapter.name)
    tc.assertEqual("", chapter.level)
    tc.assertEqual("1", chapter.start_page)
    tc.assertEqual("This is a sentence", chapter.text)
    tc.assertEqual(["1 Hey :-)"], chapter.footnote)
    tc.assertEqual(1, len(chapter.sections))

    section = chapter.sections[0]
    tc.assertEqual("Section", section.name)
    tc.assertEqual("", section.level)
    tc.assertEqual("1", section.start_page)
    tc.assertEqual("This is a section", section.text)
    tc.assertEqual(["1 Hey :-)"], section.footnote)
    tc.assertEqual(1, len(section.sections))

    subsection = section.sections[0]
    tc.assertEqual("Sub section", subsection.name)
    tc.assertEqual("", subsection.level)
    tc.assertEqual("1", subsection.start_page)
    tc.assertEqual("This is a sub section", subsection.text)
    tc.assertEqual([], subsection.footnote)
    tc.assertEqual([], subsection.sections)

    another_chapter = toc.entries[1]
    tc.assertEqual("Another Chapter", another_chapter.name)
    tc.assertEqual("", another_chapter.level)
    tc.assertEqual("1", another_chapter.start_page)
    tc.assertEqual("This is another chapter", another_chapter.text)
    tc.assertEqual([], another_chapter.footnote)
    tc.assertEqual(1, len(another_chapter.sections))

    another_section = another_chapter.sections[0]
    tc.assertEqual("Another Section", another_section.name)
    tc.assertEqual("", another_section.level)
    tc.assertEqual("1", another_section.start_page)
    tc.assertEqual("This is another section", another_section.text)
    tc.assertEqual([], another_section.footnote)
    tc.assertEqual(1, len(another_section.sections))

    another_subsection = another_section.sections[0]
    tc.assertEqual("Another Sub-section", another_subsection.name)
    tc.assertEqual("", another_subsection.level)
    tc.assertEqual("1", another_subsection.start_page)
    tc.assertEqual("This is another sub section", another_subsection.text)
    tc.assertEqual([], another_subsection.footnote)
    tc.assertEqual([], another_subsection.sections)
