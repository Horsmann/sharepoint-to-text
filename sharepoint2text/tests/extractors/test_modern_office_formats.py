"""Verify modern Office extraction, cell comments, and Word tables of contents."""

import logging
import struct
import typing
from collections.abc import Iterator, Sequence
from io import BytesIO
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

import pytest
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

import sharepoint2text as sp
from sharepoint2text import read_bytes, read_file
from sharepoint2text.parsing.exceptions import (
    ExtractionFileEncryptedError,
)
from sharepoint2text.parsing.extractors.ms_legacy import xls_extractor
from sharepoint2text.parsing.extractors.ms_modern.docx_extractor import read_docx
from sharepoint2text.parsing.extractors.ms_modern.ooxml_namespaces import W_NS
from sharepoint2text.parsing.extractors.ms_modern.pptx_extractor import read_pptx
from sharepoint2text.parsing.extractors.ms_modern.xlsx_extractor import read_xlsx
from sharepoint2text.parsing.models import (
    Annotation,
    ExtractedDocument,
    ImageAsset,
    TableOfContents,
    TocEntry,
    document_from_dict,
    document_to_dict,
    render_markdown,
)
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

logger = logging.getLogger(__name__)

tc = TestCase()
tc.maxDiff = None

RESOURCES = Path(__file__).parents[1] / "resources"

_PptxImageMetadata = tuple[int, int, str, int | None, int | None]


def _assert_image(
    image: ImageAsset,
    *,
    number: int,
    unit_number: int,
    media_type: str,
    width: int | None,
    height: int | None,
    format_name: str,
) -> None:
    tc.assertEqual(number, image.number)
    tc.assertEqual(unit_number, image.properties[f"{format_name}.slide_number"])
    tc.assertEqual(media_type, image.media_type)
    tc.assertEqual(width, image.width)
    tc.assertEqual(height, image.height)


def _assert_pptx_image(image: ImageAsset, expected: _PptxImageMetadata) -> None:
    """Assert image number, slide number, media type, width, and height."""
    number, slide_number, media_type, width, height = expected
    _assert_image(
        image,
        number=number,
        unit_number=slide_number,
        media_type=media_type,
        width=width,
        height=height,
        format_name="pptx",
    )


####################
# Modern Microsoft #
####################
def test_read_xlsx_1() -> None:
    path = (
        "sharepoint2text/tests/resources/modern_ms/excel/Country_Codes_and_Names.xlsx"
    )
    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )

    tc.assertEqual("2006-09-16T00:00:00", xlsx.metadata.created)
    tc.assertEqual("2015-05-06T11:46:24", xlsx.metadata.modified)

    tc.assertEqual(3, len(xlsx.units))
    tc.assertEqual(3, len(list(xlsx.iter_tables())))
    tc.assertListEqual(
        sorted(["Sheet1", "Sheet2", "Sheet3"]),
        sorted(sheet.title or "" for sheet in xlsx.units),
    )
    tc.assertListEqual(
        ["AREA", "CODE", "COUNTRY NAME"], list(xlsx.iter_tables())[0].rows[0]
    )
    tc.assertEqual((52, 3), list(xlsx.iter_tables())[0].dimensions)

    # check raw data and table interface
    # check that the first row in the first sheet is the headline
    tc.assertListEqual(
        ["AREA", "CODE", "COUNTRY NAME"], xlsx.units[0].tables[0].rows[0]
    )
    tc.assertListEqual(
        ["AREA", "CODE", "COUNTRY NAME"], xlsx.units[0].tables[0].rows[0]
    )
    tc.assertListEqual(
        ["European Union (EU)", "EU-28 ", "European Union (28 countries)"],
        xlsx.units[0].tables[0].rows[1],
    )

    tc.assertEqual(3, len(list(xlsx.units)))

    tc.assertEqual("Sheet1\nAREA     CODE", xlsx.full_text[:20])

    tc.assertIsNone(xlsx.source.filename)
    tc.assertIsNone(xlsx.source.extension)
    tc.assertIsNone(xlsx.metadata.title)
    tc.assertIsNone(xlsx.metadata.subject)
    tc.assertIsNone(xlsx.metadata.author)
    tc.assertEqual("2006-09-16T00:00:00", xlsx.metadata.created)
    tc.assertEqual("2015-05-06T11:46:24", xlsx.metadata.modified)
    tc.assertListEqual([], xlsx.metadata.keywords)
    tc.assertIsNone(xlsx.metadata.language)
    tc.assertNotIn("xlsx.revision", xlsx.metadata.properties)
    tc.assertEqual(0, len(list(xlsx.iter_images())))


def test_read_xlsx_2() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/excel/mwe.xlsx"
    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )
    tc.assertEqual(
        "Blatt 1\nTabelle 1 Unnamed: 1\n     ColA       ColB\n        1          2",
        xlsx.full_text,
    )
    tc.assertListEqual([["ColA", "ColB"], [1, 2]], xlsx.units[0].tables[0].rows)
    tc.assertEqual(0, len(list(xlsx.iter_images())))


def test_read_xlsx_3() -> None:
    """Verifies the treatment of empty rows and columns in a sheet

    We want that the list of rows is easily processable with Pandas or Polars to create
    dataframes. This requires that None/Nulls are not accidentally pruned. The rows must have
    the same number of columns for this to work
    """
    path = "sharepoint2text/tests/resources/modern_ms/excel/empty_row_columns.xlsx"

    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )
    tc.assertListEqual(
        [
            [None, "Name", None, "Age"],
            [None, "A", None, 25],
            [None, None, None, None],
            [None, "B", None, 28],
        ],
        xlsx.units[0].tables[0].rows,
    )
    tc.assertEqual(0, len(list(xlsx.iter_images())))
    tc.assertEqual((4, 4), list(xlsx.iter_tables())[0].dimensions)

    #########
    # Units #
    #########
    units = list(xlsx.units)
    tc.assertEqual(1, len(units))
    tc.assertListEqual(
        [
            [None, "Name", None, "Age"],
            [None, "A", None, 25],
            [None, None, None, None],
            [None, "B", None, 28],
        ],
        units[0].tables[0].rows,
    )
    tc.assertEqual(0, len(units[0].images))
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("sheet", units[0].kind)
    tc.assertEqual("Blatt 1", units[0].title)


def test_read_xlsx_4__image_extraction() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/excel/image_in_excel.xlsx"

    xlsx: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path))
    )
    tc.assertEqual("Image Sheet", xlsx.units[0].title)
    tc.assertEqual(1, len(xlsx.units[0].images))

    image = xlsx.units[0].images[0]
    tc.assertEqual(7280, len(image.data or b""))
    tc.assertEqual("Image 1", image.caption)
    tc.assertEqual("Picture", image.description)
    tc.assertEqual(600, image.width)
    tc.assertEqual(300, image.height)

    tc.assertEqual(1, len(list(xlsx.iter_images())))
    extracted_image = list(xlsx.iter_images())[0]
    tc.assertEqual(1, extracted_image.number)
    tc.assertEqual(1, extracted_image.properties["xlsx.sheet_index"])
    tc.assertEqual("image/png", extracted_image.media_type)
    tc.assertEqual(600, extracted_image.width)
    tc.assertEqual(300, extracted_image.height)
    tc.assertAlmostEqual(600 / 300, extracted_image.ratio or 0.0)

    #########
    # Units #
    #########
    units = list(xlsx.units)
    tc.assertEqual(1, len(units))
    tc.assertEqual("image/png", units[0].images[0].media_type)
    tc.assertEqual(7280, len(units[0].images[0].data or b""))
    tc.assertEqual("Image 1", list(units[0].images)[0].caption)
    tc.assertEqual("Picture", list(units[0].images)[0].description)


def test_read_pptx_1() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/eu-visibility_rules_00704232-AF9F-1A18-BD782C469454ADAD_68401.pptx"
    pptx: ExtractedDocument = next(read_pptx(read_file_to_file_like(path=path)))

    # metadata
    tc.assertEqual("IVAN Anda-Otilia", pptx.metadata.author)
    tc.assertEqual(
        "MAGLI Mia (JUST)", pptx.metadata.properties["pptx.last_modified_by"]
    )
    tc.assertEqual("2011-10-28T10:25:18", pptx.metadata.created)
    tc.assertEqual("2020-07-12T09:25:35", pptx.metadata.modified)

    tc.assertEqual(3, len(pptx.units))
    tc.assertEqual(5, len(list(pptx.iter_images())))
    tc.assertEqual(0, len(list(pptx.iter_tables())))
    images = list(pptx.iter_images())
    _assert_image(
        images[0],
        number=1,
        unit_number=2,
        media_type="image/png",
        width=130,
        height=111,
        format_name="pptx",
    )
    _assert_image(
        images[1],
        number=2,
        unit_number=2,
        media_type="image/jpeg",
        width=264,
        height=255,
        format_name="pptx",
    )
    _assert_image(
        images[2],
        number=3,
        unit_number=2,
        media_type="image/jpeg",
        width=279,
        height=186,
        format_name="pptx",
    )
    _assert_image(
        images[3],
        number=4,
        unit_number=2,
        media_type="image/jpeg",
        width=305,
        height=250,
        format_name="pptx",
    )
    _assert_image(
        images[4],
        number=5,
        unit_number=2,
        media_type="image/jpeg",
        width=286,
        height=191,
        format_name="pptx",
    )
    ##########
    # SLIDES #
    ##########
    # slide 1
    tc.assertEqual("EU-funding visibility - art. 22 GA", pptx.units[0].title)
    expected = [
        'To be applied on all materials and communication activities:\n\nThe correct EU emblem: https://europa.eu/european-union/about-eu/symbols/flag_en; \nThe reference to the correct funding programme (to be put next to the EU emblem): “This [e.g. project, report, publication, conference, website, etc.] was funded by the European Union’s Justice Programme (2014-2020) or by the Rights, Equality and Citizenship Programme (REC 2014-2020)“;\n The following disclaimer: "The content of this [insert appropriate description, e.g. report, publication, conference, etc.] represents the views of the author only and is his/her sole responsibility. The European Commission does not accept any responsibility for use that may be made of the information it contains”.'
    ]
    tc.assertListEqual(expected, pptx.units[0].properties["pptx.content_placeholders"])

    tc.assertListEqual(["1"], pptx.units[0].properties["pptx.other_textboxes"])
    tc.assertEqual(1, pptx.units[0].number)

    # images
    tc.assertEqual(0, len(pptx.units[0].images))

    # slide 2
    tc.assertEqual("EU-funding visibility", pptx.units[1].title)

    expected = [
        "! Please choose the correct name of the funding Programme, either JUSTICE or REC, depending under which Programme your call for proposals was published and your grant was awarded:\n\nSupported by the Rights, Equality \x0band Citizenship Programme \nof the European Union (2014-2020) \x0b\n     This project is funded by the Justice \n      Programme of the European Union \n      (2014-2020)"
    ]
    tc.assertListEqual(expected, pptx.units[1].properties["pptx.content_placeholders"])

    # Order reflects visual position on slide (top to bottom, left to right)
    expected = ["This is the wrong EU emblem", "Don’t use this emblem!", "2"]
    tc.assertListEqual(expected, pptx.units[1].properties["pptx.other_textboxes"])

    # images (sorted by position on slide)
    tc.assertEqual(5, len(pptx.units[1].images))
    # test presence of metadata for first image (now image.png due to position sort)
    tc.assertEqual(1, pptx.units[1].images[0].number)
    tc.assertEqual("image.png", pptx.units[1].images[0].filename)
    tc.assertEqual("image/png", pptx.units[1].images[0].media_type)
    tc.assertEqual(12538, pptx.units[1].images[0].properties["pptx.size_bytes"])
    tc.assertIsNotNone(pptx.units[1].images[0].data)

    # full text
    expected = (
        "EU-funding visibility - art. 22 GA"
        + "\n"
        + "To be applied on all materials and communica"
    )
    tc.assertEqual(expected, pptx.full_text[:79])

    #########
    # Units #
    #########
    tc.assertEqual(3, len(list(pptx.units)))
    tc.assertEqual(len(pptx.units), len(list(pptx.units)))
    units = list(pptx.units)

    tc.assertEqual(0, len(units[0].images))
    tc.assertEqual("EU-funding visibility", units[0].text[:21])
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("slide", units[0].kind)
    tc.assertEqual("EU-funding visibility - art. 22 GA", units[0].title)

    tc.assertEqual(5, len(units[1].images))
    tc.assertEqual("This is the wrong EU ", units[1].text[:21])

    tc.assertEqual(0, len(units[2].images))
    tc.assertEqual("EU-funding visibility", units[2].text[:21])


def test_read_pptx_2() -> None:
    path = (
        "sharepoint2text/tests/resources/modern_ms/powerpoint/pptx_formula_image.pptx"
    )
    pptx: ExtractedDocument = next(read_pptx(read_file_to_file_like(path=path)))

    # Test canonical full text - formulas included (no comments or image captions)
    # Note: "A beach" is a regular textbox, not an image caption
    base_text = pptx.full_text
    tc.assertEqual(
        "The slide title\nThe first text line\n\n\n\n\nThe last text line\nA beach\n$$f(x)=\\frac{1}{\\sqrt{2\\pi\\sigma^{2}}}e^{-\\frac{(x-\\mu)^{2}}{2\\sigma^{2}}}$$",
        base_text,
    )

    # images
    tc.assertEqual(1, len(list(pptx.iter_images())))
    tc.assertEqual(1, len(pptx.units[0].images))
    tc.assertEqual(1, pptx.units[0].images[0].number)
    tc.assertEqual("image/jpeg", pptx.units[0].images[0].media_type)
    tc.assertEqual(1, pptx.units[0].images[0].properties["pptx.slide_number"])
    tc.assertEqual(1535390, pptx.units[0].images[0].properties["pptx.size_bytes"])
    # description is the alt text for accessibility (from descr attribute)
    tc.assertEqual(
        "Sandiger Weg zwischen zwei Hügeln, die ans Meer führen",
        pptx.units[0].images[0].description,
    )
    # caption is the shape name/title (from name attribute)
    # Note: in this file, name and descr have the same value
    tc.assertEqual(
        "Sandiger Weg zwischen zwei Hügeln, die ans Meer führen",
        pptx.units[0].images[0].caption,
    )

    # Canonical image description contains the caption (title/name)
    tc.assertEqual(
        "Sandiger Weg zwischen zwei Hügeln, die ans Meer führen",
        pptx.units[0].images[0].description,
    )
    tc.assertEqual(1535390, len(pptx.units[0].images[0].data or b""))
    _assert_image(
        pptx.units[0].images[0],
        number=1,
        unit_number=1,
        media_type="image/jpeg",
        width=1647,
        height=1098,
        format_name="pptx",
    )

    # comments go separately - they are not part of the full text body
    comments = [
        annotation
        for annotation in pptx.units[0].annotations
        if annotation.kind == "comment"
    ]
    tc.assertEqual(1, len(comments))
    tc.assertEqual("0", comments[0].author)
    tc.assertEqual("Not second?", comments[0].text)
    tc.assertEqual("2025-12-28T11:15:49.694", comments[0].properties["pptx.date"])
    tc.assertNotIn("Not second?", pptx.full_text)


def test_read_pptx_3() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/pptx_table.pptx"
    pptx: ExtractedDocument = next(read_pptx(read_file_to_file_like(path=path)))

    tables = list(pptx.iter_tables())
    tc.assertEqual(1, len(tables))
    table_1 = tables[0]
    tc.assertListEqual(
        [
            ["", "2020", "2021", "2022"],
            ["A", "1", "2", "3"],
            ["B", "4", "5", "6"],
            ["C", "7", "8", "9"],
            ["D", "10", "11", "12"],
        ],
        table_1.rows,
    )
    tc.assertEqual((5, 4), table_1.dimensions)
    tc.assertEqual(
        "2020\t2021\t2022\nA\t1\t2\t3\nB\t4\t5\t6\nC\t7\t8\t9\nD\t10\t11\t12",
        pptx.full_text,
    )

    #########
    # Units #
    #########
    units = list(pptx.units)
    tc.assertEqual(1, len(units))
    tc.assertListEqual(
        [
            ["", "2020", "2021", "2022"],
            ["A", "1", "2", "3"],
            ["B", "4", "5", "6"],
            ["C", "7", "8", "9"],
            ["D", "10", "11", "12"],
        ],
        units[0].tables[0].rows,
    )


def test_read_pptx_4_units() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/slide_titles.pptx"
    pptx: ExtractedDocument = next(read_pptx(read_file_to_file_like(path=path)))

    units = list(pptx.units)
    tc.assertEqual(2, len(units))
    tc.assertEqual("Title Slide 1", units[0].title)
    tc.assertEqual("Title Slide 2", units[1].title)


def test_read_pptx_5_full() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/Scope Ratings_Italy_update_October_2022.pptx"
    pptx: ExtractedDocument = next(read_pptx(read_file_to_file_like(path=path)))

    # full content
    tc.assertTrue(
        pptx.full_text.startswith("Italy’s credit outlook after the election")
    )
    tc.assertTrue(pptx.full_text.endswith("e +49 30 27891-0.\n15"))

    tc.assertEqual(17, len(list(pptx.iter_images())))

    # units
    tc.assertEqual(15, len(pptx.units))
    expected_text_boundaries = [
        ("Italy’s credit outlo", "ngs.com\nOctober 2022"),
        ("Italy’s credit outlo", "s over the long term"),
        ("Italy’s credit outlo", "&P, Moody’s, Fitch\n3"),
        ("Italy’s credit outlo", "irs, Scope Ratings\n4"),
        ("Italy’s credit outlo", "ond, Scope Ratings\n5"),
        ("Italy’s credit outlo", "ond, Scope Ratings\n6"),
        ("Italy’s credit outlo", "nce, Scope Ratings\n7"),
        ("Italy’s credit outlo", "ion, Scope Ratings\n8"),
        ("Italy’s credit outlo", "ond, Scope Ratings\n9"),
        ("Italy’s credit outlo", "nd, Scope Ratings\n10"),
        ("Italy’s credit outlo", " growth potential\n11"),
        ("Annex: Documentation", " housing methodology"),
        ("Headquarters\x0bBERLIN\x0b", "ww.scopeexplorer.com"),
        ("About Scope Group\nSc", "tive consistency.\n14"),
        ("Disclaimer\n“Scope Gr", "e +49 30 27891-0.\n15"),
    ]
    for unit, (expected_start, expected_end) in zip(
        pptx.units, expected_text_boundaries, strict=True
    ):
        tc.assertEqual(expected_start, unit.text[:20])
        tc.assertEqual(expected_end, unit.text[-20:])

    # 0
    tc.assertEqual(2, len(pptx.units[0].images))
    _assert_pptx_image(pptx.units[0].images[0], (1, 1, "image/jpeg", 302, 149))
    _assert_pptx_image(pptx.units[0].images[1], (2, 1, "image/png", 1104, 605))
    tc.assertIsNone(pptx.units[0].title)
    tc.assertListEqual(
        [
            "Italy’s credit outlook after the elections",
            "Alvise Lennkh-Yunus, CFA\nExecutive Director, Sovereign and Public Sector\x0ba.lennkh@scoperatings.com\n\nGiulia Branz, CFA\nSenior Analyst, Sovereign and Public Sector\x0bg.branz@scoperatings.com\n\nAlessandra Poli\nAssociate Analyst, Sovereign and Public Sector\x0ba.poli@scoperatings.com",
            "October 2022",
        ],
        pptx.units[0].properties["pptx.other_textboxes"],
    )

    # 1
    tc.assertEqual(0, len(pptx.units[1].images))
    # 2
    tc.assertEqual(1, len(pptx.units[2].images))
    _assert_pptx_image(pptx.units[2].images[0], (1, 3, "image/x-emf", None, None))
    # 3
    tc.assertEqual(2, len(pptx.units[3].images))
    _assert_pptx_image(pptx.units[3].images[0], (1, 4, "image/x-emf", None, None))
    _assert_pptx_image(pptx.units[3].images[1], (2, 4, "image/x-emf", None, None))
    # 4
    tc.assertEqual(2, len(pptx.units[4].images))
    _assert_pptx_image(pptx.units[4].images[0], (1, 5, "image/x-emf", None, None))
    _assert_pptx_image(pptx.units[4].images[1], (2, 5, "image/x-emf", None, None))
    # 5
    tc.assertEqual(2, len(pptx.units[5].images))
    _assert_pptx_image(pptx.units[5].images[0], (1, 6, "image/x-emf", None, None))
    _assert_pptx_image(pptx.units[5].images[1], (2, 6, "image/x-emf", None, None))
    # 6
    tc.assertEqual(2, len(pptx.units[6].images))
    _assert_pptx_image(pptx.units[6].images[0], (1, 7, "image/x-emf", None, None))
    _assert_pptx_image(pptx.units[6].images[1], (2, 7, "image/x-emf", None, None))
    # 7
    tc.assertEqual(2, len(pptx.units[7].images))
    _assert_pptx_image(pptx.units[7].images[0], (1, 8, "image/x-emf", None, None))
    _assert_pptx_image(pptx.units[7].images[1], (2, 8, "image/x-emf", None, None))
    # 8
    tc.assertEqual(2, len(pptx.units[8].images))
    _assert_pptx_image(pptx.units[8].images[0], (1, 9, "image/x-emf", None, None))
    _assert_pptx_image(pptx.units[8].images[1], (2, 9, "image/x-emf", None, None))
    # 9
    tc.assertEqual(2, len(pptx.units[9].images))
    _assert_pptx_image(pptx.units[9].images[0], (1, 10, "image/x-emf", None, None))
    _assert_pptx_image(pptx.units[9].images[1], (2, 10, "image/x-emf", None, None))
    # 10
    tc.assertEqual(0, len(pptx.units[10].images))
    # 11
    tc.assertEqual(0, len(pptx.units[11].images))
    tc.assertTrue(
        pptx.units[11].text.startswith("Annex: Documentation\nAdditional document")
    )
    # 12
    tc.assertEqual(0, len(pptx.units[12].images))
    # 13
    tc.assertEqual(0, len(pptx.units[13].images))
    # 14
    tc.assertEqual(0, len(pptx.units[14].images))


def test_read_pptx_slide_5_speaker_notes() -> None:
    """Extract the complete speaker note from slide 5 without its slide number."""
    path = (
        "sharepoint2text/tests/resources/modern_ms/powerpoint/"
        "Digital Transformation Video.pptx"
    )
    expected_note = (
        "Education example\n\n"
        "New World: Product is interactive online content, customer is end user.  "
        "Result is a personal learning plan. Engagement and retention\n\n"
        "New Needs: Personalization, customer tracking, new channels direct to "
        "consumer by passing existing institutions"
    )

    (pptx,) = read_pptx(read_file_to_file_like(path=path), ignore_images=True)
    slide = pptx.units[4]

    tc.assertEqual(5, slide.number)
    tc.assertEqual([Annotation(kind="note", text=expected_note)], slide.annotations)


def test_read_pptx__image_flag() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/pptx_images.pptx"
    pptx: ExtractedDocument = next(
        read_pptx(read_file_to_file_like(path=path), ignore_images=False)
    )
    tc.assertEqual(1, len(pptx.units[0].images))
    tc.assertEqual("PPTX text", pptx.full_text)

    pptx: ExtractedDocument = next(
        read_pptx(read_file_to_file_like(path=path), ignore_images=True)
    )
    tc.assertEqual(0, len(pptx.units[0].images))
    tc.assertEqual("PPTX text", pptx.full_text)


def test_read_docx_1() -> None:
    # An actual document from the web - this is likely created on a Windows client
    path = "sharepoint2text/tests/resources/modern_ms/word/GKIM_Skills_Framework_-_static.docx"
    docx: ExtractedDocument = next(read_docx(read_file_to_file_like(path=path)))

    # text is long. Verify only beginning
    tc.assertEqual("Welcome to the Government", docx.full_text[:25].strip())

    tc.assertEqual(230, docx.properties["docx.paragraph_count"])

    tc.assertEqual(17, docx.metadata.properties["docx.revision"])
    # Raw XML format uses 'Z' for UTC timezone
    tc.assertEqual("2023-01-20T16:07:00Z", docx.metadata.modified)
    tc.assertEqual("2022-04-19T14:03:00Z", docx.metadata.created)

    # test iterator
    tc.assertEqual(1, len(list(docx.units)))

    # images
    tc.assertEqual(1, len(list(docx.iter_images())))
    tc.assertEqual(list(docx.iter_images())[0], docx.units[0].images[0])

    tc.assertEqual(7, len(list(docx.iter_tables())))
    image = list(docx.iter_images())[0]
    tc.assertEqual(1, image.number)
    tc.assertEqual("image/png", image.media_type)
    tc.assertEqual(1823, image.width)
    tc.assertEqual(1052, image.height)

    # test full text
    tc.assertEqual("Welcome to the Government", docx.full_text[:25].strip())


def test_read_docx_2() -> None:
    # A converted docx from OSX pages - may not populate like a true MS client .docx
    # dedicated test for comment, table and footnote extraction
    path = "sharepoint2text/tests/resources/modern_ms/word/sample_with_comment_and_table.docx"

    docx: ExtractedDocument = next(read_docx(read_file_to_file_like(path=path)))
    # Formula with properly converted multiplication sign
    tc.assertEqual(
        "Hello World!\nAn image of space\nIncome\ntax\n119\n19\nAnother sentence after the table.\n$$\\frac{3}{4}\\times4=\\sqrt{9}$$",
        docx.full_text,
    )
    tc.assertEqual(docx.full_text, docx.units[0].text)
    tc.assertNotIn("Nice!", docx.full_text)
    all_annotations = list(docx.iter_annotations())
    comments = [
        annotation for annotation in all_annotations if annotation.kind == "comment"
    ]
    tc.assertEqual(1, len(comments))
    tc.assertEqual("0", comments[0].properties["docx.id"])
    tc.assertEqual("User", comments[0].author)
    tc.assertEqual("2025-12-28T09:16:57Z", comments[0].properties["docx.date"])
    tc.assertEqual("Nice!", comments[0].text)

    footnotes = [
        annotation for annotation in all_annotations if annotation.kind == "footnote"
    ]
    tc.assertListEqual(["-2", "1"], [note.properties["docx.id"] for note in footnotes])
    tc.assertListEqual(["", "A simple footnote"], [note.text for note in footnotes])

    headers = [
        annotation for annotation in all_annotations if annotation.kind == "header"
    ]
    footers = [
        annotation for annotation in all_annotations if annotation.kind == "footer"
    ]
    tc.assertListEqual(["My header"], [header.text for header in headers])
    tc.assertListEqual(
        ["default"], [header.properties["docx.type"] for header in headers]
    )
    tc.assertListEqual(["My footer"], [footer.text for footer in footers])
    tc.assertListEqual(
        ["default"], [footer.properties["docx.type"] for footer in footers]
    )

    tc.assertListEqual(
        [["Income", "tax"], ["119", "19"]], list(docx.iter_tables())[0].rows
    )

    # formulas (with converted multiplication sign)
    formulas = [
        annotation for annotation in all_annotations if annotation.kind == "formula"
    ]
    tc.assertEqual(1, len(formulas))
    tc.assertEqual("\\frac{3}{4}\\times4=\\sqrt{9}", formulas[0].text)
    tc.assertIs(formulas[0].properties["docx.is_display"], True)

    # section object
    sections = typing.cast(
        list[dict[str, float | str | None]], docx.properties["docx.sections"]
    )
    tc.assertEqual(1, len(sections))
    tc.assertAlmostEqual(8.268, sections[0]["page_width_inches"], places=1)
    tc.assertAlmostEqual(11.693, sections[0]["page_height_inches"], places=1)
    tc.assertAlmostEqual(0.7875, sections[0]["left_margin_inches"], places=1)
    tc.assertAlmostEqual(0.7875, sections[0]["right_margin_inches"], places=1)
    tc.assertAlmostEqual(0.7875, sections[0]["top_margin_inches"], places=1)
    tc.assertAlmostEqual(0.7875, sections[0]["bottom_margin_inches"], places=1)
    tc.assertIsNone(sections[0]["orientation"])

    # images
    images = list(docx.iter_images())
    tc.assertEqual(1, len(images))
    tc.assertEqual(1, len(list(docx.iter_images())))
    tc.assertEqual(1, len(list(docx.iter_tables())))
    tc.assertListEqual(
        [["Income", "tax"], ["119", "19"]], list(docx.iter_tables())[0].rows
    )
    tc.assertEqual(1, images[0].number)
    tc.assertEqual("image1.png", images[0].filename)
    tc.assertEqual("image/png", images[0].media_type)
    # description (alt text) is from pic:cNvPr[@descr]
    tc.assertEqual("Space", images[0].description)
    # caption is from the text box content (wps:txbx)
    tc.assertEqual("An image of space", images[0].caption)

    # Canonical image fields
    tc.assertEqual("image/png", images[0].media_type)
    tc.assertEqual("Space", images[0].description)
    tc.assertEqual("An image of space", images[0].caption)
    tc.assertEqual(828786, len(images[0].data or b""))
    tc.assertEqual(828786, images[0].properties["docx.size_bytes"])
    tc.assertEqual(930, images[0].width)
    tc.assertEqual(506, images[0].height)


def test_read_docx__image_flag() -> None:
    # A converted docx from OSX pages - may not populate like a true MS client .docx
    # dedicated test for comment, table and footnote extraction
    path = "sharepoint2text/tests/resources/modern_ms/word/document_with_image.docx"
    docx: ExtractedDocument = next(
        read_docx(read_file_to_file_like(path=path), ignore_images=False)
    )
    tc.assertEqual(1, len(list(docx.iter_images())))
    tc.assertEqual("Docx with image", docx.full_text)

    docx: ExtractedDocument = next(
        read_docx(read_file_to_file_like(path=path), ignore_images=True)
    )
    tc.assertEqual(0, len(list(docx.iter_images())))
    tc.assertEqual("Docx with image", docx.full_text)


def test_read_docx_image_and_toc() -> None:
    """Verify the contents hierarchy, image caption and description."""
    # Test for caption extraction from following paragraph with caption style
    path = "sharepoint2text/tests/resources/modern_ms/word/vorlage-abschlussarbeit.docx"
    docx: ExtractedDocument = next(read_docx(read_file_to_file_like(path=path)))

    tc.assertEqual("Inhaltsverzeichnis", docx.tables_of_contents[0].name)
    entries = docx.tables_of_contents[0].entries
    tc.assertEqual(5, len(entries))
    tc.assertEqual("1. Einleitung", entries[0].name)
    tc.assertEqual("2. [Erster Abschnitt]", entries[1].name)
    tc.assertEqual("3. [Name des zweiten Abschnitts]", entries[2].name)
    tc.assertEqual("4. [Fazit & Ausblick]", entries[3].name)
    tc.assertEqual("Literatur", entries[4].name)

    first = entries[1].sections
    tc.assertEqual(2, len(first))
    tc.assertEqual("2.1. [Name des ersten Unterabschnitts]", first[0].name)
    tc.assertEqual("2.2. [Name des zweiten Unterabschnitts]", first[1].name)

    children = first[1].sections
    tc.assertEqual(2, len(children))
    tc.assertEqual("2.2.1. [Name des ersten Unterunterabschnitts]", children[0].name)
    tc.assertEqual("2.2.2. [Name des zweiten Unterunterabschnitts]", children[1].name)

    second = entries[2].sections
    tc.assertEqual(3, len(second))
    tc.assertEqual("3.1. [Name des ersten Unterabschnitts]", second[0].name)
    tc.assertEqual("3.2. [Name des zweiten Unterabschnitts]", second[1].name)
    tc.assertEqual("3.3. [Name des dritten Unterabschnitts]", second[2].name)

    third = entries[3].sections
    tc.assertEqual(0, len(third))

    fourth = entries[4].sections
    tc.assertEqual(0, len(fourth))

    images = list(docx.iter_images())
    tc.assertEqual(1, len(images))
    tc.assertEqual(1, len(list(docx.iter_images())))
    tc.assertEqual(0, len(list(docx.iter_tables())))
    # image interface - caption from following paragraph with "HA-Bildunterschrift" style
    expected_caption = (
        "Abb. 1: Eine aus dem Internet heruntergeladene Bilddatei mit einer "
        "Bildunterschrift. Die Abbildungen und Tabellen bitte nicht als "
        "textumflossene Objekte, sondern so wie dies Bild als Absatz in den "
        "Text einbinden. Dieser Untertext hat die Formatvorlage "
        "\u201eHA-Bildunterschrift\u201c."
    )
    tc.assertEqual(expected_caption, images[0].caption)
    # description is the alt text (URL in this case)
    tc.assertEqual(
        "http://omgunmen.de/wp-content/uploads/2011/03/but-on-math-it-is.png",
        images[0].description,
    )


def test_read_docx__image_extraction_2() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/word/thesis-template.docx"
    docx: ExtractedDocument = next(read_docx(read_file_to_file_like(path=path)))

    images = list(docx.iter_images())
    tc.assertEqual(2, len(images))
    tc.assertEqual(2, len(list(docx.iter_images())))
    tc.assertEqual(4, len(list(docx.iter_tables())))
    figure_image = next(image for image in images if image.number == 2)
    tc.assertEqual("Illustration 1: [Figure title]", figure_image.caption)
    tc.assertEqual(
        """Ein Bild, das Zeichnung "Marketing" enthält.""",
        (figure_image.description or "").strip(),
    )

    # units
    tc.assertEqual(17, len(list(docx.units)))
    units = list(docx.units)
    tc.assertListEqual(["II. List of figures"], units[0].heading_path)
    tc.assertListEqual(["III. List of tables"], units[1].heading_path)
    tc.assertListEqual(["IV. List of formulas"], units[2].heading_path)
    tc.assertListEqual(["V. List of abbreviations"], units[3].heading_path)
    tc.assertListEqual(["VI. List of symbols"], units[4].heading_path)
    tc.assertListEqual(["Title 1 Chapter"], units[5].heading_path)
    tc.assertListEqual(["Title 2 Chapter"], units[6].heading_path)
    tc.assertListEqual(
        ["Title 2 Chapter", "2.1 Title Subchapter"], units[7].heading_path
    )
    # unit has an image
    tc.assertListEqual(
        ["Title 2 Chapter", "2.1 Title Subchapter", "2.1.1 Title Subchapter"],
        units[8].heading_path,
    )
    tc.assertEqual(54423, len(units[8].images[0].data or b""))

    # unit has an table
    tc.assertListEqual(
        ["Title 2 Chapter", "2.1 Title Subchapter", "2.1.2 Title Subchapter"],
        units[9].heading_path,
    )
    tc.assertEqual((3, 4), units[9].tables[0].dimensions)

    tc.assertListEqual(
        ["Title 2 Chapter", "2.2 Title Subchapter"],
        units[10].heading_path,
    )
    tc.assertListEqual(["Title 3 Chapter"], units[11].heading_path)
    tc.assertListEqual(["Title 4 Chapter"], units[12].heading_path)
    tc.assertListEqual(["VII. Appendix"], units[13].heading_path)
    tc.assertListEqual(["VIII. Bibliography"], units[14].heading_path)
    tc.assertListEqual(["VIII. Bibliography"], units[15].heading_path)
    tc.assertListEqual(["IX. Affidavit"], units[16].heading_path)


def test_read_docx__units() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/word/headings.docx"
    docx: ExtractedDocument = next(
        read_docx(file_like=read_file_to_file_like(path=path))
    )

    units = list(docx.units)
    tc.assertEqual(8, len(units))

    tc.assertIsInstance(units[0].images, list)
    tc.assertIsInstance(units[0].tables, list)

    # first unit
    tc.assertEqual(["Sample Document"], units[0].heading_path)
    tc.assertEqual(
        "This document was created using accessibility techniques for headings, lists, image alternate text, tables, and columns. It should be completely accessible using assistive technologies such as screen readers.",
        units[0].text,
    )
    tc.assertEqual(0, len(units[0].images))
    tc.assertEqual(0, len(units[0].tables))

    # second unit
    tc.assertEqual(["Sample Document", "Headings"], units[1].heading_path)
    tc.assertEqual(
        'There are eight section headings in this document. At the beginning, "Sample Document" is a level 1 heading. The main section headings, such as "Headings" and "Lists" are level 2 headings. The Tables section contains two sub-headings, "Simple Table" and "Complex Table," which are both level 3 headings.',
        units[1].text,
    )
    tc.assertEqual(0, len(units[1].images))
    tc.assertEqual(0, len(units[1].tables))

    # third unit
    tc.assertEqual(["Sample Document", "Lists"], units[2].heading_path)
    tc.assertEqual(
        (
            "The following outline of the sections of this document is an ordered "
            '(numbered) list with six items. The fifth item, "Tables," contains a nested '
            "unordered (bulleted) list with two items.\n"
            "Headings\n"
            "Lists\n"
            "Links\n"
            "Images\n"
            "Tables\n"
            "Simple Tables\n"
            "Complex Tables\n"
            "Columns"
        ),
        units[2].text,
    )
    tc.assertEqual(0, len(units[2].images))
    tc.assertEqual(0, len(units[2].tables))

    # Images section
    tc.assertEqual(["Sample Document", "Images"], units[4].heading_path)
    tc.assertEqual(2, len(units[4].images))
    tc.assertSetEqual(
        {"image1.gif", "image2.png"}, {img.filename for img in units[4].images}
    )
    tc.assertEqual(5437, len(units[4].images[0].data or b""))
    tc.assertEqual(7570, len(units[4].images[1].data or b""))
    tc.assertEqual(0, len(units[4].tables))

    # Tables section
    tc.assertEqual(1, len(units[5].tables))
    tc.assertEqual(list(docx.iter_tables())[0].rows, units[5].tables[0].rows)
    tc.assertEqual(1, len(units[6].tables))
    tc.assertEqual(list(docx.iter_tables())[1].rows, units[6].tables[0].rows)


def test_read_docx__unit_structure() -> None:
    path = "sharepoint2text/tests/resources/modern_ms/word/word_structure.docx"
    docx: ExtractedDocument = next(
        read_docx(file_like=read_file_to_file_like(path=path))
    )

    units = list(docx.units)
    tc.assertEqual(5, len(units))

    unit1 = units[0]
    tc.assertEqual(["The document title"], unit1.heading_path)
    tc.assertEqual("blabla", unit1.text)

    unit2 = units[1]
    tc.assertEqual(["The document title", "Chapter 1"], unit2.heading_path)
    tc.assertEqual("This is chapter 1", unit2.text)

    unit3 = units[2]
    tc.assertEqual(
        ["The document title", "Chapter 1", "Section 1.1"],
        unit3.heading_path,
    )
    tc.assertEqual("A subsection", unit3.text)

    unit4 = units[3]
    tc.assertEqual(["The document title", "Chapter 2"], unit4.heading_path)
    tc.assertEqual("This is chapter 2", unit4.text)

    unit5 = units[4]
    tc.assertEqual(["The document title", "Chapter 3"], unit5.heading_path)
    tc.assertEqual("This is chapter 3", unit5.text)


def test_docx_toc_parsing() -> None:
    """Verify the main and appendix tables and the text of nested sections."""
    path = "sharepoint2text/tests/resources/modern_ms/word/3a_hygieneplan_schulen.docx"
    result: ExtractedDocument = next(
        read_docx(file_like=read_file_to_file_like(path=path), path=path)
    )

    # general
    tc.assertEqual(45, len(result.units))

    main, appendix = result.tables_of_contents
    tc.assertEqual("Inhaltsverzeichnis", main.name)
    tc.assertEqual("Anlagenverzeichnis", appendix.name)
    tc.assertEqual(18, len(main.entries))
    tc.assertEqual(5, len(appendix.entries))
    tc.assertTrue(all(entry.text for entry in appendix.entries))
    tc.assertEqual(
        "Hygiene in Klassenräumen, Aufenthaltsräumen und Fluren", main.entries[0].name
    )
    tc.assertEqual("Hygiene im Sanitärbereich", main.entries[1].name)
    tc.assertEqual(
        "Persönliche Hygiene der Kinder und Jugendlichen", main.entries[2].name
    )
    tc.assertEqual("Küchenhygiene", main.entries[3].name)
    tc.assertEqual("Trinkwasserhygiene", main.entries[4].name)
    tc.assertEqual("Hygiene in Sporthallen", main.entries[5].name)
    tc.assertEqual("Außenbereich", main.entries[6].name)
    tc.assertEqual("Hygiene bei Tierhaltung", main.entries[7].name)
    tc.assertEqual("Erste Hilfe", main.entries[8].name)
    tc.assertEqual(
        "Belehrungen, Melde- und Benachrichtigungspflichten, Tätigkeits- und Aufenthaltsverbote",
        main.entries[9].name,
    )
    tc.assertEqual(
        "Spezielle Hygienemaßnahmen beim Auftreten übertragbarer Erkrankungen",
        main.entries[10].name,
    )
    tc.assertEqual("Abkürzungen und Bezugsadressen", main.entries[11].name)
    tc.assertEqual("Rechtsquellen", main.entries[12].name)
    tc.assertEqual("Literatur", main.entries[13].name)
    tc.assertEqual("Linkhinweise für weitere Informationen", main.entries[14].name)
    tc.assertEqual("Anlagenverzeichnis", main.entries[15].name)
    tc.assertEqual("Haftungsausschluss", main.entries[16].name)
    tc.assertEqual("Ansprechperson im LfGA NRW", main.entries[17].name)
    tc.assertEqual(
        "Anlage 1: Auszug aus § 6 Abs. 1 Satz 1 Nummer 1, 2 und 5 IfSG",
        appendix.entries[0].name,
    )
    tc.assertEqual("Anlage 2: Auszug aus § 8 IfSG", appendix.entries[1].name)
    tc.assertEqual("Anlage 3: Auszug aus § 34 IfSG", appendix.entries[2].name)
    tc.assertEqual("Anlage 4: Auszug aus § 9 Abs. 1, 3 und 4", appendix.entries[3].name)
    tc.assertEqual(
        "Anlage 5: Auszug aus § 20 Abs. 8 ff. IfSG:", appendix.entries[4].name
    )

    # 1
    tc.assertEqual(
        "Hygiene in Klassenräumen, Aufenthaltsräumen und Fluren", main.entries[0].name
    )
    tc.assertEqual("1", main.entries[0].level)
    tc.assertEqual("5", main.entries[0].start_page)
    tc.assertEqual(
        """1. Hygiene in Klassenräumen, Aufenthaltsräumen und Fluren

1.1. Lufthygiene
Mehrmals täglich sollte eine Stoßlüftung bzw. Querlüftung durch vollständig geöffnete Fenster über mehrere Minuten vorgenommen werden. Das Umweltbundesamt (UBA) empfiehlt ein 20-minütiges Intervall. [1]

1.2. Reinigung der Flächen, Gegenstände und Fußböden
Eine gründliche und regelmäßige Reinigung der Fußböden sowie häufig genutzter Flächen und Gegenstände ist wesentlich für einen guten Hygienestatus in der Einrichtung. Das Auslegen von Schmutzmatten im Eingangsbereich kann den Eintrag von Schmutz in das Gebäude reduzieren.
Fußböden (glatte Oberflächen, aber auch textile Bodenbeläge) müssen feucht zu reinigen und zu desinfizieren sein. Grundsätzlich ist in Schulen und sonstigen Ausbildungseinrichtungen für Kinder und Jugendliche eine Desinfektion nur dann erforderlich, wenn Verunreinigungen durch Ausscheidungen, Erbrochenes, Blut etc. auftreten oder Infektionserreger in der Einrichtung bekannt werden und die Gefahr einer Weiterverbreitung besteht. Zusätzlich zum Hygieneplan ist ein Reinigungs- und Desinfektionsplan erforderlich, der die Reinigung bzw. falls nötig Desinfektion der einzelnen Bereiche der Schule auflistet und zeitliche (Reinigungs-)Intervalle festlegt.
☞Landeszentrum Gesundheit Nordrhein-Westfalen (LZG.NRW): Muster-Reinigungs- und Desinfektionsplan

1.3. Umgang mit Spielzeugen, Lern- und Beschäftigungsmaterialien
Gegenstände wie Spielzeuge bzw. Lern- und Beschäftigungsmaterialien sind regelmäßig nass zu reinigen. Im Falle einer möglichen Kontamination mit Krankheitserregern, z. B. durch Ausscheidungen, kann eine Desinfektion der Gegenstände notwendig sein. Hier sind unbedingt die Herstellervorgaben zu beachten, um Beschädigungen zu vermeiden, z. B. bei Tablets. Es sollten keine Desinfektionsmittelrückstände auf den Gegenständen verbleiben.
Sind in der Einrichtung Textilien wie Decken, Bezüge, Kissen, Stofftiere etc. vorhanden, z. B. in Entspannungsbereichen oder Sofaecken, sind diese in regelmäßigen Abständen (z. B. wöchentlich) abzusaugen bzw. abnehmbare Bezüge zu waschen. Das Intervall ist hier abhängig von Häufigkeit und Intensität der Nutzung und entsprechend anzupassen. Insbesondere bei Verunreinigungen durch potentiell infektiöse Ausscheidungen wie Erbrochenes, Blut etc. ist sicherzustellen, dass die Wäsche so gewaschen wird, dass mögliche Krankheitserreger abgetötet werden (desinfizierende Wäsche). Es empfiehlt sich hierfür die Kochwäsche oder Temperaturen von mindestens 60 °C mit Nutzung desinfizierender, pulverförmiger Vollwaschmittel, z. B. mit Bleiche. [2] [3]
☞Bundesinstitut für Öffentliche Gesundheit (BIÖG): Haushaltshygiene
☞Kommission für Krankenhaushygiene und Infektionsprävention (KRINKO): Infektionsprävention in Heimen""",
        main.entries[0].text,
    )
    # 1.1
    tc.assertEqual("Lufthygiene", main.entries[0].sections[0].name)
    tc.assertEqual("1.1", main.entries[0].sections[0].level)
    tc.assertEqual("5", main.entries[0].sections[0].start_page)
    tc.assertEqual(
        """1.1. Lufthygiene
Mehrmals täglich sollte eine Stoßlüftung bzw. Querlüftung durch vollständig geöffnete Fenster über mehrere Minuten vorgenommen werden. Das Umweltbundesamt (UBA) empfiehlt ein 20-minütiges Intervall. [1]""",
        main.entries[0].sections[0].text,
    )
    # 1.2
    tc.assertEqual(
        "Reinigung der Flächen, Gegenstände und Fußböden",
        main.entries[0].sections[1].name,
    )
    tc.assertEqual("1.2", main.entries[0].sections[1].level)
    tc.assertEqual("5", main.entries[0].sections[1].start_page)
    tc.assertEqual(
        """1.2. Reinigung der Flächen, Gegenstände und Fußböden
Eine gründliche und regelmäßige Reinigung der Fußböden sowie häufig genutzter Flächen und Gegenstände ist wesentlich für einen guten Hygienestatus in der Einrichtung. Das Auslegen von Schmutzmatten im Eingangsbereich kann den Eintrag von Schmutz in das Gebäude reduzieren.
Fußböden (glatte Oberflächen, aber auch textile Bodenbeläge) müssen feucht zu reinigen und zu desinfizieren sein. Grundsätzlich ist in Schulen und sonstigen Ausbildungseinrichtungen für Kinder und Jugendliche eine Desinfektion nur dann erforderlich, wenn Verunreinigungen durch Ausscheidungen, Erbrochenes, Blut etc. auftreten oder Infektionserreger in der Einrichtung bekannt werden und die Gefahr einer Weiterverbreitung besteht. Zusätzlich zum Hygieneplan ist ein Reinigungs- und Desinfektionsplan erforderlich, der die Reinigung bzw. falls nötig Desinfektion der einzelnen Bereiche der Schule auflistet und zeitliche (Reinigungs-)Intervalle festlegt.
☞Landeszentrum Gesundheit Nordrhein-Westfalen (LZG.NRW): Muster-Reinigungs- und Desinfektionsplan""",
        main.entries[0].sections[1].text,
    )
    # 1.3
    tc.assertEqual(
        "Umgang mit Spielzeugen, Lern- und Beschäftigungsmaterialien",
        main.entries[0].sections[2].name,
    )
    tc.assertEqual("1.3", main.entries[0].sections[2].level)
    tc.assertEqual("5", main.entries[0].sections[2].start_page)
    tc.assertEqual(
        """1.3. Umgang mit Spielzeugen, Lern- und Beschäftigungsmaterialien
Gegenstände wie Spielzeuge bzw. Lern- und Beschäftigungsmaterialien sind regelmäßig nass zu reinigen. Im Falle einer möglichen Kontamination mit Krankheitserregern, z. B. durch Ausscheidungen, kann eine Desinfektion der Gegenstände notwendig sein. Hier sind unbedingt die Herstellervorgaben zu beachten, um Beschädigungen zu vermeiden, z. B. bei Tablets. Es sollten keine Desinfektionsmittelrückstände auf den Gegenständen verbleiben.
Sind in der Einrichtung Textilien wie Decken, Bezüge, Kissen, Stofftiere etc. vorhanden, z. B. in Entspannungsbereichen oder Sofaecken, sind diese in regelmäßigen Abständen (z. B. wöchentlich) abzusaugen bzw. abnehmbare Bezüge zu waschen. Das Intervall ist hier abhängig von Häufigkeit und Intensität der Nutzung und entsprechend anzupassen. Insbesondere bei Verunreinigungen durch potentiell infektiöse Ausscheidungen wie Erbrochenes, Blut etc. ist sicherzustellen, dass die Wäsche so gewaschen wird, dass mögliche Krankheitserreger abgetötet werden (desinfizierende Wäsche). Es empfiehlt sich hierfür die Kochwäsche oder Temperaturen von mindestens 60 °C mit Nutzung desinfizierender, pulverförmiger Vollwaschmittel, z. B. mit Bleiche. [2] [3]
☞Bundesinstitut für Öffentliche Gesundheit (BIÖG): Haushaltshygiene
☞Kommission für Krankenhaushygiene und Infektionsprävention (KRINKO): Infektionsprävention in Heimen""",
        main.entries[0].sections[2].text,
    )


def test_read_macro_enabled_docm() -> None:
    """Test .docm (macro-enabled Word) extraction - same structure as .docx."""
    path = "sharepoint2text/tests/resources/modern_ms/word/sample.docm"
    result: ExtractedDocument = next(
        read_docx(file_like=read_file_to_file_like(path=path), path=path)
    )
    # Verify it extracts as ExtractedDocument (same as .docx)
    tc.assertIsInstance(result, ExtractedDocument)
    tc.assertTrue(len(result.full_text) > 0)


def test_read_macro_enabled_xlsm() -> None:
    """Test .xlsm (macro-enabled Excel) extraction - same structure as .xlsx."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/sample.xlsm"
    result: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path), path=path)
    )
    # Verify it extracts as ExtractedDocument (same as .xlsx)
    tc.assertIsInstance(result, ExtractedDocument)
    tc.assertTrue(len(result.units) > 0)


def test_read_xlsb() -> None:
    """Test that XLSB extraction preserves worksheets, rows, and cell positions."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/excel.xlsb"
    result: ExtractedDocument = next(
        read_xlsx(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertListEqual(
        ["Sheet1", "Sheet2", "Sheet3"], [sheet.title for sheet in result.units]
    )
    tc.assertEqual(3, len(list(result.iter_tables())))

    sheet = result.units[0]
    tc.assertEqual((11, 52), sheet.tables[0].dimensions)
    tc.assertEqual("Atable", sheet.tables[0].rows[0][0])
    tc.assertEqual("Btable", sheet.tables[0].rows[0][2])
    tc.assertEqual("Zparam", sheet.tables[0].rows[0][18])
    tc.assertEqual(1.01, sheet.tables[0].rows[1][18])
    tc.assertEqual(1.0, sheet.tables[0].rows[2][2])
    tc.assertListEqual([], result.units[1].tables[0].rows)
    tc.assertListEqual([], result.units[2].tables[0].rows)

    full_text = result.full_text
    tc.assertTrue(full_text.startswith("Sheet1\nAtable"))
    tc.assertIn("Sheet2", full_text)
    tc.assertIn("Sheet3", full_text)


def test_read_xlsx__image_flag() -> None:
    """Test .xlsm (macro-enabled Excel) extraction - same structure as .xlsx."""
    path = "sharepoint2text/tests/resources/modern_ms/excel/excel_images.xlsx"
    result: ExtractedDocument = next(
        read_xlsx(
            file_like=read_file_to_file_like(path=path), path=path, ignore_images=False
        ),
    )
    tc.assertEqual(1, len(result.units[0].images))

    result: ExtractedDocument = next(
        read_xlsx(
            file_like=read_file_to_file_like(path=path), path=path, ignore_images=True
        ),
    )
    tc.assertEqual(0, len(result.units[0].images))


def test_read_macro_enabled_pptm() -> None:
    """Test .pptm (macro-enabled PowerPoint) extraction - same structure as .pptx."""
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/sample.pptm"
    result: ExtractedDocument = next(
        read_pptx(file_like=read_file_to_file_like(path=path), path=path)
    )
    # Verify it extracts as ExtractedDocument (same as .pptx)
    tc.assertIsInstance(result, ExtractedDocument)
    tc.assertTrue(len(result.units) > 0)


def test_markdown_export() -> None:
    """Retain the exact DOCX Markdown content produced on the main branch."""
    path = "sharepoint2text/tests/resources/modern_ms/word/sample_with_comment_and_table.docx"
    document = next(read_docx(read_file_to_file_like(path=path)))

    tc.assertEqual(
        "Hello World!\nAn image of space\nIncome\ntax\n119\n19\n"
        "Another sentence after the table.\n$$\\frac{3}{4}\\times4=\\sqrt{9}$$\n\n"
        "## Tables\n\n| Income | tax |\n|--------|-----|\n| 119    | 19  |",
        render_markdown(document),
    )


def test_password_protected__docx() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/docx-password-protected-pw123.docx"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_docx(file_like=read_file_to_file_like(path=path), path=path))


def test_password_protected__xlsx() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/xslx-password-protected-pw123.xlsx"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_xlsx(file_like=read_file_to_file_like(path=path), path=path))


def test_password_protected__pptx() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/pptx-password-protected-pw123.pptx"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_pptx(file_like=read_file_to_file_like(path=path), path=path))


def test_extract_annotations__docx() -> None:
    """Test that extract_annotations flag includes comments in text and ensures consistency."""
    path = "sharepoint2text/tests/resources/modern_ms/word/sample_with_comment_and_table.docx"

    # Without extract_annotations - comments should NOT be in full_text
    docx: ExtractedDocument = next(
        read_docx(read_file_to_file_like(path=path), extract_annotations=False)
    )
    tc.assertNotIn("Nice!", docx.full_text)
    tc.assertNotIn("[Comment:", docx.full_text)

    # With extract_annotations - comments should be in full_text
    docx_with_annotations: ExtractedDocument = next(
        read_docx(read_file_to_file_like(path=path), extract_annotations=True)
    )
    tc.assertIn("[Comment:", docx_with_annotations.full_text)
    tc.assertIn("Nice!", docx_with_annotations.full_text)

    # Verify full_text equals concatenated unit text (key consistency requirement)
    concatenated_unit_text = "\n".join(
        unit.text for unit in docx_with_annotations.units if unit.text
    ).strip()
    tc.assertEqual(docx_with_annotations.full_text, concatenated_unit_text)


def test_extract_annotations__pptx() -> None:
    """Test that extract_annotations flag includes comments in text and ensures consistency."""
    path = (
        "sharepoint2text/tests/resources/modern_ms/powerpoint/pptx_formula_image.pptx"
    )

    # Without extract_annotations - comments should NOT be in full_text
    pptx: ExtractedDocument = next(
        read_pptx(read_file_to_file_like(path=path), extract_annotations=False)
    )
    tc.assertNotIn("Not second?", pptx.full_text)
    tc.assertNotIn("[Comment:", pptx.full_text)

    # With extract_annotations - comments should be in full_text
    pptx_with_annotations: ExtractedDocument = next(
        read_pptx(read_file_to_file_like(path=path), extract_annotations=True)
    )
    tc.assertIn("[Comment:", pptx_with_annotations.full_text)
    tc.assertIn("Not second?", pptx_with_annotations.full_text)

    # Verify full_text equals concatenated unit text (key consistency requirement)
    concatenated_unit_text = "\n".join(
        unit.text for unit in pptx_with_annotations.units if unit.text
    ).strip()
    tc.assertEqual(pptx_with_annotations.full_text, concatenated_unit_text)


def test_extract_annotations__api_integration() -> None:
    """Test that extract_annotations flag works via the read_file API."""
    import sharepoint2text

    docx_path = "sharepoint2text/tests/resources/modern_ms/word/sample_with_comment_and_table.docx"
    pptx_path = (
        "sharepoint2text/tests/resources/modern_ms/powerpoint/pptx_formula_image.pptx"
    )

    # DOCX via read_file API
    docx: ExtractedDocument = next(
        sharepoint2text.read_file(docx_path, extract_annotations=True)
    )
    tc.assertIn("[Comment:", docx.full_text)
    tc.assertIn("Nice!", docx.full_text)
    # Verify consistency
    concatenated = "\n".join(unit.text for unit in docx.units if unit.text).strip()
    tc.assertEqual(docx.full_text, concatenated)

    # PPTX via read_file API
    pptx: ExtractedDocument = next(
        sharepoint2text.read_file(pptx_path, extract_annotations=True)
    )
    tc.assertIn("[Comment:", pptx.full_text)
    tc.assertIn("Not second?", pptx.full_text)
    # Verify consistency
    concatenated = "\n".join(unit.text for unit in pptx.units if unit.text).strip()
    tc.assertEqual(pptx.full_text, concatenated)


# Cell comments


@pytest.mark.parametrize("extension", ["xlsx", "xlsm"])
def test_excel_sheet_comments(extension: str) -> None:
    """Keep authored comments on the owning sheet even for an empty cell."""
    wb = Workbook()
    wb.active.title = "Summary"
    sheet = wb.create_sheet("Sales")
    sheet["A1"] = "Name"
    sheet["A2"] = "Ann"
    sheet["A2"].comment = Comment("Review", "Sam")
    sheet["AB4"].comment = Comment("Missing", "Jo")
    data = BytesIO()
    wb.save(data)
    for enabled in (False, True):
        with tc.subTest(enabled=enabled):
            (doc,) = sp.read_bytes(
                data,
                extension=extension,
                extract_annotations=enabled,
                ignore_images=True,
            )
            tc.assertEqual([], doc.units[0].annotations)
            tc.assertEqual(
                [
                    sp.Annotation("comment", "Review", "Sam", "A2"),
                    sp.Annotation("comment", "Missing", "Jo", "AB4"),
                ],
                doc.units[1].annotations,
            )
            tc.assertEqual([["Name"], ["Ann"]], doc.units[1].tables[0].rows)
            suffix = (
                "\n[Comment: A2 (Sam): Review]\n[Comment: AB4 (Jo): Missing]"
                if enabled
                else ""
            )
            tc.assertEqual("Sales\nName\n Ann" + suffix, doc.units[1].text)


def test_open_document_comments_keep_cell_data_clean() -> None:
    """Keep original dates, cell addresses and comments out of table values."""
    path = RESOURCES / "open_office/spreadsheet_ods/sample_spreadsheet.ods"
    (doc,) = sp.read_file(path)
    unit = doc.units[0]
    tc.assertEqual("Widget A", unit.tables[0].rows[1][0])
    tc.assertEqual(["A2", "A8"], [note.target for note in unit.annotations])
    (annotated,) = sp.read_file(path, extract_annotations=True)
    tc.assertEqual(unit.tables, annotated.units[0].tables)
    tc.assertEqual(
        "Sales Data\nProduct\tQ1\tQ2\tQ3\tQ4\tTotal\nWidget A\t1500\t1800\t2100\t2400\t7800"
        "\nWidget B\t800\t950\t1100\t1250\t4100\nWidget C\t2200\t2500\t2800\t3100\t10600"
        "\nWidget D\t450\t520\t600\t680\t2250\nTotal\t4950\t5770\t6600\t7430\t24750"
        "\nNotes: All figures are in USD thousands. Data subject to final audit."
        "\n[Comment: A2 (User): This is our best-selling product line.]"
        "\n[Comment: A8 (User): Remember to update these figures after the quarterly review meeting.]",
        annotated.units[0].text,
    )


def test_legacy_excel_comment_only_sheet() -> None:
    """Read a BIFF4 worksheet with a single NOTE record and no cell values."""
    data = (
        bytes.fromhex("0904 0600 0000 1000 0000 1c00 0b00 0200 1b00 0500")
        + b"Check"
        + bytes.fromhex("0a00 0000")
    )
    (doc,) = sp.read_bytes(data, extension="xls", extract_annotations=True)
    tc.assertEqual(
        [sp.Annotation("comment", "Check", None, "AB3")], list(doc.iter_annotations())
    )
    tc.assertEqual("[Comment: AB3: Check]", doc.full_text)


def test_binary_excel_comment_relationship() -> None:
    """Read BrtCommentAuthor, BrtBeginComment and BrtCommentText on the second sheet."""
    body = struct.pack("<IIIII", 0, 2, 2, 27, 27) + bytes(16)
    author = struct.pack("<I", 3) + "Sam".encode("utf-16le")
    text = struct.pack("<BI", 0, 5) + "Check".encode("utf-16le")
    records = b"".join(
        struct.pack("<HB", tag, len(payload)) + payload
        for tag, payload in [
            (0x4F8, author),
            (0x4FB, body),
            (0x4FD, text),
            (0x4FC, b""),
        ]
    )
    data = BytesIO()
    rel = (
        b'<Relationship Id="comment" Type="http://schemas.openxmlformats.org/'
        b'officeDocument/2006/relationships/comments" Target="../comments7.bin"/></Relationships>'
    )
    with (
        ZipFile(RESOURCES / "modern_ms/excel/excel.xlsb") as source,
        ZipFile(data, "w") as archive,
    ):
        for path in source.namelist():
            content = source.read(path)
            if path == "xl/worksheets/_rels/sheet2.bin.rels":
                content = content.replace(b"</Relationships>", rel)
            archive.writestr(path, content)
        archive.writestr("xl/comments7.bin", records)
    (doc,) = sp.read_bytes(data, extension="xlsb")
    tc.assertEqual([], doc.units[0].annotations)
    tc.assertEqual(
        [sp.Annotation("comment", "Check", "Sam", "AB3")], doc.units[1].annotations
    )
    tc.assertEqual([], doc.units[2].annotations)


# Word tables of contents


def _document(body: str) -> ExtractedDocument:
    """Read a minimal DOCX with a localized style identifier."""
    stream = BytesIO()
    with ZipFile(stream, "w") as archive:
        archive.writestr(
            "word/document.xml",
            f'<w:document xmlns:w="{W_NS}"><w:body>{body}</w:body></w:document>',
        )
        archive.writestr(
            "word/styles.xml",
            f"""<w:styles xmlns:w="{W_NS}">
            <w:style w:styleId="子"><w:name w:val="toc 2"/></w:style>
        </w:styles>""",
        )
    return next(read_docx(stream))


def test_toc_entry_name_round_trip() -> None:
    """Preserve a named entry through document serialization."""
    document = _document("")
    document.tables_of_contents.append(
        TableOfContents(entries=[TocEntry(name="Overview")])
    )
    restored = document_from_dict(document_to_dict(document))
    assert restored.tables_of_contents[0].entries[0].name == "Overview"


def test_nested_toc_fields() -> None:
    """Preserve split field codes, localized titles and page labels through JSON."""
    document = _document(
        """
        <w:sdt><w:sdtContent>
        <w:p><w:r><w:t>目次</w:t><w:fldChar w:fldCharType="begin"/>
        <w:instrText> TO</w:instrText><w:instrText>C </w:instrText>
        <w:fldChar w:fldCharType="separate"/><w:t>第一章</w:t><w:tab/>
        <w:t>概要</w:t><w:tab/><w:t>iv</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="子"/></w:pPr>
        <w:r><w:t>2026 年</w:t><w:tab/></w:r>
        <w:fldSimple w:instr="PAGEREF anchor"><w:r><w:t>v</w:t></w:r></w:fldSimple>
        <w:r><w:fldChar w:fldCharType="end"/><w:t>outside</w:t></w:r></w:p>
        </w:sdtContent></w:sdt>
        <w:p><w:r><w:t>正文</w:t></w:r></w:p>
    """
    )
    (root,) = document.tables_of_contents[0].entries
    assert (root.level, root.name, root.start_page) == ("第一章", "概要", "iv")
    (child,) = root.sections
    assert (child.level, child.name, child.start_page) == ("", "2026 年", "v")
    assert (
        document_from_dict(document_to_dict(document)).tables_of_contents
        == document.tables_of_contents
    )


def test_toc_requires_word_field() -> None:
    """Ignore paragraphs that only resemble table of contents entries."""
    document = _document(
        """
        <w:p><w:pPr><w:pStyle w:val="子"/></w:pPr>
        <w:r><w:t>1.2</w:t><w:tab/><w:t>本文</w:t><w:tab/><w:t>3</w:t></w:r></w:p>
    """
    )
    assert document.tables_of_contents == []


def test_independent_toc_fields() -> None:
    """Reset nesting across fields and honor hidden pages and custom separators."""
    document = _document(
        r"""
        <w:p><w:fldSimple w:instr="TOC \n"><w:r>
        <w:t>١</w:t><w:tab/><w:t>تمهيد</w:t></w:r></w:fldSimple></w:p>
        <w:p><w:pPr><w:pStyle w:val="子"/></w:pPr>
        <w:fldSimple w:instr='TOC \p " — "'><w:r>
        <w:t>内容 — １２</w:t></w:r></w:fldSimple></w:p>
    """
    )
    first_table, second_table = document.tables_of_contents
    (first,) = first_table.entries
    (second,) = second_table.entries
    assert (first.level, first.name, first.start_page) == ("١", "تمهيد", "")
    assert (second.level, second.name, second.start_page) == ("", "内容", "１２")


def test_toc_section_text() -> None:
    """Include nested headings and tables up to the next peer heading."""
    document = _document(
        """
        <w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>TOC</w:instrText>
        <w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:tab/>
        <w:t>Start</w:t><w:tab/><w:t>2</w:t></w:r></w:p>
        <w:p><w:r><w:t>1.1</w:t><w:tab/><w:t>Detail</w:t><w:tab/><w:t>2</w:t></w:r></w:p>
        <w:p><w:r><w:t>2</w:t><w:tab/><w:t>End</w:t><w:tab/><w:t>3</w:t>
        <w:fldChar w:fldCharType="end"/></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Start</w:t></w:r></w:p>
        <w:p/>
        <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Detail</w:t></w:r></w:p>
        <w:p><w:r><w:t>Some text</w:t></w:r></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p/>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>End</w:t></w:r></w:p>
        <w:p><w:r><w:t>Last</w:t></w:r></w:p>
        """
    )
    first, last = document.tables_of_contents[0].entries
    assert first.text == "1. Start\n\n1.1. Detail\nSome\u00a0text\nCell"
    assert first.sections[0].text == "1.1. Detail\nSome\u00a0text\nCell"
    assert last.text == "2. End\nLast"
    assert (
        document_from_dict(document_to_dict(document)).tables_of_contents
        == document.tables_of_contents
    )


def test_toc_bookmarked_custom_heading() -> None:
    """Match a bookmarked custom heading while ignoring earlier prose."""
    document = _document(
        """
        <w:p><w:fldSimple w:instr="TOC"><w:r><w:t>Appendix</w:t></w:r></w:fldSimple></w:p>
        <w:p><w:r><w:t>Appendix</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Custom"/></w:pPr>
        <w:bookmarkStart w:id="1" w:name="_Toc123"/><w:r><w:t>Appendix</w:t></w:r>
        <w:bookmarkEnd w:id="1"/></w:p>
        <w:p><w:r><w:t>Notes</w:t></w:r></w:p>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Other</w:t></w:r></w:p>
        """
    )
    assert document.tables_of_contents[0].entries[0].text == "Appendix\nNotes"


def test_named_tables_of_contents() -> None:
    """Keep inline and preceding titles separate from entries and ordinary prose."""
    document = _document(
        """
        <w:p><w:r><w:t>目次</w:t></w:r>
        <w:fldSimple w:instr="TOC"><w:r><w:t>One</w:t></w:r></w:fldSimple></w:p>
        <w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr><w:r><w:t>Index</w:t></w:r></w:p>
        <w:p><w:fldSimple w:instr="TOC"><w:r><w:t>Two</w:t></w:r></w:fldSimple></w:p>
        <w:p><w:r><w:t>Ordinary prose</w:t></w:r></w:p>
        <w:p><w:fldSimple w:instr="TOC"><w:r><w:t>Three</w:t></w:r></w:fldSimple></w:p>
        """
    )
    tables = document.tables_of_contents
    assert [table.name for table in tables] == ["目次", "Index", ""]
    assert [[entry.name for entry in table.entries] for table in tables] == [
        ["One"],
        ["Two"],
        ["Three"],
    ]
    payload = document_to_dict(document)
    body = payload["document"]
    assert isinstance(body, dict) and "toc" not in body
    assert "tables_of_contents" in body
    assert document_from_dict(payload).tables_of_contents == tables


def test_toc_start_page_json() -> None:
    """Expose the cached starting page label under the same name in JSON and Python."""
    document = _document(
        '<w:p><w:fldSimple w:instr="TOC"><w:r><w:t>Intro</w:t><w:tab/>'
        "<w:t>iv</w:t></w:r></w:fldSimple></w:p>"
    )
    payload = document_to_dict(document)
    body = payload["document"]
    assert isinstance(body, dict)
    tables = body["tables_of_contents"]
    assert isinstance(tables, list) and isinstance(tables[0], dict)
    entries = tables[0]["entries"]
    assert isinstance(entries, list) and isinstance(entries[0], dict)
    assert entries[0]["start_page"] == "iv"
    assert "page" not in entries[0]
    restored = document_from_dict(payload)
    assert restored.tables_of_contents[0].entries[0].start_page == "iv"


# Excel extraction performance


def test_formatting_does_not_expand_every_excel_row() -> None:
    """Keep internal gaps and whitespace while reading rows at their actual width."""
    book = Workbook()
    sheet = book.active
    sheet.append(["ID", "Label"])
    sheet.append([0, "  "])
    sheet["C4"] = False
    sheet["XFD5"].number_format = "0.00"
    stream = BytesIO()
    book.save(stream)

    widths: list[int] = []
    iter_rows = ReadOnlyWorksheet.iter_rows

    def observe_rows(
        worksheet: ReadOnlyWorksheet, *, values_only: bool
    ) -> Iterator[Sequence[object]]:
        """Record the widths emitted by openpyxl before extraction trims cells."""
        for row in iter_rows(worksheet, values_only=values_only):
            widths.append(len(row))
            yield row

    with patch.object(ReadOnlyWorksheet, "iter_rows", observe_rows):
        (document,) = read_bytes(stream, extension="xlsx")

    (unit,) = document.units
    tc.assertEqual(
        [
            ["ID", "Label", "Unnamed: 2"],
            [0, "  ", None],
            [None, None, None],
            [None, None, False],
        ],
        unit.tables[0].rows,
    )
    tc.assertEqual(
        "Sheet\nID Label Unnamed: 2\n 0                 \n                   \n              False",
        unit.text,
    )
    tc.assertEqual([2, 2, 0, 3, 16384], widths)


def test_excel_uses_real_cells_when_dimensions_are_stale() -> None:
    """Read values past an understated range and pad short rows just once."""
    book = Workbook()
    book.active.append(["Key", "Value"])
    book.active.append(["x", 1])
    book.active["B3"] = 2
    stream = BytesIO()
    book.save(stream)
    edited = BytesIO()
    with ZipFile(stream) as source, ZipFile(edited, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(b'ref="A1:B3"', b'ref="A1:A1"')
            target.writestr(name, data)

    (document,) = read_bytes(edited, extension="xlsx")
    (unit,) = document.units
    tc.assertEqual([["Key", "Value"], ["x", 1], [None, 2]], unit.tables[0].rows)
    tc.assertEqual("Sheet\nKey Value\n  x     1\n        2", unit.text)


def test_image_free_xls_never_unpacks_an_image_record() -> None:
    """Avoid interpreting unrelated workbook data as OfficeArt headers."""
    path = RESOURCES / "legacy_ms/mwe.xls"
    with patch.object(
        xls_extractor, "_RECORD_HEADER", wraps=xls_extractor._RECORD_HEADER
    ) as header:
        (document,) = read_file(path)

    tc.assertEqual([], list(document.iter_images()))
    tc.assertEqual([["colA", "colB"], [1, 2]], document.units[0].tables[0].rows)
    tc.assertEqual(0, header.unpack_from.call_count)


def test_xls_recovers_after_invalid_records_and_skips_embedded_signatures() -> None:
    """Skip truncated headers, invalid lengths and apparent records inside images."""
    header = struct.Struct("<HHI")
    png = 0xF01E
    jpeg = 0xF01D
    single_uid = bytes(17)
    double_uid = bytes(33)
    nested = header.pack(0, jpeg, 20) + single_uid + b"bad"
    payload = b"start" + nested
    data = (
        b"\x1e\xf0"
        + header.pack(0, png, 0)
        + header.pack(0, jpeg, 0xFFFFFFFF)
        + header.pack(0, png, len(single_uid))
        + single_uid
        + header.pack(0, png, len(single_uid) + len(payload))
        + single_uid
        + payload
        + header.pack(0x46B0, jpeg, len(double_uid) + 3)
        + double_uid
        + b"end"
        + b"\x00\x00\x1e\xf0"
    )
    tc.assertEqual(
        [(png, payload), (jpeg, b"end")], list(xls_extractor._iter_blips(data))
    )
