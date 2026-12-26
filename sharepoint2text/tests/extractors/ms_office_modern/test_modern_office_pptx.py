"""Verify PPTX and PPTM extraction."""

import io
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import pytest

import sharepoint2text as sp
from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.ms_modern.pptx_extractor import read_pptx
from sharepoint2text.parsing.models import Annotation, ExtractedDocument, ImageAsset
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None

POWERPOINT = Path(__file__).parents[2] / "resources/modern_ms/powerpoint"
NOTES = b"""<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>
 <p:sp><p:nvSpPr><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>
 <p:txBody><a:p><a:r><a:t>1</a:t></a:r></a:p></p:txBody></p:sp>
 <p:sp><p:nvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>
 <p:txBody><a:p><a:r><a:t>Explain </a:t></a:r><a:r><a:t>sales</a:t></a:r></a:p>
 <a:p><a:r><a:t>Then pause.</a:t></a:r></a:p></p:txBody></p:sp>
 </p:spTree></p:cSld></p:notes>"""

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
    """Check the image metadata and its position in the document."""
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


def test_read_pptx_1() -> None:
    """Verify slide content and images in the visibility guidelines."""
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
    """Verify the presentation containing a formula and an image."""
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
    """Verify extraction of a PowerPoint table."""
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
    """Verify slide units in the slide titles presentation."""
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/slide_titles.pptx"
    pptx: ExtractedDocument = next(read_pptx(read_file_to_file_like(path=path)))

    units = list(pptx.units)
    tc.assertEqual(2, len(units))
    tc.assertEqual("Title Slide 1", units[0].title)
    tc.assertEqual("Title Slide 2", units[1].title)


def test_read_pptx_5_full() -> None:
    """Verify the extracted contents of the Italy ratings presentation."""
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
    """Verify that the image flag controls slide image extraction."""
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


def test_read_macro_enabled_pptm() -> None:
    """Test .pptm (macro-enabled PowerPoint) extraction - same structure as .pptx."""
    path = "sharepoint2text/tests/resources/modern_ms/powerpoint/sample.pptm"
    result: ExtractedDocument = next(
        read_pptx(file_like=read_file_to_file_like(path=path), path=path)
    )
    # Verify it extracts as ExtractedDocument (same as .pptx)
    tc.assertIsInstance(result, ExtractedDocument)
    tc.assertTrue(len(result.units) > 0)


def test_password_protected__pptx() -> None:
    """Verify that encrypted PPTX input raises the encryption error."""
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/pptx-password-protected-pw123.pptx"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_pptx(file_like=read_file_to_file_like(path=path), path=path))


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


def _presentation(name: str, target: str) -> bytes:
    """Add an out-of-order notes part to a real slide."""
    result = io.BytesIO()
    rel = (
        '<Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/'
        f'2006/relationships/notesSlide" Target="{target}"/></Relationships>'
    )
    with ZipFile(POWERPOINT / name) as source, ZipFile(result, "w") as archive:
        for path in source.namelist():
            data = source.read(path)
            if path == "ppt/slides/_rels/slide1.xml.rels":
                data = data.replace(b"</Relationships>", rel.encode())
            archive.writestr(path, data)
        archive.writestr("ppt/notesSlides/notesSlide7.xml", NOTES)
    return result.getvalue()


@pytest.mark.parametrize(
    ("name", "target"),
    [
        ("pptx_table.pptx", "../notesSlides/notesSlide7.xml"),
        ("sample.pptm", "/ppt/notesSlides/notesSlide7.xml"),
    ],
)
def test_speaker_notes(name: str, target: str) -> None:
    """Read only speaker text and append it to the slide text on request."""
    data = _presentation(name, target)
    expected = "2020\t2021\t2022\nA\t1\t2\t3\nB\t4\t5\t6\nC\t7\t8\t9\nD\t10\t11\t12"
    notes = [sp.Annotation(kind="note", text="Explain sales\nThen pause.")]
    for enabled in (False, True):
        with tc.subTest(enabled=enabled):
            (document,) = sp.read_bytes(
                data,
                filename=name,
                options=sp.ExtractionOptions(
                    include_images=False, annotations_in_text=enabled
                ),
            )
            tc.assertEqual(notes, list(document.iter_annotations()))
            suffix = "\n[Note: Explain sales\nThen pause.]" if enabled else ""
            tc.assertEqual(expected + suffix, document.full_text)


def test_missing_notes_relationship_target() -> None:
    """Ignore unlinked notes and tolerate a missing destination."""
    data = _presentation("pptx_table.pptx", "../notesSlides/missing.xml")
    (doc,) = sp.read_bytes(data, filename="deck.pptx")
    tc.assertEqual([], list(doc.iter_annotations()))
