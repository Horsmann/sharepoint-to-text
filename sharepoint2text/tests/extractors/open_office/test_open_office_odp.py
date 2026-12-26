"""Verify ODP extraction."""

import typing
from unittest import TestCase

from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.open_office.odp_extractor import read_odp
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.open_office.utils import (
    _annotations,
    _assert_image,
)
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_password_protected__odp() -> None:
    """Verify that encrypted ODP input raises the encryption error."""
    path = "sharepoint2text/tests/resources/open_office/password_protected/odp-password-protected-pw123.odp"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_odp(file_like=read_file_to_file_like(path=path), path=path))


def test_read_open_office__presentation_aoo() -> None:
    """Verify slide text in an Apache OpenOffice presentation."""
    path = "sharepoint2text/tests/resources/open_office/apache_oo/aoo_presentation.odp"
    odp: ExtractedDocument = next(
        read_odp(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("Test text", odp.full_text)


def test_read_open_office__presentation_with_notes() -> None:
    """Verify speaker notes on the first slide."""
    path = "sharepoint2text/tests/resources/open_office/presentation_odp/slide_with_notes.odp"
    odp: ExtractedDocument = next(
        read_odp(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertListEqual(
        ["This is an example text in the notes section"],
        [annotation.text for annotation in _annotations(odp.units[0], "note")],
    )


def test_read_open_office__presentation_with_table() -> None:
    """Verify extraction of a table from a slide."""
    path = "sharepoint2text/tests/resources/open_office/presentation_odp/odp_with_table.odp"
    odp: ExtractedDocument = next(
        read_odp(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("A slide with table", odp.full_text)

    #########
    # Units #
    #########
    units = list(odp.units)
    tc.assertEqual(1, len(units))
    tc.assertEqual(
        [["A", "B"], ["1", "2"]],
        list(odp.units)[0].tables[0].rows,
    )

    tc.assertEqual(1, units[0].number)
    tc.assertEqual("slide", units[0].kind)
    tc.assertEqual("A slide with table", units[0].title)
    tc.assertEqual(1, units[0].properties["odp.slide_number"])
    tc.assertEqual(["A slide with table"], units[0].properties["odp.location"])


def test_read_open_office__presentation() -> None:
    """Verify slide text, comments, and speaker notes."""
    path = "sharepoint2text/tests/resources/open_office/presentation_odp/sample_presentation.odp"
    odp: ExtractedDocument = next(
        read_odp(file_like=read_file_to_file_like(path=path), path=path)
    )

    # File metadata
    tc.assertEqual(".odp", odp.source.extension)
    tc.assertEqual("sample_presentation.odp", odp.source.filename)

    # Document metadata
    tc.assertEqual("ODFPY/1.4.1", odp.metadata.properties["odf.generator"])

    # Slides
    tc.assertEqual(3, len(odp.units))
    tc.assertEqual(3, len(odp.units))

    # Slide 1
    tc.assertEqual(1, odp.units[0].number)
    tc.assertEqual("Slide1", odp.units[0].properties["odp.name"])
    tc.assertEqual("Hello World Presentation", odp.units[0].title)
    body_text = typing.cast(list[str], odp.units[0].properties["odp.body_text"])
    other_text = typing.cast(list[str], odp.units[0].properties["odp.other_text"])
    tc.assertIn("Created with Python and odfpy", body_text)
    tc.assertIn("Sample Presentation - Header", other_text)
    tc.assertIn("Confidential | Page 1 | 2025", other_text)
    tc.assertEqual(
        ["Speaker notes for Slide 1: Welcome the audience and introduce the topic."],
        [annotation.text for annotation in _annotations(odp.units[0], "note")],
    )
    # No images in this sample
    tc.assertEqual(0, len(odp.units[0].images))

    # Slide 2
    tc.assertEqual(2, odp.units[1].number)
    tc.assertEqual("Slide2", odp.units[1].properties["odp.name"])
    tc.assertEqual("Content Slide", odp.units[1].title)
    # Body text contains annotation marker that gets extracted separately
    body_text = typing.cast(list[str], odp.units[1].properties["odp.body_text"])
    tc.assertTrue(any("ODP features" in text for text in body_text))
    # Table on slide 2
    tc.assertEqual(1, len(odp.units[1].tables))
    tc.assertEqual(
        [["Header 1", "Header 2"], ["Cell A", "Cell B"]],
        odp.units[1].tables[0].rows,
    )
    tc.assertEqual(
        [["Header 1", "Header 2"], ["Cell A", "Cell B"]],
        list(odp.iter_tables())[0].rows,
    )
    # Annotation on slide 2
    comments = _annotations(odp.units[1], "comment")
    tc.assertEqual(1, len(comments))
    tc.assertEqual("User", comments[0].author)
    tc.assertEqual("2025-12-28T12:00:00", comments[0].properties["odp.date"])
    tc.assertEqual(
        "This is a comment by User on the presentation content.", comments[0].text
    )
    tc.assertEqual(
        [
            "Speaker notes for Slide 2: Explain the table data and highlight key features."
        ],
        [annotation.text for annotation in _annotations(odp.units[1], "note")],
    )

    # Slide 3
    tc.assertEqual(3, odp.units[2].number)
    tc.assertEqual("Slide3", odp.units[2].properties["odp.name"])
    tc.assertEqual("Thank You!", odp.units[2].title)
    body_text = typing.cast(list[str], odp.units[2].properties["odp.body_text"])
    tc.assertIn("Questions? Contact: user@example.com", body_text)
    tc.assertEqual(
        ["Speaker notes for Slide 3: Thank the audience and open for Q&A."],
        [annotation.text for annotation in _annotations(odp.units[2], "note")],
    )

    # Iterator yields 3 items (one per slide)
    tc.assertEqual(3, len(list(odp.units)))

    # Full text (default - no annotations, no notes)
    full_text = odp.full_text
    tc.assertIn("Hello World Presentation", full_text)
    tc.assertIn("Content Slide", full_text)
    tc.assertIn("Thank You!", full_text)

    tc.assertEqual(0, len(list(odp.iter_images())))


def test_open_office__presentation_image_interface() -> None:
    """Verify ODP image content through the canonical image model."""
    path = "sharepoint2text/tests/resources/open_office/presentation_odp/image_extraction.odp"
    odp: ExtractedDocument = next(
        read_odp(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(1, len(odp.units[0].images))
    tc.assertEqual(1, len(list(odp.iter_images())))
    tc.assertEqual(35712, len((list(odp.iter_images())[0].data or b"")))
    tc.assertEqual(0, len(list(odp.iter_tables())))
    tc.assertEqual(
        None,
        odp.units[0].images[0].caption,
    )
    tc.assertEqual(
        "Screenshot test image\nA test image from the Internet",
        odp.units[0].images[0].description,
    )
    _assert_image(
        list(odp.iter_images())[0],
        number=1,
        unit_number=1,
        media_type="image/png",
        width=924,
        height=163,
        format_name="odp",
    )

    #########
    # Units #
    #########
    tc.assertEqual(1, len(list(odp.units)))
    units = list(odp.units)
    _assert_image(
        units[0].images[0],
        number=1,
        unit_number=1,
        media_type="image/png",
        width=924,
        height=163,
        format_name="odp",
    )
    tc.assertEqual(35712, len(units[0].images[0].data or b""))


def test_open_office__presentation_image_interface__no_image_flag() -> None:
    """Verify that excluding images leaves canonical ODP image collections empty."""
    path = "sharepoint2text/tests/resources/open_office/presentation_odp/image_extraction.odp"
    odp: ExtractedDocument = next(
        read_odp(
            file_like=read_file_to_file_like(path=path), path=path, ignore_images=True
        )
    )
    tc.assertEqual(0, len(odp.units[0].images))


def test_read_odt_units() -> None:
    """Verify slide titles, text, and numbering."""
    path = "sharepoint2text/tests/resources/open_office/presentation_odp/slide_headlines.odp"
    odt: ExtractedDocument = next(read_odp(read_file_to_file_like(path=path)))

    units = list(odt.units)
    tc.assertEqual(2, len(units))
    tc.assertEqual("My Slide Title", units[0].title)
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("", units[0].text)
    tc.assertEqual("Another Slide", units[1].title)
    tc.assertEqual("Good day!", units[1].text)
    tc.assertEqual(2, units[1].number)
