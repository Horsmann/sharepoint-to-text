"""Verify legacy PPT extraction."""

from unittest import TestCase

from sharepoint2text.parsing.extractors.ms_legacy.ppt_extractor import read_ppt
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_read_ppt() -> None:
    """Verify extraction of the European Union presentation."""
    path = "sharepoint2text/tests/resources/legacy_ms/eurouni2.ppt"
    ppt: ExtractedDocument = next(read_ppt(read_file_to_file_like(path=path)))

    tc.assertEqual(48, len(ppt.units))
    tc.assertEqual(48, len(ppt.units))
    # test first slide
    slide_1 = ppt.units[0]
    tc.assertEqual("European Union", slide_1.title)
    tc.assertEqual(1, slide_1.number)
    tc.assertEqual("Institutions and functions", slide_1.text)
    tc.assertListEqual([], slide_1.annotations)

    # test iterator
    tc.assertEqual(48, len(list(ppt.units)))
    tc.assertEqual(6, len(list(ppt.iter_images())))
    tc.assertEqual(0, len(list(ppt.iter_tables())))

    # test full text
    tc.assertEqual("European Union", ppt.full_text[:14])


def test_read_ppt__presentation_with_notes() -> None:
    """Verify extraction of a slide with speaker notes."""
    path = "sharepoint2text/tests/resources/legacy_ms/slide_with_notes.ppt"
    ppt: ExtractedDocument = next(
        read_ppt(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertListEqual(
        ["This is an example text in the notes section"],
        [annotation.text for annotation in ppt.units[0].annotations],
    )


def test_read_ppt__image_extraction() -> None:
    """Test image extraction from legacy PPT files."""
    path = "sharepoint2text/tests/resources/legacy_ms/ppt_with_images.ppt"
    ppt: ExtractedDocument = next(read_ppt(read_file_to_file_like(path=path)))

    tc.assertEqual("", ppt.full_text)

    # Basic structure
    tc.assertEqual(2, len(ppt.units))
    tc.assertEqual(2, len(ppt.units))

    # Image extraction
    images = list(ppt.iter_images())
    tc.assertEqual(2, len(images))

    # First image (PNG)
    img1 = images[0]
    tc.assertEqual("image/png", img1.media_type)
    tc.assertEqual(1, img1.number)
    tc.assertEqual(1, img1.properties["ppt.slide_number"])
    tc.assertEqual(1718, img1.width)
    tc.assertEqual(348, img1.height)
    tc.assertEqual(83623, img1.properties["ppt.size_bytes"])

    # Verify PNG data starts with correct signature
    tc.assertEqual(b"\x89PNG\r\n\x1a\n", (img1.data or b"")[:8])

    # Second image (JPEG)
    img2 = images[1]
    tc.assertEqual("image/jpeg", img2.media_type)
    tc.assertEqual(2, img2.number)
    tc.assertEqual(2, img2.properties["ppt.slide_number"])
    tc.assertEqual(800, img2.width)
    tc.assertEqual(450, img2.height)
    tc.assertEqual(183928, img2.properties["ppt.size_bytes"])

    # Verify JPEG data starts with correct signature
    tc.assertEqual(b"\xff\xd8\xff", (img2.data or b"")[:3])

    tc.assertEqual(1, img1.number)
    tc.assertEqual("image/png", img1.media_type)
    tc.assertEqual(1718, img1.width)
    tc.assertEqual(348, img1.height)

    #########
    # Units #
    #########
    units = list(ppt.units)
    tc.assertEqual(2, len(units))
    tc.assertEqual("", units[0].text)
    tc.assertEqual(1, len(units[0].images))
    tc.assertEqual(1, len(units[1].images))


def test_read_ppt__image_flag() -> None:
    """Test legacy .ppt image extraction can be disabled with ignore_images."""
    path = "sharepoint2text/tests/resources/legacy_ms/ppt_with_images.ppt"

    result_with_images: ExtractedDocument = next(
        read_ppt(
            file_like=read_file_to_file_like(path=path),
            path=path,
            ignore_images=False,
        ),
    )
    tc.assertEqual(2, len(list(result_with_images.iter_images())))
    tc.assertEqual(2, sum(len(slide.images) for slide in result_with_images.units))

    result_without_images: ExtractedDocument = next(
        read_ppt(
            file_like=read_file_to_file_like(path=path),
            path=path,
            ignore_images=True,
        ),
    )
    tc.assertEqual(0, len(list(result_without_images.iter_images())))
    tc.assertEqual(0, sum(len(slide.images) for slide in result_without_images.units))


def test_read_ppt_units() -> None:
    """Verify slide units in a presentation with headlines."""
    path = "sharepoint2text/tests/resources/legacy_ms/slide_headlines.ppt"
    pptx: ExtractedDocument = next(read_ppt(read_file_to_file_like(path=path)))

    units = list(pptx.units)
    tc.assertEqual(2, len(units))
    tc.assertEqual("My Slide Title", units[0].title)
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("", units[0].text)
    tc.assertEqual("Another Slide", units[1].title)
    tc.assertEqual("Good day!", units[1].text)
    tc.assertEqual(2, units[1].number)
