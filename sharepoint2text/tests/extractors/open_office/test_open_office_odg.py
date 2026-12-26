"""Verify ODG extraction."""

from unittest import TestCase

from sharepoint2text.parsing.extractors.open_office.odg_extractor import read_odg
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_read_open_office__drawing_aoo() -> None:
    """Verify text from shapes in an Apache OpenOffice drawing."""
    path = "sharepoint2text/tests/resources/open_office/apache_oo/aoo_drawing.odg"
    odg: ExtractedDocument = next(
        read_odg(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("A text shape\nOne more...", odg.full_text)


def test_read_open_office__drawing_odg() -> None:
    """Verify drawing text, images, and unit count."""
    path = "sharepoint2text/tests/resources/open_office/drawing.odg"
    odg: ExtractedDocument = next(
        read_odg(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("Hello there!", odg.full_text)
    tc.assertEqual(1, len(list(odg.iter_images())))
    tc.assertEqual(1, len(list(odg.units)))
