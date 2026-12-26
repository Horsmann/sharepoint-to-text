"""Verify ODF extraction."""

from unittest import TestCase

from sharepoint2text.parsing.extractors.open_office.odf_extractor import read_odf
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_read_open_office__formular_aoo() -> None:
    """Verify the expression in an Apache OpenOffice formula."""
    path = "sharepoint2text/tests/resources/open_office/apache_oo/aoo_formular.odf"
    odf: ExtractedDocument = next(
        read_odf(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("4 + 5 * 8 div 7", odf.full_text)


def test_read_open_office__formula_odf() -> None:
    """Verify extraction of a fractional expression."""
    path = "sharepoint2text/tests/resources/open_office/formular.odf"
    odf: ExtractedDocument = next(
        read_odf(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual("4/7", odf.full_text)
