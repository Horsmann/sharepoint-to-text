"""Verify legacy RTF extraction."""

import typing
from unittest import TestCase

from sharepoint2text.parsing.extractors.ms_legacy.rtf_extractor import read_rtf
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_read_rtf() -> None:
    """Verify extraction of the United Nations RTF document."""
    path = "sharepoint2text/tests/resources/legacy_ms/2025.144.un.rtf"
    rtf_gen: typing.Generator[ExtractedDocument] = read_rtf(
        file_like=read_file_to_file_like(path=path)
    )

    rtfs = list(rtf_gen)
    tc.assertEqual(1, len(rtfs))

    rtf = rtfs[0]
    full_text = rtf.full_text
    tc.assertEqual("c1\nSouth Australia", full_text[:18])
    tc.assertEqual("\non 18 December 2025\nNo 144 of 2025", full_text[-35:])

    tc.assertEqual(0, len(list(rtf.iter_images())))
    tc.assertEqual(0, len(list(rtf.iter_tables())))

    units = list(rtf.units)
    tc.assertEqual(1, len(units))
    tc.assertEqual("c1\n\nSouth Australia", units[0].text[:19])
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("page", units[0].kind)


def test_read_rtf_tables_1() -> None:
    """Verify tables in the German agenda document."""
    path = "sharepoint2text/tests/resources/legacy_ms/CULT-OJ-2024-10-03-1_DE.rtf"
    rtf_gen: typing.Generator[ExtractedDocument] = read_rtf(
        file_like=read_file_to_file_like(path=path), path=path
    )

    rtfs = list(rtf_gen)
    tc.assertEqual(1, len(rtfs))
    tc.assertEqual("Europäisches Parlament\n2024-2029", rtfs[0].full_text[:32])
    tables = list(rtfs[0].iter_tables())
    tc.assertEqual(2, len(tables))

    tc.assertEqual((2, 2), tables[0].dimensions)
    tc.assertEqual((4, 4), tables[1].dimensions)

    tc.assertListEqual(
        [["Europäisches Parlament\n2024-2029", ""], ["", ""]],
        list(rtfs[0].units)[0].tables[0].rows,
    )
    tc.assertListEqual(
        [
            ["Verfasserin der Stellungnahme:", "", "", ""],
            ["", "Nela Riehl (Verts/ALE)", "", ""],
            ["Federführend:", "", "", ""],
            [
                "",
                "BUDG",
                "Victor Negrescu (S&D)\nNiclas Herbst (PPE)",
                "DT\xa0–\xa0PE763.050v01-00",
            ],
        ],
        list(rtfs[0].units)[0].tables[1].rows,
    )


def test_read_rtf_tables_2() -> None:
    """Verify the table count in the transport document."""
    path = "sharepoint2text/tests/resources/legacy_ms/02_dept_transport.rtf"
    rtf_gen: typing.Generator[ExtractedDocument] = read_rtf(
        file_like=read_file_to_file_like(path=path)
    )

    rtfs = list(rtf_gen)
    tc.assertEqual(1, len(rtfs))

    tables = list(rtfs[0].iter_tables())
    tc.assertEqual(23, len(tables))
