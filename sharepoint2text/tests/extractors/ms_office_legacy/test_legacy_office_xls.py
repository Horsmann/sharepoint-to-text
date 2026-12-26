"""Verify legacy XLS extraction."""

import struct
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch

import sharepoint2text as sp
from sharepoint2text import read_file
from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.ms_legacy import xls_extractor
from sharepoint2text.parsing.extractors.ms_legacy.xls_extractor import read_xls
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None

RESOURCES = Path(__file__).parents[2] / "resources"


def test_read_xls_1() -> None:
    """Verify worksheet contents and metadata in a multi-sheet workbook."""
    path = "sharepoint2text/tests/resources/legacy_ms/pb_2011_1_gen_web.xls"

    xls: ExtractedDocument = next(read_xls(file_like=read_file_to_file_like(path=path)))

    tc.assertEqual(13, len(xls.units))
    tc.assertEqual("2007-09-19T14:21:02", xls.metadata.created)
    tc.assertEqual("2011-06-01T13:54:08", xls.metadata.modified)
    tc.assertEqual("European Commission", xls.metadata.properties["xls.company"])

    # iterator
    tc.assertEqual(0, len(list(xls.iter_images())))
    tc.assertEqual(13, len(list(xls.iter_tables())))

    xls_it = iter(xls.units)
    # test first page
    s1 = next(xls_it).text
    expected = (
        "EUROPEAN UNION\n"
        "                             European Commission\n"
        "  Directorate-General for Mobility and Transport\n"
    )
    tc.assertEqual(expected, s1[:113])

    # test second page
    s2 = next(xls_it).text
    tc.assertIn(
        "The content of this pocketbook is based on a range of sources including Eurostat",
        s2,
    )

    # all text
    tc.assertIsNotNone(xls.full_text)

    #########
    # Units #
    #########
    units = list(xls.units)
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("sheet", units[0].kind)
    tc.assertEqual("Title", units[0].title)


def test_read_xls_2() -> None:
    """Verify rows and columns in a minimal workbook."""
    path = "sharepoint2text/tests/resources/legacy_ms/mwe.xls"
    xls: ExtractedDocument = next(read_xls(file_like=read_file_to_file_like(path=path)))
    tc.assertEqual(
        "colA  colB\n   1     2",
        xls.full_text,
    )

    tc.assertEqual(0, len(list(xls.iter_images())))
    tc.assertEqual(1, len(list(xls.iter_tables())))
    tc.assertEqual((2, 2), list(xls.iter_tables())[0].dimensions)

    #########
    # Units #
    #########
    tc.assertEqual(1, len(list(xls.units)))
    units = list(xls.units)
    tc.assertListEqual([["colA", "colB"], [1, 2]], units[0].tables[0].rows)
    tc.assertEqual((2, 2), units[0].tables[0].dimensions)


def test_read_xls_3_images() -> None:
    """Verify embedded workbook images."""
    path = "sharepoint2text/tests/resources/legacy_ms/xls_with_images.xls"
    xls: ExtractedDocument = next(read_xls(file_like=read_file_to_file_like(path=path)))

    images = list(xls.iter_images())
    tc.assertEqual(1, len(images))
    tc.assertEqual(1, len(list(xls.iter_images())))
    tc.assertEqual(1, images[0].number)
    tc.assertEqual(183928, images[0].properties["xls.size_bytes"])
    tc.assertEqual("image/jpeg", images[0].media_type)
    tc.assertEqual(800, images[0].width)
    tc.assertEqual(450, images[0].height)

    #########
    # Units #
    #########
    tc.assertEqual(3, len(list(xls.units)))
    units = list(xls.units)
    tc.assertEqual(183928, len(units[0].images[0].data))
    tc.assertEqual(1, units[0].images[0].number)
    tc.assertEqual("image/jpeg", units[0].images[0].media_type)
    tc.assertEqual(800, units[0].images[0].width)
    tc.assertEqual(450, units[0].images[0].height)


def test_password_protected__xls() -> None:
    """Verify that encrypted XLS input raises the encryption error."""
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/xls-password-protected-pw123.xls"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_xls(file_like=read_file_to_file_like(path=path), path=path))


def test_legacy_excel_comment_only_sheet() -> None:
    """Read a BIFF4 worksheet with a single NOTE record and no cell values."""
    data = (
        bytes.fromhex("0904 0600 0000 1000 0000 1c00 0b00 0200 1b00 0500")
        + b"Check"
        + bytes.fromhex("0a00 0000")
    )
    (doc,) = sp.read_bytes(
        data, extension="xls", options=sp.ExtractionOptions(extract_annotations=True)
    )
    tc.assertEqual(
        [sp.Annotation("comment", "Check", None, "AB3")], list(doc.iter_annotations())
    )
    tc.assertEqual("[Comment: AB3: Check]", doc.full_text)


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
