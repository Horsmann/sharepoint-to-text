import logging
import struct
import typing
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch

import sharepoint2text as sp
from sharepoint2text import read_file
from sharepoint2text.parsing.exceptions import (
    ExtractionFileEncryptedError,
)
from sharepoint2text.parsing.extractors.ms_legacy import xls_extractor
from sharepoint2text.parsing.extractors.ms_legacy.doc_extractor import read_doc
from sharepoint2text.parsing.extractors.ms_legacy.ppt_extractor import read_ppt
from sharepoint2text.parsing.extractors.ms_legacy.rtf_extractor import read_rtf
from sharepoint2text.parsing.extractors.ms_legacy.xls_extractor import read_xls
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import (
    normalize_text,
    read_file_to_file_like,
)

logger = logging.getLogger(__name__)

tc = TestCase()
tc.maxDiff = None

RESOURCES = Path(__file__).parents[1] / "resources"


####################
# Legacy Microsoft #
####################


def test_read_xls_1() -> None:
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


def test_read_ppt() -> None:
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


def test_read_doc() -> None:
    """Verify the complete speech, its paragraph spacing and document metadata."""
    path = "sharepoint2text/tests/resources/legacy_ms/Speech_Prime_Minister_of_The_Netherlands_EN.doc"
    doc: ExtractedDocument = next(read_doc(file_like=read_file_to_file_like(path=path)))

    # Preserve the spaces before paragraph breaks in the original speech.
    expected_paragraphs = [
        normalize_text(
            """
            Welcome by the Prime Minister of the Kingdom of the Netherlands,
            Dr Jan Peter Balkenende, at the Inaugural Session of the
            International Criminal Court, The Hague, 11 March 2003
            """
        )
        + " ",
        "(Check against delivery)",
        normalize_text(
            """
            Your Royal Highnesses, Secretary-General, Your Excellencies,
            ladies and gentlemen,
            """
        ),
        normalize_text(
            """
            A very warm welcome to The Hague, the heart of Dutch democracy.
            The Netherlands is proud to be your host.
            """
        )
        + " ",
        normalize_text(
            """
            And a special welcome to today’s eighteen most important people, who will
            shortly be sworn in as the first judges at the International Criminal Court.
            My sincere congratulations on your election.
            """
        ),
        normalize_text(
            """
            Four hundred and twenty years ago, the great legal thinker Hugo Grotius was
            born in Delft, less than ten kilometres from this spot. He was active in
            Dutch and European politics.
            """
        )
        + " ",
        normalize_text(
            """
            Fate did not smile on him. He fell victim to internal political conflicts,
            and was imprisoned in Loevestein castle. But he escaped by hiding in a chest
            of books. Dutch schoolchildren still love that story.
            """
        ),
        normalize_text(
            """
            Grotius fled to France, where he wrote the book that was to make him famous
            and which was translated into many languages: On the Law of War and Peace.
            """
        )
        + " ",
        normalize_text(
            """
            In it Grotius sets out his ideal: a system of international law, with clear
            agreements and procedures for countries to comply with. He believed that a
            system of this kind was necessary for international justice and stability.
            """
        ),
        normalize_text(
            """
            Today, ladies and gentlemen, nearly four centuries later, we move a step
            closer to that ideal. The International Criminal Court adds a crucial new
            element to the international legal system.
            """
        )
        + " ",
        normalize_text(
            """
            It makes it possible to prosecute the most serious crimes
            (genocide, crimes against humanity and war crimes) if they are not
            prosecuted at national level.
            """
        ),
        normalize_text(
            """
            So today, the eleventh of March two thousand and three, is a historic day.
            Today the international community shows that it is still committed to
            justice, despite the many bloody conflicts and treaty violations we have
            seen since the Second World War.
            """
        ),
        normalize_text(
            """
            Suspicion and pessimism often dominate international politics.
            But today we are showing the world that there are also grounds for
            joy, optimism and hope.
            """
        ),
        normalize_text(
            """
            Of course, there is still a long way to go. We know that some countries are
            reluctant to sign up. The International Criminal Court is like a young swan.
            It needs time to grow bigger and stronger, then it can spread its wings and
            everyone will see it fly. Our work is not yet done. But with all of our help
            the ICC will succeed.
            """
        ),
        normalize_text(
            """
            Many people have been looking forward to this day. Many people have worked
            hard to bring it about. In particular, President Arthur Robinson of Trinidad
            and Tobago, who put the ICC onto the United Nations’ agenda in the late
            nineteen-eighties. And the UN Secretary-General, Kofi Annan, who did so much
            to speed up its establishment.
            """
        ),
        normalize_text(
            """
            I would also mention the judges and staff of other international courts,
            especially the Yugoslavia and Rwanda tribunals. Their experience has been
            and will be most valuable to the ICC.
            """
        ),
        normalize_text(
            """
            And finally I would mention the non-governmental organisations that have
            given their backing. Without your enthusiasm and support, it would all have
            taken far longer.
            """
        ),
        normalize_text(
            """
            The Netherlands, and The Hague in particular, is honoured to be the ICC’s
            host. Since the first international peace conference was held here, over a
            century ago, The Hague has developed into the judicial capital of the world.
            We are proud of that.
            """
        ),
        "But today, all of us can be proud.",
        normalize_text(
            """
            Hugo Grotius’s last words were:
            “I have attempted much but achieved nothing”.
            """
        )
        + " ",
        normalize_text(
            """
            Today we can say we have achieved something Grotius could only dream of: an
            international criminal court as part of an international legal order. And
            that takes us a big step closer to international justice.
            """
        ),
        normalize_text(
            """
            It now gives me great pleasure to give the floor to the President of the
            Assembly of States Parties, His Royal Highness
            Prince Zeid Ra’ad Zeid al-Hussein.
            """
        ),
        "Thank you.",
    ]
    tc.assertEqual("\n\n".join(expected_paragraphs), doc.units[0].text)

    # Metadata
    expected_title = normalize_text(
        """
        Short dinner speech by the Prime Minister of the Kingdom of the Netherlands,
        Dr Jan Peter Balkenende
        """
    )
    tc.assertEqual(expected_title, doc.metadata.title)
    tc.assertEqual("Toby Screech", doc.metadata.author)
    tc.assertListEqual([], doc.metadata.keywords)
    tc.assertEqual(580, doc.metadata.properties["doc.num_words"])
    tc.assertEqual("2003-03-13T09:03:00", doc.metadata.created)
    tc.assertEqual("2003-03-13T09:03:00", doc.metadata.modified)

    # test iterator
    tc.assertEqual(1, len(list(doc.units)))
    tc.assertEqual(0, len(list(doc.iter_images())))
    tc.assertEqual(0, len(list(doc.iter_tables())))

    expected_prefix = f"{expected_title}\nWelcome by the Prime Minister of the Kingdom"
    tc.assertEqual(expected_prefix, doc.full_text[: len(expected_prefix)])


def test_read_doc__image_extraction_1() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/legacy_doc_image.doc"

    doc: ExtractedDocument = next(read_doc(file_like=read_file_to_file_like(path=path)))

    images = list(doc.iter_images())
    tc.assertEqual(1, len(images))
    tc.assertEqual(0, len(list(doc.iter_tables())))

    tc.assertEqual("image/bmp", images[0].media_type)
    tc.assertEqual("Illustration 1: A GitHub screenshot", images[0].caption)
    tc.assertEqual(1304, images[0].width)
    tc.assertEqual(660, images[0].height)
    tc.assertEqual(1, images[0].number)
    tc.assertEqual(1, images[0].properties["doc.unit_number"])

    units = list(doc.units)
    tc.assertEqual(1, len(units))
    tc.assertEqual(1, len(units[0].images))
    tc.assertEqual(1, units[0].images[0].number)
    tc.assertEqual("image/bmp", units[0].images[0].media_type)
    tc.assertEqual(1304, units[0].images[0].width)
    tc.assertEqual(660, units[0].images[0].height)


def test_read_doc__image_extraction_2() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/legacy_doc_multi_image.doc"
    doc: ExtractedDocument = next(read_doc(file_like=read_file_to_file_like(path=path)))
    images = list(doc.iter_images())
    tc.assertEqual(2, len(images))
    tc.assertEqual(0, len(list(doc.iter_tables())))

    # image 1
    tc.assertEqual("image/bmp", images[0].media_type)
    tc.assertEqual("Drawing 1: Second image", images[0].caption)
    tc.assertEqual(1038, images[0].width)
    tc.assertEqual(144, images[0].height)

    # image 2
    tc.assertEqual("image/bmp", images[1].media_type)
    tc.assertIsNone(images[1].caption)
    tc.assertEqual(1716, images[1].width)
    tc.assertEqual(336, images[1].height)


def test_read_doc__incorrectly_suffixed_file() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/ECE-TRANS-2021-24e.DOC"
    doc: ExtractedDocument = next(
        read_doc(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertIsInstance(doc, ExtractedDocument)
    tc.assertTrue(doc.full_text.startswith("United Nations\nECE/TRANS/2021/24"))
    tc.assertEqual("ECE-TRANS-2021-24e.DOC", doc.source.filename)


def test_read_doc__heading_units() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/headings.doc"
    doc: ExtractedDocument = next(
        read_doc(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual(1, len(list(doc.iter_tables())))
    tc.assertEqual(1, len(list(doc.iter_images())))

    # unit extraction
    units = list(doc.units)
    tc.assertEqual(5, len(units))

    # 1
    tc.assertListEqual(["Intro"], units[0].heading_path)
    tc.assertEqual("This is the intro text.", units[0].text)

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
    tc.assertEqual(62421, len(list(units[3].images)[0].data))
    image = units[3].images[0]
    tc.assertEqual(1, image.number)
    tc.assertEqual("image/png", image.media_type)
    tc.assertEqual(948, image.width)
    tc.assertEqual(400, image.height)
    tc.assertEqual(4, image.properties["doc.unit_number"])

    # 5
    tc.assertListEqual(["Chapter 2", "Subsection in Chapter 2"], units[4].heading_path)
    tc.assertEqual("This is a subsection in chapter 2", units[4].text)


def test_read_doc__unit_structure() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/word_structure.doc"
    doc: ExtractedDocument = next(read_doc(file_like=read_file_to_file_like(path=path)))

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


def test_read_ppt_units() -> None:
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


def test_read_rtf() -> None:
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
    path = "sharepoint2text/tests/resources/legacy_ms/02_dept_transport.rtf"
    rtf_gen: typing.Generator[ExtractedDocument] = read_rtf(
        file_like=read_file_to_file_like(path=path)
    )

    rtfs = list(rtf_gen)
    tc.assertEqual(1, len(rtfs))

    tables = list(rtfs[0].iter_tables())
    tc.assertEqual(23, len(tables))


def test_password_protected__xls() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/xls-password-protected-pw123.xls"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_xls(file_like=read_file_to_file_like(path=path), path=path))


def test_password_protected__doc() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/doc-password-protected-pw123.doc"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_doc(file_like=read_file_to_file_like(path=path), path=path))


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
