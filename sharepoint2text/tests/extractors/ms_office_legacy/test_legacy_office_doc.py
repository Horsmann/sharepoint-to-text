"""Verify legacy DOC extraction."""

from unittest import TestCase

from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.ms_legacy.doc_extractor import read_doc
from sharepoint2text.parsing.models import ExtractedDocument
from sharepoint2text.tests.extractors.utils import (
    normalize_text,
    read_file_to_file_like,
)

tc = TestCase()
tc.maxDiff = None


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
    """Verify an embedded Word image."""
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
    """Verify extraction of multiple Word images."""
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
    """Verify text and filename for a document with a misleading extension."""
    path = "sharepoint2text/tests/resources/legacy_ms/ECE-TRANS-2021-24e.DOC"
    doc: ExtractedDocument = next(
        read_doc(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertIsInstance(doc, ExtractedDocument)
    tc.assertTrue(doc.full_text.startswith("United Nations\nECE/TRANS/2021/24"))
    tc.assertEqual("ECE-TRANS-2021-24e.DOC", doc.source.filename)


def test_read_doc__heading_units() -> None:
    """Verify content units created from Word headings."""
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
    """Verify the structure of Word content units."""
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


def test_password_protected__doc() -> None:
    """Verify that encrypted DOC input raises the encryption error."""
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/doc-password-protected-pw123.doc"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_doc(file_like=read_file_to_file_like(path=path), path=path))
