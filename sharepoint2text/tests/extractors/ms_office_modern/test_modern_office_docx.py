"""Verify DOCX and DOCM extraction."""

import typing
from io import BytesIO
from unittest import TestCase
from zipfile import ZipFile

from sharepoint2text.parsing.exceptions import ExtractionFileEncryptedError
from sharepoint2text.parsing.extractors.ms_modern.docx_extractor import read_docx
from sharepoint2text.parsing.extractors.ms_modern.ooxml_namespaces import W_NS
from sharepoint2text.parsing.models import (
    ExtractedDocument,
    TableOfContents,
    TocEntry,
    document_from_dict,
    document_to_dict,
    render_markdown,
)
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

tc = TestCase()
tc.maxDiff = None


def test_read_docx_1() -> None:
    # An actual document from the web - this is likely created on a Windows client
    """Verify extraction of the skills framework document."""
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
    """Verify comments, tables, and footnotes in the converted document."""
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
    """Verify that the image flag controls Word image extraction."""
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
    """Verify images extracted from the thesis template."""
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
    """Verify content units in a document with headings."""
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
    """Verify the unit structure of a Word document."""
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
    """Verify that encrypted DOCX input raises the encryption error."""
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/docx-password-protected-pw123.docx"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_docx(file_like=read_file_to_file_like(path=path), path=path))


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
