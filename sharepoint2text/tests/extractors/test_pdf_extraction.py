import logging
from io import BytesIO
from unittest import TestCase
from unittest.mock import patch

from pypdf import PageObject, PdfReader, PdfWriter
from pypdf.generic import (
    ContentStream,
    DecodedStreamObject,
    DictionaryObject,
    NameObject,
    NumberObject,
)

from sharepoint2text.parsing.exceptions import (
    ExtractionFileEncryptedError,
)
from sharepoint2text.parsing.extractors.pdf.pdf_extractor import read_pdf
from sharepoint2text.parsing.extractors.pdf.pdf_toc import extract_tables_of_contents
from sharepoint2text.parsing.models import (
    ContentUnit,
    ExtractedDocument,
    document_from_dict,
    document_to_dict,
)
from sharepoint2text.tests.extractors.utils import read_file_to_file_like

logger = logging.getLogger(__name__)

tc = TestCase()
tc.maxDiff = None


def test_pdf__1() -> None:
    path = "sharepoint2text/tests/resources/pdf/sample.pdf"
    pdf: ExtractedDocument = next(read_pdf(file_like=read_file_to_file_like(path=path)))

    tc.assertEqual(2, pdf.metadata.properties["pdf.total_pages"])
    tc.assertEqual(2, len(pdf.units))

    # Metadata extraction
    tc.assertEqual("Ohne Titel", pdf.metadata.title)
    tc.assertEqual("Toobee", pdf.metadata.author)
    tc.assertEqual("2025-12-24T12:04:03+00:00", pdf.metadata.created)
    tc.assertEqual("2025-12-24T12:04:03+00:00", pdf.metadata.modified)
    tc.assertEqual("Pages", pdf.metadata.properties["pdf.creator"])
    tc.assertIn("Quartz PDFContext", pdf.metadata.properties["pdf.producer"])

    # Text page 1
    expected = (
        "This is a test sentence" + "\n"
        "This is a table" + "\n"
        "C1 C2" + "\n"
        "R1 V1" + "\n"
        "R2 V2"
    )
    page_1_text = pdf.units[0].text
    tc.assertEqual(
        expected.strip().replace("\n", " "), page_1_text.strip().replace("\n", " ")
    )

    # Text page 2
    expected = "This is page 2" "\n" "An image of the Google landing page"
    page_2_text = pdf.units[1].text
    tc.assertEqual(
        expected.strip().replace("\n", " "), page_2_text.strip().replace("\n", " ")
    )

    # Image data
    tc.assertEqual(0, len(pdf.units[0].images))
    tc.assertEqual(1, len(pdf.units[1].images))

    # test iterator
    tc.assertEqual(2, len(list(pdf.units)))
    tc.assertEqual(1, len(list(pdf.iter_images())))
    image = list(pdf.iter_images())[0]
    tc.assertEqual(1, image.number)
    tc.assertEqual("image/png", image.media_type)
    tc.assertEqual(910, image.width)
    tc.assertEqual(344, image.height)
    tc.assertEqual(2, image.properties["pdf.unit_number"])

    # test full text
    tc.assertEqual("This is a test sentence", pdf.full_text[:23])

    # units
    units = list(pdf.units)
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("page", units[0].kind)


def test_pdf__2() -> None:
    path = "sharepoint2text/tests/resources/pdf/multi_image.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual(1, len(pdf.units))
    tc.assertEqual(2, len(pdf.units[0].images))

    images = pdf.units[0].images
    img_1 = images[0]
    tc.assertEqual(1, img_1.number)
    tc.assertEqual("image/png", img_1.media_type)
    tc.assertEqual(1030, img_1.width)
    tc.assertEqual(454, img_1.height)
    tc.assertEqual(1, img_1.properties["pdf.unit_number"])
    tc.assertEqual("The OpenDocument table", img_1.caption)

    img_2 = images[1]
    tc.assertEqual(2, img_2.number)
    tc.assertEqual("image/png", img_2.media_type)
    tc.assertEqual(1172, img_2.width)
    tc.assertEqual(430, img_2.height)
    tc.assertEqual(1, img_2.properties["pdf.unit_number"])
    tc.assertEqual("The modern office table", img_2.caption)

    tc.assertEqual(1, pdf.metadata.properties["pdf.total_pages"])
    tc.assertEqual("multi_image.pdf", pdf.source.filename)
    tc.assertEqual(".pdf", pdf.source.extension)

    tc.assertEqual(0, len(list(pdf.iter_tables())))

    # units
    units = list(pdf.units)
    tc.assertEqual(2, len(units[0].images))
    tc.assertEqual(1, units[0].number)
    tc.assertEqual("page", units[0].kind)


def test_pdf__3() -> None:
    path = (
        "sharepoint2text/tests/resources/pdf/vendor-creation-form-english-version.pdf"
    )
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )

    full_text = pdf.full_text
    tc.assertTrue(len(full_text) > 0)
    tc.assertIn("Supplier Registration Form", full_text)

    # Metadata extraction - this PDF has creator/producer but no title/author
    tc.assertIsNone(pdf.metadata.title)
    tc.assertIsNone(pdf.metadata.author)
    tc.assertEqual("2022-03-29T17:00:27-03:00", pdf.metadata.created)
    tc.assertEqual("2025-06-23T15:58:35+02:00", pdf.metadata.modified)
    tc.assertEqual(
        "Microsoft® Word for Microsoft 365", pdf.metadata.properties["pdf.creator"]
    )
    tc.assertEqual(
        "Microsoft® Word for Microsoft 365", pdf.metadata.properties["pdf.producer"]
    )


def test_password_protected__pdf() -> None:
    path = "sharepoint2text/tests/resources/legacy_ms/password_protected/pdf-password-protected-pw123.pdf"
    with tc.assertRaises(ExtractionFileEncryptedError):
        list(read_pdf(file_like=read_file_to_file_like(path=path), path=path))


def test_pdf__3_table_of_contents() -> None:
    """Verify the report's contents, nested headings and section text."""
    path = "sharepoint2text/tests/resources/pdf/Gemeinsamer_Bericht_ADS_4.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )

    tc.assertEqual(1, len(pdf.tables_of_contents))
    toc = pdf.tables_of_contents[0]

    #
    tc.assertEqual("Abkürzungsverzeichnis", toc[0].name)
    tc.assertEqual("9", toc[0].start_page)
    #
    tc.assertEqual("Vorbemerkung", toc[1].name)
    tc.assertEqual("13", toc[1].start_page)
    tc.assertEqual(
        "Vorbemerkung\n"
        "Gesetzliche Grundlage für den hier vorgelegten Bericht für die 19. Legislaturperiode ist § 27 Abs. 4 Allge-\n"
        "meines Gleichbehandlungsgesetz (AGG).\n"
        "Danach legen die Antidiskriminierungsstelle des Bundes (ADS), vertreten durch deren kommissarische \n"
        "Leitung Herrn Bernhard Franke, und die in ihrem Zuständigkeitsbereich betroffenen Beauftragten des \n"
        "Deutschen Bundestages und der Bundesregierung gemeinsam dem Deutschen Bundestag alle vier Jahre \n"
        "Berichte über Benachteiligungen aus den in § 1 AGG genannten Gründen vor und geben Empfehlungen \n"
        "zur Beseitigung und Vermeidung dieser Benachteiligungen.\n"
        "Die in § 1 AGG genannten Gründe sind die „Rasse“, die ethnische Herkunft, das Geschlecht, die Religion \n"
        "oder Weltanschauung, eine Behinderung, das Alter und die sexuelle Identität.\n"
        "Bei den in §  27 Abs.  4 AGG genannten Beauftragten handelt es sich um den Beauftragten der Bundes-\n"
        "regierung für die Belange von Menschen mit Behinderungen, Herrn Jürgen Dusel, die Beauftragte der \n"
        "Bundesregierung für Migration, Flüchtlinge und Integration, Staatsministerin Annette Widmann-Mauz, \n"
        "die Wehrbeauftragte des Deutschen Bundestages, Frau Dr. Eva Högl, den Beauftragten der Bundesregie-\n"
        "rung für Aussiedlerfragen und nationale Minderheiten, Herrn Prof. Dr. Bernd Fabritius, sowie den Beauf-\n"
        "tragten der Bundesregierung für jüdisches Leben in Deutschland und den Kampf gegen Antisemitismus, \n"
        "Herrn Dr. Felix Klein.\n"
        "Neben den inhaltlichen Berichten gemäß § 27 Abs. 4 AGG, informiert die Antidiskriminierungsstelle des \n"
        "Bundes in regelmäßigen Abständen sowohl über ihre Arbeit als auch über anonymisierte Benach-\n"
        "teiligungsfälle in Tätigkeitsberichten, durch Rechtsprechungsübersichten und in ihrem Newsletter. Diese \n"
        "Darstellungen sind auch auf der Internetseite (www.antidiskriminierungsstelle.de) zu finden.\n"
        "In Abstimmung mit dem Beirat der Antidiskriminierungsstelle des Bundes und den o. g. Beauftragten \n"
        "beschäftigt sich der hier vorgelegte Bericht „Diskriminierung in Deutschland – Erfahrungen, Risiken, \n"
        "Fallkonstellationen“ mit Diskriminierung in unterschiedlichen Lebensbereichen. In diesem Kontext wird \n"
        "die Diskriminierung im Bereich private Güter und Dienstleistungen etwas ausführlicher in den Blick \n"
        "genommen. Dies geschieht auf Grundlage der von der Antidiskriminierungsstelle des Bundes in Auftrag \n"
        "gegebenen Studie „Möglichkeiten der Rechtsdurchsetzung des Diskriminierungsschutzes bei der Be-\n"
        "gründung, Durchführung und Beendigung zivilrechtlicher Schuldverhältnisse: Bestandsaufnahme, Alter-\n"
        "nativen, Weiterentwicklung“, die von Vera Egenberger und ihrem Forschungsteam erstellt wurde.\n"
        "Dem Vierten Gemeinsamen Bericht liegen die Beratungsanfragen zu Diskriminierungserfahrungen der \n"
        "Antidiskriminierungsstelle des Bundes sowie der anderen beteiligten Beauftragten der Bundesregierung \n"
        "sowie des Bundestages für den Zeitraum 1. Januar 2017 bis 31. Dezember 2020 in ihren jeweiligen (gesetz-\n"
        "lichen) Zuständigkeitsbereichen zugrunde. Darüber hinaus wurden Beratungsanfragen an Landesanti-\n"
        "diskriminierungsstellen, an kommunale sowie an unabhängige zivilgesellschaftliche Beratungsstellen \n"
        "abgefragt und im Bericht aufbereitet. Anhand von Fallbeschreibungen, die einzelne Diskriminierungskon-\n"
        "stellationen plastisch darstellen und tiefer gehend analysieren, wird im Bericht aufgezeigt, wo Hürden, \n"
        "aber auch Möglichkeiten in der Bearbeitung von Diskriminierungserfahrungen liegen.\n"
        "14 Vorbemerkung\n"
        "Eingeflossen in den Bericht ist ebenfalls relevante nationale und europäische Rechtsprechung. Basierend \n"
        "auf diesen Materialien präsentieren die Antidiskriminierungsstelle des Bundes, der Beauftragte der \n"
        "Bundesregierung für die Belange von Menschen mit Behinderungen und die Beauftragte der Bundes-\n"
        "regierung für Migration, Flüchtlinge und Integration gemeinsam Empfehlungen.\n"
        "Die Antidiskriminierungsstelle des Bundes und die in ihrem Zuständigkeitsbereich betroffenen Beauftrag-\n"
        "ten der Bundesregierung und des Bundestages haben bei der Konzeption und Umsetzung des Berichts \n"
        "zusammengearbeitet, sind jedoch für den Inhalt der von ihnen vorgelegten Beiträge jeweils eigenverant-\n"
        "wortlich. Die Beiträge der Antidiskriminierungsstelle des Bundes, des Beauftragten der Bundesregierung \n"
        "für die Belange von Menschen mit Behinderungen sowie der Beauftragten der Bundesregierung für Mig-\n"
        "ration, Flüchtlinge und Integration finden sich in den Kapiteln 1–3. Der eigenständige Beitrag des Beauf-\n"
        "tragten der Bundesregierung für Aussiedlerfragen und nationale Minderheiten findet sich in Kapitel 4 und \n"
        "der Beitrag der Wehrbeauftragten des Deutschen Bundestages in Kapitel 5. Der Bericht schließt ab mit dem \n"
        "eigenständigen Beitrag des Beauftragten der Bundesregierung für jüdisches Leben in Deutschland und \n"
        "den Kampf gegen Antisemitismus in Kapitel 6.\n"
        "15Einleitung",
        toc[1].text,
    )
    tc.assertEqual([], toc[1].footnote)
    # 1
    tc.assertEqual("Einleitung", toc[2].name)
    tc.assertEqual("15", toc[2].start_page)
    tc.assertEqual(
        "1. Einleitung\n"
        "1.1 Zielsetzung und Grundlage des Berichts\n"
        "Der Schutz vor Diskriminierung, Chancengerechtigkeit und Maßnahmen der Antidiskriminierung sind \n"
        "zentrale Bausteine für den gesellschaftlichen und wirtschaftlichen Zusammenhalt in Deutschland. Sie tra-\n"
        "gen dazu bei, dass alle Menschen ihre Potenziale entfalten und gleichberechtigt teilhaben können. Mit dem \n"
        "Grundgesetz (Art. 3) und dem Allgemeinen Gleichbehandlungsgesetz (AGG), aber auch mit der Unterzeich-\n"
        "nung verschiedener internationaler Menschenrechtsübereinkommen der Vereinten Nationen bekennt \n"
        "sich die Bundesrepublik Deutschland zum Schutz vor Diskriminierung und zu Gleichbehandlung.\n"
        "Forschung, statistische Daten und die Stimmen der betroffenen Gruppen zeigen immer wieder, dass Dis-\n"
        "kriminierung kein Randphänomen ist (Schröttle et al. 2019, Antidiskriminierungsstelle des Bundes 2020, \n"
        "FRA 2018, FRA 2020). Diskriminierung äußert sich in Deutschland auf vielfältige Weise. Menschen erleben \n"
        "Benachteiligungen im Arbeitsleben, bei der Wohnungssuche, beim Zugang zu Clubs und Fitnessstudios, \n"
        "aber auch bei der Vergabe von Krediten oder im Einzelhandel. Auch im Umgang mit Ämtern und Behör-\n"
        "den oder bei der Inanspruchnahme von Gesundheitsdiensten berichten Menschen von Diskriminierungs-\n"
        "erfahrungen. Kinder erleben Diskriminierung mitunter bereits in der Kita, diese setzt sich häufig in der \n"
        "Schule fort, und auch beim Zugang zur Ausbildung erleben Jugendliche Benachteiligungen. Dabei kann \n"
        "die Diskriminierung an eine der in §  1 AGG geschützten Kategorien wie die ethnische Herkunft, das \n"
        "Geschlecht1, die Religion oder Weltanschauung, das Alter, eine Behinderung oder die sexuelle Identität an-\n"
        "knüpfen. Aber auch andere Dimensionen wie der soziale Status, das Aussehen und Gewicht, der Familien-\n"
        "status oder aber auch die Staatsangehörigkeit spielen eine Rolle. Diskriminierung wird in unterschied-\n"
        "lichsten Formen erlebt und äußert sich beispielsweise in abwertenden Beleidigungen, sexueller Belästigung, \n"
        "der Verwehrung des Zugangs, im Erhalt schlechterer Leistungen bis hin zum Vorenthalten von Leistungen.\n"
        "Dieser Bericht gibt – als Bericht zu Diskriminierung in Deutschland – auf Grundlage von Beratungsan-\n"
        "fragen und Fallkonstellationen einen Überblick über Diskriminierungserfahrungen in Deutschland in der \n"
        "19. Legislaturperiode. Ziel ist es, Diskriminierungserfahrungen sichtbar zu machen und Diskriminierungs-\n"
        "risiken in Deutschland zu identifizieren. Darauf aufbauend formuliert der Bericht Empfehlungen für Poli-\n"
        "tik, Gesetzgeber, Verwaltung, Arbeitgeber und die Zivilgesellschaft, die auf einen verbesserten Diskriminie-\n"
        "rungsschutz und eine effektive Prävention von Diskriminierung aus den in § 1 AGG genannten Gründen \n"
        "abzielen.\n"
        "Grundlage für den Bericht sind v. a. Beratungsanfragen zu Diskriminierung, die bei der Antidiskriminie-\n"
        "rungsstelle des Bundes, beim Beauftragten der Bundesregierung für die Belange von Menschen mit Be-\n"
        "hinderungen und bei der Beauftragten der Bundesregierung für Migration, Flüchtlinge und Integration im \n"
        "Berichtszeitraum 1. Januar 2017 bis 31. Dezember 2020 eingingen. Darüber hinaus wurden Informationen \n"
        "zum Beratungsaufkommen und Fallkonstellationen bei staatlichen und zivilgesellschaftlichen Antidiskri-\n"
        "minierungsberatungsstellen aus der gesamten Bundesrepublik berücksichtigt (siehe ausführlich Kapitel 21). \n"
        "Dabei konzentriert sich der Bericht auf die Auswertung von Beratungsanfragen im Hinblick auf alle in § 1 \n"
        "AGG genannten Kategorien sowie mehrdimensionale Diskriminierung. Die Antidiskriminierungsstelle \n"
        "des Bundes und andere Antidiskriminierungsberatungsstellen erreichen aber auch Anfragen zu Diskrimi-\n"
        "nierung aufgrund anderer, im AGG nicht genannter Merkmale (z. B. aufgrund des sozialen Status). Auf diese \n"
        "16 Einleitung\n"
        "Fälle wird in Kapitel 2.10.3 separat eingegangen. Neben Beratungsanfragen wurde für den Bericht auch die \n"
        "für den Berichtszeitraum relevante Rechtsprechung im Bereich des Antidiskriminierungsrechts in den \n"
        "Blick genommen. Dabei wurden ausgewählte Entscheidungen deutscher Gerichte zum AGG sowie des \n"
        "Europäischen Gerichtshofs (EuGH), die die Auslegung und Anwendung des europäischen Rechts zum Dis-\n"
        "kriminierungsschutz betreffen, ausgewertet. Zudem wurden bereits vorliegende, im Auftrag der Antidis-\n"
        "kriminierungsstelle des Bundes erstellte Studien, die sich mit Diskriminierungserfahrungen und mögli-\n"
        "chem Diskriminierungsschutz befassen, wie insbesondere die Studie „Möglichkeiten der Rechtsdurchsetzung \n"
        "des Diskriminierungsschutzes bei der Begründung, Durchführung und Beendigung zivilrechtlicher Schuld-\n"
        "verhältnisse: Bestandsaufnahme, Alternativen, Weiterentwicklung“ (Beigang et al. 2021), sowie weitere Lite-\n"
        "ratur ergänzend bei der Erstellung des Berichts herangezogen.\n"
        "Um möglichst umfassend Diskriminierungserfahrungen darzustellen, werden wie schon im letzten Be-\n"
        "richt (Antidiskriminierungsstelle des Bundes 2017) insgesamt acht ausgewählte Lebensbereiche näher be-\n"
        "trachtet, die für Menschen im alltäglichen Leben zentral sind. Dabei handelt es sich um die Bereiche, zu \n"
        "denen Antidiskriminierungsberatungsstellen sowie die am Bericht beteiligten Beauftragten regelmäßig \n"
        "Beratungsanfragen erhalten. Ausführlicher wird im Bericht auch auf alternative Möglichkeiten der Rechts-\n"
        "durchsetzung wie beispielsweise die Schlichtung im Bereich private Dienstleistungen und Zugang zu \n"
        "Gütern eingegangen (siehe Kapitel 2.3.2), da Beratungsanfragen immer wieder zeigen, wie schwierig es ist, \n"
        "gegen Diskriminierungserfahrungen in diesem Kontext vorzugehen. Der Schutz vor Diskriminierung ist in \n"
        "den einzelnen Bereichen z. T. unterschiedlich ausgestaltet, nicht alle Lebensbereiche fallen in den Schutz-\n"
        "bereich des AGG, was sich auf die Möglichkeiten Betroffener, gegen Diskriminierung vorzugehen, aus-\n"
        "wirken kann.2\n"
        "Der Bericht „Diskriminierung in Deutschland – Erfahrungen, Risiken und Fallkonstellationen“ zeigt, dass \n"
        "gesellschaftliche Debatten und spezifische Ereignisse das Aufkommen von Beratungsanfragen zu Diskri-\n"
        "minierungserfahrungen wesentlich mitbestimmen können. Für den Berichtszeitraum ist beispielsweise \n"
        "die #MeToo-Debatte ab Herbst 2017 zu nennen, die sexuelle Belästigung im Arbeitsleben stärker in die \n"
        "öffentliche Diskussion brachte und in der Folge auch zu mehr Beratungsanfragen im Bereich sexueller Be-\n"
        "lästigung bei der Antidiskriminierungsstelle des Bundes und anderen Beratungsstellen führte. Gleiches \n"
        "gilt für die #MeTwo-Debatte aus dem Sommer 2018, aber auch die „Black Lives Matter“-Bewegung, die \n"
        "Rassismus sowie rassistische Diskriminierung thematisiert und in deren Folge ein deutlicher Anstieg an \n"
        "Beratungsanfragen zu beobachten war.\n"
        "Aber auch Gerichtsurteile oder gesetzliche Veränderungen wie das Urteil des Bundesverfassungsgerichts \n"
        "(BVerG) zum positiven Geschlechtseintrag für intersexuelle Menschen (Beschl. v. 10. Oktober 2017, Az. 1 \n"
        "BvR 2019/16) und die im Anschluss Ende 2018 vollzogene Änderung des Personenstandrechts, das nun \n"
        "auch einen positiven Geschlechtseintrag „divers“ vorsieht, führten zu mehr oder neuen Beratungsan fragen \n"
        "an Antidiskriminierungsberatungsstellen.\n"
        "17Einleitung\n"
        "Darüber hinaus hat auch die Covid-19-Pandemie seit März 2020 das Beratungsaufkommen bei der Antidis-\n"
        "kriminierungsstelle des Bundes und anderen Antidiskriminierungsberatungsstellen sehr stark beeinflusst \n"
        "und führte sowohl zu deutlich mehr Beratungsanfragen als auch zu neuen Diskriminierungskonstella-\n"
        "tionen. So erreichten die Antidiskriminierungsstelle des Bundes seit Beginn der Coronapandemie bis Ende \n"
        "2020 rund 1.900 Beratungsanfragen mit AGG-Merkmalsbezug, die Diskriminierungserfahrungen in Zu-\n"
        "sammenhang mit Covid-19 betrafen (siehe Kapitel 2.3.1).\n"
        "Schließlich gibt es aber auch Konstellationen von Diskriminierung, die sich in den letzten vier Jahren – \n"
        "aber auch schon in den Jahren davor (siehe Zweiter und Dritter Gemeinsamer Bericht) – wie ein roter \n"
        "Faden durch die Beratungsanfragen ziehen, die bei den unterschiedlichen Stellen eingehen. Dazu zählen \n"
        "Diskriminierungserfahrungen auf dem Wohnungsmarkt, die im Kontext der angespannten Wohnungs-\n"
        "marktsituation insbesondere in größeren Städten weiter an Bedeutung gewonnen haben. Fehlende \n"
        "Barriere fr eiheit und angemessene Vorkehrungen in unterschiedlichen Lebensbereichen sowie Altersdis-\n"
        "kriminierung beim Zugang zum Arbeitsleben oder zu Krediten und privaten Versicherungen sind eben-\n"
        "falls zentrale Themen. Genauso wie die Diskriminierung von kopftuchtragenden muslimischen Frauen \n"
        "etwa beim Zugang zum Arbeitsleben, zu Fitnessstudios oder anderen Einrichtungen. Neben sexueller Be-\n"
        "lästigung und anderen Formen von Diskriminierung aufgrund des Geschlechts im Arbeitsleben, beispiels-\n"
        "weise die Entgeltdiskriminierung und Diskriminierung aufgrund von Schwangerschaft oder Elternschaft, \n"
        "manifestiert sich auch rassistische Diskriminierung beim Zugang zu Clubs oder durch Sicherheitspersonal \n"
        "dauerhaft in den Beratungsfällen und Anfragen. Der Bericht fokussiert somit neue, aber auch langjährige, \n"
        "stabile Problemlagen, die bei der Bekämpfung von Diskriminierung nicht aus dem Blick geraten dürfen.\n"
        "Insgesamt sind die Beratungsanfragen bzw. Eingaben bei der Antidiskriminierungsstelle des Bundes, bei \n"
        "den Beauftragten der Bundesregierung, aber auch bei anderen Antidiskriminierungsberatungsstellen in \n"
        "den Jahren des Berichtszeitraums gestiegen (siehe Kapitel 2.1). Das heißt nicht unbedingt, dass Menschen \n"
        "in Deutschland mehr Diskriminierungserfahrungen machen, sondern weist darauf hin, dass Diskriminie-\n"
        "rung stärker in das öffentliche Bewusstsein gerückt ist und mehr Menschen sich bei Diskriminierungser-\n"
        "fahrungen beraten lassen bzw. dagegen vorgehen wollen. Auch ist es ein Hinweis darauf, dass Betroffenen \n"
        "ihre Rechte und auch Beratungsstellen besser bekannt sind. Trotzdem ist davon auszugehen, dass bei \n"
        "weitem nicht alle Menschen, die Diskriminierung erleben, diese auch melden. Das tatsächliche Aufkom-\n"
        "men von Diskriminierung ist, wie Umfragen zeigen, deutlich höher, als es die Daten zum Beratungsauf-\n"
        "kommen bei Antidiskriminierungsstellen widerspiegeln (siehe u. a. Antidiskriminierungsstelle des Bundes \n"
        "2019). Studien zeigen, dass es unterschiedliche Gründe haben kann, warum Diskriminierungen nicht ge-\n"
        "meldet werden. So gehen viele Betroffene von Diskriminierung beispielsweise davon aus, dass es nichts \n"
        "bringen würde, gegen Diskriminierung vorzugehen. Eine Auseinandersetzung mit der Diskriminierungs-\n"
        "erfahrung wird als belastend empfunden oder Betroffene haben Angst vor negativen Folgen einer Reak-\n"
        "tion auf Diskriminierungserfahrungen (Beigang et al. 2017, S. 273 ff.).\n"
        "Dieses sogenannte „Underreporting“ von Diskriminierungserfahrung bleibt ein Dunkelfeld. Es verweist \n"
        "auf die Grenzen der Aussagekraft von Beratungsdaten und Anfragen. Diese sind nicht repräsentativ, sodass \n"
        "auf ihrer Grundlage auch nicht beschrieben werden kann, wie viel Diskriminierung es in Deutschland gibt \n"
        "und welche Gruppe wie genau betroffen sind. Zudem sind Diskriminierungserfahrungen, die in erster \n"
        "Linie von den Betroffenen selbst berichtet werden, in der Regel subjektiv. Es kann also – anders als bei Ge-\n"
        "richtsurteilen zu Fragen von Diskriminierung – nicht immer gesagt werden, ob es sich um Diskriminierun-\n"
        "gen im juristischen Sinne (siehe Kapitel 1.2) handelt. Der Bericht zielt daher nicht darauf ab festzustellen, \n"
        "in welchen Fällen es sich eindeutig um eine Benachteiligung im Sinne des AGG handelt. Vielmehr sollen \n"
        "einerseits Diskriminierungswahrnehmungen aus der Sicht von Betroffenen dargestellt und andererseits \n"
        "Diskriminierungsrisiken identifiziert werden.\n"
        "18 Einleitung\n"
        "Beratungsanfragen und Beschwerden, welche die Grundlage dieses Berichts bilden, ermöglichen es jedoch, \n"
        "ein detailliertes Bild von Diskriminierungserfahrungen zu zeichnen und auch Diskriminierungserfahrun-\n"
        "gen kleinerer Betroffenengruppen zu beleuchten. Zudem kann untersucht werden, in welchen Lebensbe-\n"
        "reichen Anfragen zu bestimmten Diskriminierungsmerkmalen und -formen besonders häufig vorkom-\n"
        "men. Daraus lassen sich Rückschlüsse über besondere Gefährdungslagen bestimmter gesellschaftlicher \n"
        "Teilgruppen ziehen. Die Analyse von Beratungsanfragen und Beschwerden bietet zudem die Möglichkeit \n"
        "aufzuzeigen, an welchen Stellen Hürden bei der Bearbeitung von Diskriminierungserfahrungen bzw. der \n"
        "Rechtsdurchsetzung bestehen können. Darüber hinaus wird aber auch deutlich, wo und wie Wege gefun-\n"
        "den werden können, Diskriminierungserfahrungen erfolgreich im Sinne der Betroffene zu begegnen. \n"
        "Gleichzeitig liefert die Auswertung und Analyse von Beratungsdaten eine wichtige Grundlage für die Ent-\n"
        "wicklung von Präventions- und Interventionsmaßnahmen.\n"
        "Im Anschluss an dieses Kapitel werden im zweiten Abschnitt (Kapitel 2) Beratungsanfragen und Eingaben \n"
        "sowohl überblicksartig (Kapitel 2.1) als auch vertiefend in acht ausgewählten Lebensbereichen (2.2 bis 2.9) \n"
        "präsentiert. Dabei werden die Beratungsanfragen, die bei der Antidiskriminierungsstelle des Bundes, dem \n"
        "Beauftragten der Bundesregierung für die Belange von Menschen mit Behinderungen und der Beauftrag-\n"
        "ten der Bundesregierung für Migration, Flüchtlinge und Integration eingehen, vorgestellt und durch ein-\n"
        "zelne Fallbeispiele veranschaulicht. Dies wird durch einen Überblick zu Beratungsanfragen und Beschwer-\n"
        "den, die bei anderen staatlichen und nichtstaatlichen Antidiskriminierungsberatungsstellen eingehen, \n"
        "ergänzt, um so ein breites und aktuelles Bild von Diskriminierung in Deutschland zu zeichnen. Relevante \n"
        "Urteile des Europäischen Gerichtshofs im Bereich des europäischen Antidiskriminierungsrechts sowie \n"
        "ausgewählte Entscheidungen deutscher Gerichte zum AGG vervollständigen die Darstellungen zu den ein-\n"
        "zelnen Lebensbereichen. Darüber hinaus wird im Kapitel zu privaten Dienstleistungen und Gütern auf der \n"
        "Grundlage der im Auftrag der Antidiskriminierungsstelle des Bundes erstellten Studie „Möglichkeiten der \n"
        "Rechtsdurchsetzung des Diskriminierungsschutzes bei der Begründung, Durchführung und Beendigung \n"
        "zivilrechtlicher Schuldverhältnisse: Bestandsaufnahme, Alternativen, Weiterentwicklung“ (Beigang et al. \n"
        "2021) in einem extra Abschnitt (siehe Kapitel 2.3.2) auf die Herausforderungen der Rechtsdurchsetzung in \n"
        "diesem Bereich vertiefend eingegangen. Dabei werden insbesondere verschiedene Vorgehensweisen der \n"
        "Rechtsdurchsetzung wie die individuelle, kollektive und behördliche Rechtsdurchsetzung, aber auch alter-\n"
        "native Ansätze der Rechtsdurchsetzung wie Schlichtungsverfahren anhand konkreter Fallstudien analy-\n"
        "siert und bewertet. Schließlich werden in Kapitel 2.10 übergreifende Erkenntnisse zu den verschiedenen \n"
        "Lebensbereichen dargestellt. Dabei werden die Ergebnisse der Unterkapitel im Hinblick auf Besonderhei-\n"
        "ten in Bezug auf die Diskriminierungsmerkmale, die Diskriminierungsformen sowie die Bearbeitung von \n"
        "Beratungsanfragen zu Diskriminierung und die Möglichkeiten der Rechtsdurchsetzung analysiert und zu-\n"
        "sammengeführt. Außerdem wird auf die Bedeutung von Gleichstellungs- und Antidiskriminierungsdaten \n"
        "eingegangen.\n"
        "Im abschließenden dritten Abschnitt (Kapitel 3) werden Handlungsempfehlungen an Bund, Länder und \n"
        "Kommunen, den Bundesgesetzgeber und an weitere Akteure präsentiert.\n"
        "19Einleitung\n"
        "1.2  Wie wird Diskriminierung definiert und \n"
        "verstanden?\n"
        "Der Bericht analysiert Benachteiligungen, die über Beschwerden und Beratungsanfragen, über Rechtspre-\n"
        "chung oder Studienergebnisse thematisiert werden. Deshalb soll an dieser Stelle erläutert werden, was aus \n"
        "rechtlicher und insbesondere menschenrechtlicher Sicht, aber auch aus der Sicht Betroffener und aus Sicht \n"
        "der Beratungsstellen unter Diskriminierung verstanden wird. Nicht immer stimmt das, was Menschen all-\n"
        "gemein unter Diskriminierung verstehen und wahrnehmen, überein mit dem, was juristisch – z. B. durch \n"
        "das AGG – unter Benachteiligung verstanden wird.\n"
        "In Deutschland ist der Diskriminierungsschutz in verschiedenen Rechtsnormen3 geregelt. Eine wichtige \n"
        "gesetzliche Grundlage bietet das 2006 in Kraft getretene Allgemeine Gleichbehandlungsgesetz (AGG), das \n"
        "die geschützten Diskriminierungskategorien benennt und verschiedenen Formen von Diskriminierung \n"
        "umfänglich definiert. Dabei verwendet das deutsche Recht den Begriff der Benachteiligung4, während die \n"
        "europäischen Rechtsquellen von Diskriminierung sprechen.\n"
        "Der folgende Dreischritt bietet die wesentlichen Begriffsbausteine und ein rechtliches Prüfschema glei-\n"
        "chermaßen: Eine Diskriminierung ist, wenn Menschen (1) in einer vergleichbaren Situation schlechter \n"
        "behandelt werden, diese Schlechterbehandlung (2) an ein schützenswertes Merkmal anknüpft und (3) kein \n"
        "sachlicher Rechtfertigungsgrund dafür vorliegt.\n"
        "Diskriminierungsformen\n"
        "Jede Form einer weniger günstigen Behandlung ist eine Benachteiligung. Dabei kommt es nicht darauf an, \n"
        "dass die Benachteiligung vorsätzlich durch eine abwertende Haltung oder böswillige Absicht motiviert ist. \n"
        "Entscheidend für die Diskriminierung ist der nachteilige Effekt, der den Betroffenen durch die Ungleich-\n"
        "behandlung entsteht. Dem tragen die Diskriminierungsformen Rechnung, die in §  3 AGG beschrieben \n"
        "werden.\n"
        "Eine unmittelbare Benachteiligung liegt vor, wenn die Ungleichbehandlung direkt an einem der Diskrimi-\n"
        "nierungsmerkmale ansetzt, z. B. bei Stellenausschreibungen mit diskriminierenden Altersgrenzen (Alter), \n"
        "bei Kündigung wegen Schwangerschaft (Geschlecht) oder einer Verweigerung der Mitgliedschaft im Fit-\n"
        "nessstudio wegen der ethnischen Herkunft (rassistische Diskriminierung).\n"
        "Demgegenüber resultieren mittelbare Diskriminierungen aus scheinbar neutralen Kriterien, Praktiken \n"
        "oder Regelungen, die zunächst für alle gleichermaßen gelten. In ihrem Effekt aber wirken sie sich auf be-\n"
        "stimmte Gruppen stärker benachteiligend aus als auf andere. Wenn in Teilzeit Beschäftigte nicht in dem \n"
        "Umfang entlohnt werden, der dem Anteil ihrer Arbeitszeit an der Arbeitszeit vergleichbarer Vollzeitbe-\n"
        "schäftigter entspricht, sondern schlechter bezahlt werden, kann dies ein Indiz für mittelbare Benachteili-\n"
        "gung von Frauen wegen des Geschlechts sein, da in Teilzeitbeschäftigungsverhältnissen überproportional \n"
        "oft Frauen arbeiten.\n"
        "20 Einleitung\n"
        "Das AGG beschreibt die Belästigung als weitere Form der Diskriminierung. Belästigungen sind uner-\n"
        "wünschte Verhaltensweisen, die eine Person wegen eines nach dem AGG geschützten Merkmals ein-\n"
        "schüchtern, beleidigen oder erniedrigen und ein feindliches Umfeld schaffen oder zu schaffen bezwecken. \n"
        "Belästigungen können Teil von Mobbingkontexten sein. Mobbing definiert sich dadurch, dass die würde-\n"
        "verletzenden Handlungen über einen längeren Zeitraum andauern, zielgerichtet und systematisch statt-\n"
        "finden und auf eine Persönlichkeitsverletzung der gemobbten Person abzielen. Mobbing kann an ein AGG-\n"
        "Merkmal anknüpfen, in diesen Fällen können Belästigungen und sexuelle Belästigungen Elemente von \n"
        "Mobbing sein. Mobbing muss allerdings nicht mit AGG-Merkmalen in Zusammenhang stehen, sondern \n"
        "kann beispielsweise auf Spannung in der Arbeitseinheit, Machtkämpfen oder persönlichen Abneigungen \n"
        "beruhen (Antidiskriminierungsstelle des Bundes 2014, S. 55 ff.). Im Gegensatz zu Belästigung ist für den \n"
        "Tatbestand des Mobbings ein Vorsatz erforderlich.\n"
        "Eine spezifische Form der Belästigung ist die sexuelle Belästigung, die durch ein unerwünschtes sexuell \n"
        "bestimmtes Verhalten verursacht wird. Diese Verhaltensweisen können z. B. unangemessene sexuelle An-\n"
        "spielungen, unerwünschte E-Mails mit sexuellem Inhalt, das Verbreiten pornografischen Materials oder \n"
        "unangemessene körperliche Berührungen sein. Die sexuelle Belästigung verletzt die Würde der betroffe-\n"
        "nen Person. Dabei geht es nicht darum, ob die Würdeverletzung beabsichtigt ist. Überwiegend sind Frauen \n"
        "von sexueller Belästigung betroffen. Das Diskriminierungsverbot durch sexuelle Belästigung gilt aber in \n"
        "gleicher Weise auch für Männer, trans* Personen und inter* geschlechtliche Menschen.\n"
        "Schließlich gilt auch die Anweisung zur Benachteiligung als Diskriminierung, wenn beispielsweise ein \n"
        "Geschäftsführer einer Drogeriekette seine Personalverantwortlichen anweist, Bewerbungen von kopf-\n"
        "tuchtragenden Frauen von vornherein abzulehnen.\n"
        "Diskriminierungsmerkmale\n"
        "Im Alltagsverständnis werden viele Abwertungs- und Ungerechtigkeitserfahrungen von Betroffenen als \n"
        "Diskriminierung benannt. Aber nicht jede Ungleichbehandlung ist auch eine Diskriminierung im recht-\n"
        "lichen Sinne. Der juristische Diskriminierungsbegriff grenzt Diskriminierung auf diejenigen Benachteili-\n"
        "gungen ein, die an wesentliche und meist unveränderbare Identitätsmerkmale von Menschen anknüpfen. \n"
        "Diese Merkmale5 sind im Diskriminierungsschutz nicht willkürlich festgelegt, sondern mit historisch ge-\n"
        "wachsenen Machtstrukturen verknüpft. So ist z. B. das Merkmal der ethnischen Herkunft bzw. „Rasse“ eine \n"
        "Kategorie, die nicht ohne Rassismus und Kolonialismus gedacht werden kann.\n"
        "Statt von Merkmalen spricht das AGG in § 1 von den folgenden sechs „Diskriminierungsgründen“: „Rasse“ \n"
        "und ethnische Herkunft, Geschlecht, Religion und/oder Weltanschauung, Behinderung, Alter sowie sexu-\n"
        "elle Identität.\n"
        "Das Merkmal der ethnischen Herkunft oder „Rasse“6 bezieht sich auf Kategorien wie Hautfarbe, äußere Er-\n"
        "scheinung, Sprache oder Einwanderungs- und Fluchtgeschichte. Die Staatsangehörigkeit ist nicht durch \n"
        "das AGG direkt geschützt, kann aber mittelbar als rassistischer Diskriminierungsgrund gewertet werden, \n"
        "21Einleitung\n"
        "wenn beispielsweise ein Wohnungsbesitzer pauschal nicht an Syrer*innen vermieten will. Der Schutzum-\n"
        "fang gegen rassistische Diskriminierungen ist im Vergleich zu den anderen Diskriminierungsgründen aus \n"
        "§ 1 AGG der umfassendste. Er erstreckt sich auf alle Verträge, die den Zugang zu Gütern und Dienstleistun-\n"
        "gen regeln, während dies bei den anderen Merkmalen nur in Bezug auf Verträge der Fall ist, die sog. \n"
        "Massengeschäfte darstellen.\n"
        "Diskriminierungen wegen des Geschlechts beziehen sich auf Frauen und Männer und umfassen Benach-\n"
        "teiligungen wegen Schwangerschaft und Mutterschaft. Trans* Geschlechtlichkeit und inter* Geschlecht-\n"
        "lichkeit als Kategorien von Geschlechtsidentität werden ebenfalls unter den Schutzgrund Geschlecht \n"
        "erfasst.\n"
        "Die Diskriminierungsmerkmale Religion und Weltanschauung sind im AGG zusammengefasst, genießen \n"
        "aber nicht denselben Schutzumfang. Benachteiligungen wegen einer Weltanschauung sind nur im \n"
        "Arbeitsrecht, nicht aber im zivilrechtlichen Bereich verboten.\n"
        "Das AGG verbietet weiterhin Benachteiligungen wegen einer Behinderung. Das Verständnis von Behinde-\n"
        "rung umfasst neben körperlichen Beeinträchtigungen auch chronische Krankheiten und psychische Be-\n"
        "einträchtigungen, beispielsweise HIV-Erkrankungen, Depression oder schweres Rheuma. Da das AGG den \n"
        "Begriff der Behinderung nicht näher definiert, ist dabei neben der Definition aus dem Sozialgesetzbuch \n"
        "auch die Begriffsbestimmung der UN-Behindertenrechtskonvention (UN-BRK) heranzuziehen. Danach \n"
        "zählen zu „den Menschen mit Behinderungen (…) Menschen, die langfristige körperliche, seelische, geistige \n"
        "oder Sinnesbeeinträchtigungen haben, welche sie in Wechselwirkungen mit verschiedenen Barrieren an \n"
        "der vollen, wirksamen und gleichberechtigten Teilhabe an der Gesellschaft hindern können“. An dieser \n"
        "Definition orientiert sich auch das Behindertengleichstellungsgesetz (BGG) aus dem Jahr 2002. Ziel des \n"
        "BGG ist es u. a., „die Benachteiligung von Menschen mit Behinderungen zu beseitigen und zu verhindern \n"
        "(…).“ Die UN-BRK betont, dass Behinderungen durch Barrieren verursacht werden sowie Teilhabe und \n"
        "Nichtdiskriminierung durch den Abbau dieser baulichen, organisationalen und einstellungsbedingten \n"
        "Barrieren befördert wird.\n"
        "Mit dem Diskriminierungsmerkmal Alter ist jedes Lebensalter gemeint, es bezieht also jüngere Menschen \n"
        "wie auch ein hohes Lebensalter mit ein.\n"
        "Schließlich gilt der Schutz vor Diskriminierung auch in Bezug auf die sexuelle Identität, was Benachteili-\n"
        "gungen aufgrund von homosexuellen, bisexuellen oder heterosexuellen Lebensweisen umfasst.\n"
        "Ob eines oder mehrere dieser Merkmale tatsächlich vorliegen oder nur zugeschrieben werden, ist für das \n"
        "Vorliegen einer Diskriminierung nicht wichtig. Zentral für die Beurteilung als Diskriminierung ist es viel-\n"
        "mehr, dass die Betroffenen bestimmten Gruppen zugeordnet werden – unabhängig davon, ob sich diejeni-\n"
        "gen selbst dieser Kategorie zugehörig fühlen.\n"
        "Manche internationale Menschenrechtskonventionen beschränken sich nicht auf die im AGG aufgeführ-\n"
        "ten sechs Diskriminierungsmerkmale. So wird in der Europäischen Grundrechtecharta explizit auch das \n"
        "Merkmal der „sozialen Herkunft“ (Art.  21 GRC) genannt. Die Europäische Menschenrechtskonvention \n"
        "(EMRK) bezieht das Diskriminierungsverbot z. B. auf die politische und sonstige Anschauung, auf das Ver-\n"
        "mögen, auf Geburt oder sonstigen Status (§ 14 EMRK). Die Aufzählung der EMRK ist beispielhaft und offen \n"
        "für weitere Kategorien. Diese Strukturoffenheit spiegelt sich in der Auswahl an Diskriminierungsmerk-\n"
        "malen wider, die die europäischen Mitgliedsstaaten in ihren jeweiligen Antidiskriminierungsgesetzgebun-\n"
        "22 Einleitung\n"
        "gen getroffen haben.7 So ist beispielsweise der soziale Status ein Schutzgrund in einigen Staaten (z. B. Kroa-\n"
        "tien, Spanien, Schweiz), ebenso wie der Personenstand / die Familiensituation (Belgien, Frankreich, Estland) \n"
        "oder die politische Einstellung (z. B. Dänemark, Bulgarien, Italien, Norwegen). Auch im bundesdeutschen \n"
        "Kontext werden die Weiterentwicklungsmöglichkeiten des gesetzlichen Merkmalskatalogs in § 1 AGG dis-\n"
        "kutiert. Dabei stehen insbesondere die Aufnahme der Schutzgründe familiärer Status, sozioökonomischer \n"
        "Status sowie Staatsangehörigkeit in der Diskussion (vgl. Ernst & Young Law GmbH 2019). Dem Landes-\n"
        "Antidiskriminierungsgesetz (LADG) von Berlin liegt beispielsweise ein erweiterter Katalog zu schützender \n"
        "Diskriminierungsmerkmale8 zugrunde, in dem z. B. der soziale Status und chronische Erkrankungen \n"
        "einbezogen werden.\n"
        "Mehrdimensionale und intersektionale Diskriminierung\n"
        "Diskriminierung kann nicht nur an einzelne Merkmale anknüpfen, sondern verschiedene Merkmale kön-\n"
        "nen auch gleichzeitig Anknüpfungspunkte für Diskriminierung sein. Deshalb berücksichtigt der Gesetz-\n"
        "geber mit § 4 AGG auch, dass mehrere der in § 1 genannten Gründe zu Diskriminierung führen können \n"
        "und jeder einzelne Grund einer gesonderten Rechtfertigung bedarf. Man spricht in diesem Fall von Mehr-\n"
        "fachdiskriminierung, mehrdimensionaler oder intersektionaler Diskriminierung, die aber im AGG nicht \n"
        "näher – auch im Hinblick auf die Rechtsfolgen – definiert wird.\n"
        "Einerseits kann eine Person aufgrund unterschiedlicher Zuschreibungen bzw. Merkmale in unterschied-\n"
        "lichen Situationen Diskriminierung erleben. So kann beispielsweise eine behinderte Frau bei der Bewer-\n"
        "bung um eine neue Anstellung wegen ihrer Behinderung schlechtere Zugangschancen am Arbeitsmarkt \n"
        "haben und im Arbeitsverhältnis als Frau schlechter bezahlt werden als Männer im gleichen Arbeitsverhält-\n"
        "nis (Gender Pay Gap). Beide Formen der Diskriminierung sind hierbei getrennt voneinander benenn- und \n"
        "analysierbar, betreffen aber dieselbe Person. Das erste Diskriminierungsrisiko kann alle Menschen mit Be-\n"
        "hinderung unabhängig vom Geschlecht treffen, die zweite Diskriminierungsform stellt ein Risiko für alle \n"
        "Frauen dar, unabhängig von einer etwaigen Behinderung. Hier kann von einer additiven mehrdimen-\n"
        "sionalen Diskriminierung gesprochen werden.\n"
        "Daneben gibt es die intersektionale Diskriminierung. Eine Diskriminierungserfahrung verläuft demnach \n"
        "intersektional, wenn sich verschiedene Merkmale in der Situation überschneiden und qualitativ eine neue \n"
        "Diskriminierungserfahrung hervorbringen (Fredman 2016, S. 7). Wird beispielsweise eine Frau mit Behin-\n"
        "derungen bei der Bewerbung um einen Arbeitsplatz diskriminiert, weil sie behindert ist und man ihr die \n"
        "Arbeit nicht zutraut und gleichzeitig weil sie eine Frau ist und vermutet wird, dass sie bald schwanger wird, \n"
        "handelt es sich um eine intersektionale Diskriminierung. Dabei wirken Geschlecht und Behinderung der-\n"
        "art spezifisch zusammen, dass sie nicht mehr getrennt voneinander zu betrachten sind. Durch diese Be-\n"
        "trachtungsweise kann Spezifisches der Diskriminierungserfahrung herausgestellt (Walgenbach 2012, S. 11) \n"
        "und das Ineinandergreifen verschiedener Machtverhältnisse aufgezeigt werden. Die verschiedenen For-\n"
        "men mehrdimensionaler Diskriminierung sind nicht immer trennscharf voneinander abzugrenzen, bei \n"
        "allen aber geht es um die Komplexität von Diskriminierung (vgl. Baer et al. 2010).\n"
        "23Beratungsanfragen und Problemlagen in unterschiedlichen Lebensbereichen",
        toc[2].text,
    )
    # 1.1
    tc.assertEqual("Zielsetzung und Grundlage des Berichts", toc[2].sections[0].name)
    tc.assertEqual("15", toc[2].sections[0].start_page)
    tc.assertEqual(
        "1.1 Zielsetzung und Grundlage des Berichts\n"
        "Der Schutz vor Diskriminierung, Chancengerechtigkeit und Maßnahmen der Antidiskriminierung sind \n"
        "zentrale Bausteine für den gesellschaftlichen und wirtschaftlichen Zusammenhalt in Deutschland. Sie tra-\n"
        "gen dazu bei, dass alle Menschen ihre Potenziale entfalten und gleichberechtigt teilhaben können. Mit dem \n"
        "Grundgesetz (Art. 3) und dem Allgemeinen Gleichbehandlungsgesetz (AGG), aber auch mit der Unterzeich-\n"
        "nung verschiedener internationaler Menschenrechtsübereinkommen der Vereinten Nationen bekennt \n"
        "sich die Bundesrepublik Deutschland zum Schutz vor Diskriminierung und zu Gleichbehandlung.\n"
        "Forschung, statistische Daten und die Stimmen der betroffenen Gruppen zeigen immer wieder, dass Dis-\n"
        "kriminierung kein Randphänomen ist (Schröttle et al. 2019, Antidiskriminierungsstelle des Bundes 2020, \n"
        "FRA 2018, FRA 2020). Diskriminierung äußert sich in Deutschland auf vielfältige Weise. Menschen erleben \n"
        "Benachteiligungen im Arbeitsleben, bei der Wohnungssuche, beim Zugang zu Clubs und Fitnessstudios, \n"
        "aber auch bei der Vergabe von Krediten oder im Einzelhandel. Auch im Umgang mit Ämtern und Behör-\n"
        "den oder bei der Inanspruchnahme von Gesundheitsdiensten berichten Menschen von Diskriminierungs-\n"
        "erfahrungen. Kinder erleben Diskriminierung mitunter bereits in der Kita, diese setzt sich häufig in der \n"
        "Schule fort, und auch beim Zugang zur Ausbildung erleben Jugendliche Benachteiligungen. Dabei kann \n"
        "die Diskriminierung an eine der in §  1 AGG geschützten Kategorien wie die ethnische Herkunft, das \n"
        "Geschlecht1, die Religion oder Weltanschauung, das Alter, eine Behinderung oder die sexuelle Identität an-\n"
        "knüpfen. Aber auch andere Dimensionen wie der soziale Status, das Aussehen und Gewicht, der Familien-\n"
        "status oder aber auch die Staatsangehörigkeit spielen eine Rolle. Diskriminierung wird in unterschied-\n"
        "lichsten Formen erlebt und äußert sich beispielsweise in abwertenden Beleidigungen, sexueller Belästigung, \n"
        "der Verwehrung des Zugangs, im Erhalt schlechterer Leistungen bis hin zum Vorenthalten von Leistungen.\n"
        "Dieser Bericht gibt – als Bericht zu Diskriminierung in Deutschland – auf Grundlage von Beratungsan-\n"
        "fragen und Fallkonstellationen einen Überblick über Diskriminierungserfahrungen in Deutschland in der \n"
        "19. Legislaturperiode. Ziel ist es, Diskriminierungserfahrungen sichtbar zu machen und Diskriminierungs-\n"
        "risiken in Deutschland zu identifizieren. Darauf aufbauend formuliert der Bericht Empfehlungen für Poli-\n"
        "tik, Gesetzgeber, Verwaltung, Arbeitgeber und die Zivilgesellschaft, die auf einen verbesserten Diskriminie-\n"
        "rungsschutz und eine effektive Prävention von Diskriminierung aus den in § 1 AGG genannten Gründen \n"
        "abzielen.\n"
        "Grundlage für den Bericht sind v. a. Beratungsanfragen zu Diskriminierung, die bei der Antidiskriminie-\n"
        "rungsstelle des Bundes, beim Beauftragten der Bundesregierung für die Belange von Menschen mit Be-\n"
        "hinderungen und bei der Beauftragten der Bundesregierung für Migration, Flüchtlinge und Integration im \n"
        "Berichtszeitraum 1. Januar 2017 bis 31. Dezember 2020 eingingen. Darüber hinaus wurden Informationen \n"
        "zum Beratungsaufkommen und Fallkonstellationen bei staatlichen und zivilgesellschaftlichen Antidiskri-\n"
        "minierungsberatungsstellen aus der gesamten Bundesrepublik berücksichtigt (siehe ausführlich Kapitel 21). \n"
        "Dabei konzentriert sich der Bericht auf die Auswertung von Beratungsanfragen im Hinblick auf alle in § 1 \n"
        "AGG genannten Kategorien sowie mehrdimensionale Diskriminierung. Die Antidiskriminierungsstelle \n"
        "des Bundes und andere Antidiskriminierungsberatungsstellen erreichen aber auch Anfragen zu Diskrimi-\n"
        "nierung aufgrund anderer, im AGG nicht genannter Merkmale (z. B. aufgrund des sozialen Status). Auf diese \n"
        "16 Einleitung\n"
        "Fälle wird in Kapitel 2.10.3 separat eingegangen. Neben Beratungsanfragen wurde für den Bericht auch die \n"
        "für den Berichtszeitraum relevante Rechtsprechung im Bereich des Antidiskriminierungsrechts in den \n"
        "Blick genommen. Dabei wurden ausgewählte Entscheidungen deutscher Gerichte zum AGG sowie des \n"
        "Europäischen Gerichtshofs (EuGH), die die Auslegung und Anwendung des europäischen Rechts zum Dis-\n"
        "kriminierungsschutz betreffen, ausgewertet. Zudem wurden bereits vorliegende, im Auftrag der Antidis-\n"
        "kriminierungsstelle des Bundes erstellte Studien, die sich mit Diskriminierungserfahrungen und mögli-\n"
        "chem Diskriminierungsschutz befassen, wie insbesondere die Studie „Möglichkeiten der Rechtsdurchsetzung \n"
        "des Diskriminierungsschutzes bei der Begründung, Durchführung und Beendigung zivilrechtlicher Schuld-\n"
        "verhältnisse: Bestandsaufnahme, Alternativen, Weiterentwicklung“ (Beigang et al. 2021), sowie weitere Lite-\n"
        "ratur ergänzend bei der Erstellung des Berichts herangezogen.\n"
        "Um möglichst umfassend Diskriminierungserfahrungen darzustellen, werden wie schon im letzten Be-\n"
        "richt (Antidiskriminierungsstelle des Bundes 2017) insgesamt acht ausgewählte Lebensbereiche näher be-\n"
        "trachtet, die für Menschen im alltäglichen Leben zentral sind. Dabei handelt es sich um die Bereiche, zu \n"
        "denen Antidiskriminierungsberatungsstellen sowie die am Bericht beteiligten Beauftragten regelmäßig \n"
        "Beratungsanfragen erhalten. Ausführlicher wird im Bericht auch auf alternative Möglichkeiten der Rechts-\n"
        "durchsetzung wie beispielsweise die Schlichtung im Bereich private Dienstleistungen und Zugang zu \n"
        "Gütern eingegangen (siehe Kapitel 2.3.2), da Beratungsanfragen immer wieder zeigen, wie schwierig es ist, \n"
        "gegen Diskriminierungserfahrungen in diesem Kontext vorzugehen. Der Schutz vor Diskriminierung ist in \n"
        "den einzelnen Bereichen z. T. unterschiedlich ausgestaltet, nicht alle Lebensbereiche fallen in den Schutz-\n"
        "bereich des AGG, was sich auf die Möglichkeiten Betroffener, gegen Diskriminierung vorzugehen, aus-\n"
        "wirken kann.2\n"
        "Der Bericht „Diskriminierung in Deutschland – Erfahrungen, Risiken und Fallkonstellationen“ zeigt, dass \n"
        "gesellschaftliche Debatten und spezifische Ereignisse das Aufkommen von Beratungsanfragen zu Diskri-\n"
        "minierungserfahrungen wesentlich mitbestimmen können. Für den Berichtszeitraum ist beispielsweise \n"
        "die #MeToo-Debatte ab Herbst 2017 zu nennen, die sexuelle Belästigung im Arbeitsleben stärker in die \n"
        "öffentliche Diskussion brachte und in der Folge auch zu mehr Beratungsanfragen im Bereich sexueller Be-\n"
        "lästigung bei der Antidiskriminierungsstelle des Bundes und anderen Beratungsstellen führte. Gleiches \n"
        "gilt für die #MeTwo-Debatte aus dem Sommer 2018, aber auch die „Black Lives Matter“-Bewegung, die \n"
        "Rassismus sowie rassistische Diskriminierung thematisiert und in deren Folge ein deutlicher Anstieg an \n"
        "Beratungsanfragen zu beobachten war.\n"
        "Aber auch Gerichtsurteile oder gesetzliche Veränderungen wie das Urteil des Bundesverfassungsgerichts \n"
        "(BVerG) zum positiven Geschlechtseintrag für intersexuelle Menschen (Beschl. v. 10. Oktober 2017, Az. 1 \n"
        "BvR 2019/16) und die im Anschluss Ende 2018 vollzogene Änderung des Personenstandrechts, das nun \n"
        "auch einen positiven Geschlechtseintrag „divers“ vorsieht, führten zu mehr oder neuen Beratungsan fragen \n"
        "an Antidiskriminierungsberatungsstellen.\n"
        "17Einleitung\n"
        "Darüber hinaus hat auch die Covid-19-Pandemie seit März 2020 das Beratungsaufkommen bei der Antidis-\n"
        "kriminierungsstelle des Bundes und anderen Antidiskriminierungsberatungsstellen sehr stark beeinflusst \n"
        "und führte sowohl zu deutlich mehr Beratungsanfragen als auch zu neuen Diskriminierungskonstella-\n"
        "tionen. So erreichten die Antidiskriminierungsstelle des Bundes seit Beginn der Coronapandemie bis Ende \n"
        "2020 rund 1.900 Beratungsanfragen mit AGG-Merkmalsbezug, die Diskriminierungserfahrungen in Zu-\n"
        "sammenhang mit Covid-19 betrafen (siehe Kapitel 2.3.1).\n"
        "Schließlich gibt es aber auch Konstellationen von Diskriminierung, die sich in den letzten vier Jahren – \n"
        "aber auch schon in den Jahren davor (siehe Zweiter und Dritter Gemeinsamer Bericht) – wie ein roter \n"
        "Faden durch die Beratungsanfragen ziehen, die bei den unterschiedlichen Stellen eingehen. Dazu zählen \n"
        "Diskriminierungserfahrungen auf dem Wohnungsmarkt, die im Kontext der angespannten Wohnungs-\n"
        "marktsituation insbesondere in größeren Städten weiter an Bedeutung gewonnen haben. Fehlende \n"
        "Barriere fr eiheit und angemessene Vorkehrungen in unterschiedlichen Lebensbereichen sowie Altersdis-\n"
        "kriminierung beim Zugang zum Arbeitsleben oder zu Krediten und privaten Versicherungen sind eben-\n"
        "falls zentrale Themen. Genauso wie die Diskriminierung von kopftuchtragenden muslimischen Frauen \n"
        "etwa beim Zugang zum Arbeitsleben, zu Fitnessstudios oder anderen Einrichtungen. Neben sexueller Be-\n"
        "lästigung und anderen Formen von Diskriminierung aufgrund des Geschlechts im Arbeitsleben, beispiels-\n"
        "weise die Entgeltdiskriminierung und Diskriminierung aufgrund von Schwangerschaft oder Elternschaft, \n"
        "manifestiert sich auch rassistische Diskriminierung beim Zugang zu Clubs oder durch Sicherheitspersonal \n"
        "dauerhaft in den Beratungsfällen und Anfragen. Der Bericht fokussiert somit neue, aber auch langjährige, \n"
        "stabile Problemlagen, die bei der Bekämpfung von Diskriminierung nicht aus dem Blick geraten dürfen.\n"
        "Insgesamt sind die Beratungsanfragen bzw. Eingaben bei der Antidiskriminierungsstelle des Bundes, bei \n"
        "den Beauftragten der Bundesregierung, aber auch bei anderen Antidiskriminierungsberatungsstellen in \n"
        "den Jahren des Berichtszeitraums gestiegen (siehe Kapitel 2.1). Das heißt nicht unbedingt, dass Menschen \n"
        "in Deutschland mehr Diskriminierungserfahrungen machen, sondern weist darauf hin, dass Diskriminie-\n"
        "rung stärker in das öffentliche Bewusstsein gerückt ist und mehr Menschen sich bei Diskriminierungser-\n"
        "fahrungen beraten lassen bzw. dagegen vorgehen wollen. Auch ist es ein Hinweis darauf, dass Betroffenen \n"
        "ihre Rechte und auch Beratungsstellen besser bekannt sind. Trotzdem ist davon auszugehen, dass bei \n"
        "weitem nicht alle Menschen, die Diskriminierung erleben, diese auch melden. Das tatsächliche Aufkom-\n"
        "men von Diskriminierung ist, wie Umfragen zeigen, deutlich höher, als es die Daten zum Beratungsauf-\n"
        "kommen bei Antidiskriminierungsstellen widerspiegeln (siehe u. a. Antidiskriminierungsstelle des Bundes \n"
        "2019). Studien zeigen, dass es unterschiedliche Gründe haben kann, warum Diskriminierungen nicht ge-\n"
        "meldet werden. So gehen viele Betroffene von Diskriminierung beispielsweise davon aus, dass es nichts \n"
        "bringen würde, gegen Diskriminierung vorzugehen. Eine Auseinandersetzung mit der Diskriminierungs-\n"
        "erfahrung wird als belastend empfunden oder Betroffene haben Angst vor negativen Folgen einer Reak-\n"
        "tion auf Diskriminierungserfahrungen (Beigang et al. 2017, S. 273 ff.).\n"
        "Dieses sogenannte „Underreporting“ von Diskriminierungserfahrung bleibt ein Dunkelfeld. Es verweist \n"
        "auf die Grenzen der Aussagekraft von Beratungsdaten und Anfragen. Diese sind nicht repräsentativ, sodass \n"
        "auf ihrer Grundlage auch nicht beschrieben werden kann, wie viel Diskriminierung es in Deutschland gibt \n"
        "und welche Gruppe wie genau betroffen sind. Zudem sind Diskriminierungserfahrungen, die in erster \n"
        "Linie von den Betroffenen selbst berichtet werden, in der Regel subjektiv. Es kann also – anders als bei Ge-\n"
        "richtsurteilen zu Fragen von Diskriminierung – nicht immer gesagt werden, ob es sich um Diskriminierun-\n"
        "gen im juristischen Sinne (siehe Kapitel 1.2) handelt. Der Bericht zielt daher nicht darauf ab festzustellen, \n"
        "in welchen Fällen es sich eindeutig um eine Benachteiligung im Sinne des AGG handelt. Vielmehr sollen \n"
        "einerseits Diskriminierungswahrnehmungen aus der Sicht von Betroffenen dargestellt und andererseits \n"
        "Diskriminierungsrisiken identifiziert werden.\n"
        "18 Einleitung\n"
        "Beratungsanfragen und Beschwerden, welche die Grundlage dieses Berichts bilden, ermöglichen es jedoch, \n"
        "ein detailliertes Bild von Diskriminierungserfahrungen zu zeichnen und auch Diskriminierungserfahrun-\n"
        "gen kleinerer Betroffenengruppen zu beleuchten. Zudem kann untersucht werden, in welchen Lebensbe-\n"
        "reichen Anfragen zu bestimmten Diskriminierungsmerkmalen und -formen besonders häufig vorkom-\n"
        "men. Daraus lassen sich Rückschlüsse über besondere Gefährdungslagen bestimmter gesellschaftlicher \n"
        "Teilgruppen ziehen. Die Analyse von Beratungsanfragen und Beschwerden bietet zudem die Möglichkeit \n"
        "aufzuzeigen, an welchen Stellen Hürden bei der Bearbeitung von Diskriminierungserfahrungen bzw. der \n"
        "Rechtsdurchsetzung bestehen können. Darüber hinaus wird aber auch deutlich, wo und wie Wege gefun-\n"
        "den werden können, Diskriminierungserfahrungen erfolgreich im Sinne der Betroffene zu begegnen. \n"
        "Gleichzeitig liefert die Auswertung und Analyse von Beratungsdaten eine wichtige Grundlage für die Ent-\n"
        "wicklung von Präventions- und Interventionsmaßnahmen.\n"
        "Im Anschluss an dieses Kapitel werden im zweiten Abschnitt (Kapitel 2) Beratungsanfragen und Eingaben \n"
        "sowohl überblicksartig (Kapitel 2.1) als auch vertiefend in acht ausgewählten Lebensbereichen (2.2 bis 2.9) \n"
        "präsentiert. Dabei werden die Beratungsanfragen, die bei der Antidiskriminierungsstelle des Bundes, dem \n"
        "Beauftragten der Bundesregierung für die Belange von Menschen mit Behinderungen und der Beauftrag-\n"
        "ten der Bundesregierung für Migration, Flüchtlinge und Integration eingehen, vorgestellt und durch ein-\n"
        "zelne Fallbeispiele veranschaulicht. Dies wird durch einen Überblick zu Beratungsanfragen und Beschwer-\n"
        "den, die bei anderen staatlichen und nichtstaatlichen Antidiskriminierungsberatungsstellen eingehen, \n"
        "ergänzt, um so ein breites und aktuelles Bild von Diskriminierung in Deutschland zu zeichnen. Relevante \n"
        "Urteile des Europäischen Gerichtshofs im Bereich des europäischen Antidiskriminierungsrechts sowie \n"
        "ausgewählte Entscheidungen deutscher Gerichte zum AGG vervollständigen die Darstellungen zu den ein-\n"
        "zelnen Lebensbereichen. Darüber hinaus wird im Kapitel zu privaten Dienstleistungen und Gütern auf der \n"
        "Grundlage der im Auftrag der Antidiskriminierungsstelle des Bundes erstellten Studie „Möglichkeiten der \n"
        "Rechtsdurchsetzung des Diskriminierungsschutzes bei der Begründung, Durchführung und Beendigung \n"
        "zivilrechtlicher Schuldverhältnisse: Bestandsaufnahme, Alternativen, Weiterentwicklung“ (Beigang et al. \n"
        "2021) in einem extra Abschnitt (siehe Kapitel 2.3.2) auf die Herausforderungen der Rechtsdurchsetzung in \n"
        "diesem Bereich vertiefend eingegangen. Dabei werden insbesondere verschiedene Vorgehensweisen der \n"
        "Rechtsdurchsetzung wie die individuelle, kollektive und behördliche Rechtsdurchsetzung, aber auch alter-\n"
        "native Ansätze der Rechtsdurchsetzung wie Schlichtungsverfahren anhand konkreter Fallstudien analy-\n"
        "siert und bewertet. Schließlich werden in Kapitel 2.10 übergreifende Erkenntnisse zu den verschiedenen \n"
        "Lebensbereichen dargestellt. Dabei werden die Ergebnisse der Unterkapitel im Hinblick auf Besonderhei-\n"
        "ten in Bezug auf die Diskriminierungsmerkmale, die Diskriminierungsformen sowie die Bearbeitung von \n"
        "Beratungsanfragen zu Diskriminierung und die Möglichkeiten der Rechtsdurchsetzung analysiert und zu-\n"
        "sammengeführt. Außerdem wird auf die Bedeutung von Gleichstellungs- und Antidiskriminierungsdaten \n"
        "eingegangen.\n"
        "Im abschließenden dritten Abschnitt (Kapitel 3) werden Handlungsempfehlungen an Bund, Länder und \n"
        "Kommunen, den Bundesgesetzgeber und an weitere Akteure präsentiert.\n"
        "19Einleitung",
        toc[2].sections[0].text,
    )
    tc.assertEqual(
        [
            "1 Di es umfasst auch Diskriminierungserfahrungen aufgrund der Geschlechtsidentität.",
            "2   Der sachliche Anwendungsbereich des AGG ergibt sich aus den §§ 2 Abs. 1 AGG. Der Schutzbereich betrifft arbeitsrechtliche \n"
            "Sachverhalte im weitesten Sinne (§ 2 Abs. 1 Nr. 1 bis 4 AGG). Darüber hinaus werden öffentlich-rechtliche (§ 2 Abs. 1 Nr. 5 bis 8 AGG) \n"
            "bzw. allgemein-zivilrechtliche Sachverhalte, insbesondere der Zugang und die Versorgung mit Gütern und Dienstleistungen, die der \n"
            "Öffentlichkeit zur Verfügung stehen (§ 2 Abs. 1 Nr. 8 AGG), erfasst.",
        ],
        toc[2].sections[0].footnote,
    )
    # 1.2
    tc.assertEqual(
        "Wie wird Diskriminierung definiert und verstanden?", toc[2].sections[1].name
    )
    tc.assertEqual("19", toc[2].sections[1].start_page)
    tc.assertEqual(
        "1.2  Wie wird Diskriminierung definiert und \n"
        "verstanden?\n"
        "Der Bericht analysiert Benachteiligungen, die über Beschwerden und Beratungsanfragen, über Rechtspre-\n"
        "chung oder Studienergebnisse thematisiert werden. Deshalb soll an dieser Stelle erläutert werden, was aus \n"
        "rechtlicher und insbesondere menschenrechtlicher Sicht, aber auch aus der Sicht Betroffener und aus Sicht \n"
        "der Beratungsstellen unter Diskriminierung verstanden wird. Nicht immer stimmt das, was Menschen all-\n"
        "gemein unter Diskriminierung verstehen und wahrnehmen, überein mit dem, was juristisch – z. B. durch \n"
        "das AGG – unter Benachteiligung verstanden wird.\n"
        "In Deutschland ist der Diskriminierungsschutz in verschiedenen Rechtsnormen3 geregelt. Eine wichtige \n"
        "gesetzliche Grundlage bietet das 2006 in Kraft getretene Allgemeine Gleichbehandlungsgesetz (AGG), das \n"
        "die geschützten Diskriminierungskategorien benennt und verschiedenen Formen von Diskriminierung \n"
        "umfänglich definiert. Dabei verwendet das deutsche Recht den Begriff der Benachteiligung4, während die \n"
        "europäischen Rechtsquellen von Diskriminierung sprechen.\n"
        "Der folgende Dreischritt bietet die wesentlichen Begriffsbausteine und ein rechtliches Prüfschema glei-\n"
        "chermaßen: Eine Diskriminierung ist, wenn Menschen (1) in einer vergleichbaren Situation schlechter \n"
        "behandelt werden, diese Schlechterbehandlung (2) an ein schützenswertes Merkmal anknüpft und (3) kein \n"
        "sachlicher Rechtfertigungsgrund dafür vorliegt.\n"
        "Diskriminierungsformen\n"
        "Jede Form einer weniger günstigen Behandlung ist eine Benachteiligung. Dabei kommt es nicht darauf an, \n"
        "dass die Benachteiligung vorsätzlich durch eine abwertende Haltung oder böswillige Absicht motiviert ist. \n"
        "Entscheidend für die Diskriminierung ist der nachteilige Effekt, der den Betroffenen durch die Ungleich-\n"
        "behandlung entsteht. Dem tragen die Diskriminierungsformen Rechnung, die in §  3 AGG beschrieben \n"
        "werden.\n"
        "Eine unmittelbare Benachteiligung liegt vor, wenn die Ungleichbehandlung direkt an einem der Diskrimi-\n"
        "nierungsmerkmale ansetzt, z. B. bei Stellenausschreibungen mit diskriminierenden Altersgrenzen (Alter), \n"
        "bei Kündigung wegen Schwangerschaft (Geschlecht) oder einer Verweigerung der Mitgliedschaft im Fit-\n"
        "nessstudio wegen der ethnischen Herkunft (rassistische Diskriminierung).\n"
        "Demgegenüber resultieren mittelbare Diskriminierungen aus scheinbar neutralen Kriterien, Praktiken \n"
        "oder Regelungen, die zunächst für alle gleichermaßen gelten. In ihrem Effekt aber wirken sie sich auf be-\n"
        "stimmte Gruppen stärker benachteiligend aus als auf andere. Wenn in Teilzeit Beschäftigte nicht in dem \n"
        "Umfang entlohnt werden, der dem Anteil ihrer Arbeitszeit an der Arbeitszeit vergleichbarer Vollzeitbe-\n"
        "schäftigter entspricht, sondern schlechter bezahlt werden, kann dies ein Indiz für mittelbare Benachteili-\n"
        "gung von Frauen wegen des Geschlechts sein, da in Teilzeitbeschäftigungsverhältnissen überproportional \n"
        "oft Frauen arbeiten.\n"
        "20 Einleitung\n"
        "Das AGG beschreibt die Belästigung als weitere Form der Diskriminierung. Belästigungen sind uner-\n"
        "wünschte Verhaltensweisen, die eine Person wegen eines nach dem AGG geschützten Merkmals ein-\n"
        "schüchtern, beleidigen oder erniedrigen und ein feindliches Umfeld schaffen oder zu schaffen bezwecken. \n"
        "Belästigungen können Teil von Mobbingkontexten sein. Mobbing definiert sich dadurch, dass die würde-\n"
        "verletzenden Handlungen über einen längeren Zeitraum andauern, zielgerichtet und systematisch statt-\n"
        "finden und auf eine Persönlichkeitsverletzung der gemobbten Person abzielen. Mobbing kann an ein AGG-\n"
        "Merkmal anknüpfen, in diesen Fällen können Belästigungen und sexuelle Belästigungen Elemente von \n"
        "Mobbing sein. Mobbing muss allerdings nicht mit AGG-Merkmalen in Zusammenhang stehen, sondern \n"
        "kann beispielsweise auf Spannung in der Arbeitseinheit, Machtkämpfen oder persönlichen Abneigungen \n"
        "beruhen (Antidiskriminierungsstelle des Bundes 2014, S. 55 ff.). Im Gegensatz zu Belästigung ist für den \n"
        "Tatbestand des Mobbings ein Vorsatz erforderlich.\n"
        "Eine spezifische Form der Belästigung ist die sexuelle Belästigung, die durch ein unerwünschtes sexuell \n"
        "bestimmtes Verhalten verursacht wird. Diese Verhaltensweisen können z. B. unangemessene sexuelle An-\n"
        "spielungen, unerwünschte E-Mails mit sexuellem Inhalt, das Verbreiten pornografischen Materials oder \n"
        "unangemessene körperliche Berührungen sein. Die sexuelle Belästigung verletzt die Würde der betroffe-\n"
        "nen Person. Dabei geht es nicht darum, ob die Würdeverletzung beabsichtigt ist. Überwiegend sind Frauen \n"
        "von sexueller Belästigung betroffen. Das Diskriminierungsverbot durch sexuelle Belästigung gilt aber in \n"
        "gleicher Weise auch für Männer, trans* Personen und inter* geschlechtliche Menschen.\n"
        "Schließlich gilt auch die Anweisung zur Benachteiligung als Diskriminierung, wenn beispielsweise ein \n"
        "Geschäftsführer einer Drogeriekette seine Personalverantwortlichen anweist, Bewerbungen von kopf-\n"
        "tuchtragenden Frauen von vornherein abzulehnen.\n"
        "Diskriminierungsmerkmale\n"
        "Im Alltagsverständnis werden viele Abwertungs- und Ungerechtigkeitserfahrungen von Betroffenen als \n"
        "Diskriminierung benannt. Aber nicht jede Ungleichbehandlung ist auch eine Diskriminierung im recht-\n"
        "lichen Sinne. Der juristische Diskriminierungsbegriff grenzt Diskriminierung auf diejenigen Benachteili-\n"
        "gungen ein, die an wesentliche und meist unveränderbare Identitätsmerkmale von Menschen anknüpfen. \n"
        "Diese Merkmale5 sind im Diskriminierungsschutz nicht willkürlich festgelegt, sondern mit historisch ge-\n"
        "wachsenen Machtstrukturen verknüpft. So ist z. B. das Merkmal der ethnischen Herkunft bzw. „Rasse“ eine \n"
        "Kategorie, die nicht ohne Rassismus und Kolonialismus gedacht werden kann.\n"
        "Statt von Merkmalen spricht das AGG in § 1 von den folgenden sechs „Diskriminierungsgründen“: „Rasse“ \n"
        "und ethnische Herkunft, Geschlecht, Religion und/oder Weltanschauung, Behinderung, Alter sowie sexu-\n"
        "elle Identität.\n"
        "Das Merkmal der ethnischen Herkunft oder „Rasse“6 bezieht sich auf Kategorien wie Hautfarbe, äußere Er-\n"
        "scheinung, Sprache oder Einwanderungs- und Fluchtgeschichte. Die Staatsangehörigkeit ist nicht durch \n"
        "das AGG direkt geschützt, kann aber mittelbar als rassistischer Diskriminierungsgrund gewertet werden, \n"
        "21Einleitung\n"
        "wenn beispielsweise ein Wohnungsbesitzer pauschal nicht an Syrer*innen vermieten will. Der Schutzum-\n"
        "fang gegen rassistische Diskriminierungen ist im Vergleich zu den anderen Diskriminierungsgründen aus \n"
        "§ 1 AGG der umfassendste. Er erstreckt sich auf alle Verträge, die den Zugang zu Gütern und Dienstleistun-\n"
        "gen regeln, während dies bei den anderen Merkmalen nur in Bezug auf Verträge der Fall ist, die sog. \n"
        "Massengeschäfte darstellen.\n"
        "Diskriminierungen wegen des Geschlechts beziehen sich auf Frauen und Männer und umfassen Benach-\n"
        "teiligungen wegen Schwangerschaft und Mutterschaft. Trans* Geschlechtlichkeit und inter* Geschlecht-\n"
        "lichkeit als Kategorien von Geschlechtsidentität werden ebenfalls unter den Schutzgrund Geschlecht \n"
        "erfasst.\n"
        "Die Diskriminierungsmerkmale Religion und Weltanschauung sind im AGG zusammengefasst, genießen \n"
        "aber nicht denselben Schutzumfang. Benachteiligungen wegen einer Weltanschauung sind nur im \n"
        "Arbeitsrecht, nicht aber im zivilrechtlichen Bereich verboten.\n"
        "Das AGG verbietet weiterhin Benachteiligungen wegen einer Behinderung. Das Verständnis von Behinde-\n"
        "rung umfasst neben körperlichen Beeinträchtigungen auch chronische Krankheiten und psychische Be-\n"
        "einträchtigungen, beispielsweise HIV-Erkrankungen, Depression oder schweres Rheuma. Da das AGG den \n"
        "Begriff der Behinderung nicht näher definiert, ist dabei neben der Definition aus dem Sozialgesetzbuch \n"
        "auch die Begriffsbestimmung der UN-Behindertenrechtskonvention (UN-BRK) heranzuziehen. Danach \n"
        "zählen zu „den Menschen mit Behinderungen (…) Menschen, die langfristige körperliche, seelische, geistige \n"
        "oder Sinnesbeeinträchtigungen haben, welche sie in Wechselwirkungen mit verschiedenen Barrieren an \n"
        "der vollen, wirksamen und gleichberechtigten Teilhabe an der Gesellschaft hindern können“. An dieser \n"
        "Definition orientiert sich auch das Behindertengleichstellungsgesetz (BGG) aus dem Jahr 2002. Ziel des \n"
        "BGG ist es u. a., „die Benachteiligung von Menschen mit Behinderungen zu beseitigen und zu verhindern \n"
        "(…).“ Die UN-BRK betont, dass Behinderungen durch Barrieren verursacht werden sowie Teilhabe und \n"
        "Nichtdiskriminierung durch den Abbau dieser baulichen, organisationalen und einstellungsbedingten \n"
        "Barrieren befördert wird.\n"
        "Mit dem Diskriminierungsmerkmal Alter ist jedes Lebensalter gemeint, es bezieht also jüngere Menschen \n"
        "wie auch ein hohes Lebensalter mit ein.\n"
        "Schließlich gilt der Schutz vor Diskriminierung auch in Bezug auf die sexuelle Identität, was Benachteili-\n"
        "gungen aufgrund von homosexuellen, bisexuellen oder heterosexuellen Lebensweisen umfasst.\n"
        "Ob eines oder mehrere dieser Merkmale tatsächlich vorliegen oder nur zugeschrieben werden, ist für das \n"
        "Vorliegen einer Diskriminierung nicht wichtig. Zentral für die Beurteilung als Diskriminierung ist es viel-\n"
        "mehr, dass die Betroffenen bestimmten Gruppen zugeordnet werden – unabhängig davon, ob sich diejeni-\n"
        "gen selbst dieser Kategorie zugehörig fühlen.\n"
        "Manche internationale Menschenrechtskonventionen beschränken sich nicht auf die im AGG aufgeführ-\n"
        "ten sechs Diskriminierungsmerkmale. So wird in der Europäischen Grundrechtecharta explizit auch das \n"
        "Merkmal der „sozialen Herkunft“ (Art.  21 GRC) genannt. Die Europäische Menschenrechtskonvention \n"
        "(EMRK) bezieht das Diskriminierungsverbot z. B. auf die politische und sonstige Anschauung, auf das Ver-\n"
        "mögen, auf Geburt oder sonstigen Status (§ 14 EMRK). Die Aufzählung der EMRK ist beispielhaft und offen \n"
        "für weitere Kategorien. Diese Strukturoffenheit spiegelt sich in der Auswahl an Diskriminierungsmerk-\n"
        "malen wider, die die europäischen Mitgliedsstaaten in ihren jeweiligen Antidiskriminierungsgesetzgebun-\n"
        "22 Einleitung\n"
        "gen getroffen haben.7 So ist beispielsweise der soziale Status ein Schutzgrund in einigen Staaten (z. B. Kroa-\n"
        "tien, Spanien, Schweiz), ebenso wie der Personenstand / die Familiensituation (Belgien, Frankreich, Estland) \n"
        "oder die politische Einstellung (z. B. Dänemark, Bulgarien, Italien, Norwegen). Auch im bundesdeutschen \n"
        "Kontext werden die Weiterentwicklungsmöglichkeiten des gesetzlichen Merkmalskatalogs in § 1 AGG dis-\n"
        "kutiert. Dabei stehen insbesondere die Aufnahme der Schutzgründe familiärer Status, sozioökonomischer \n"
        "Status sowie Staatsangehörigkeit in der Diskussion (vgl. Ernst & Young Law GmbH 2019). Dem Landes-\n"
        "Antidiskriminierungsgesetz (LADG) von Berlin liegt beispielsweise ein erweiterter Katalog zu schützender \n"
        "Diskriminierungsmerkmale8 zugrunde, in dem z. B. der soziale Status und chronische Erkrankungen \n"
        "einbezogen werden.\n"
        "Mehrdimensionale und intersektionale Diskriminierung\n"
        "Diskriminierung kann nicht nur an einzelne Merkmale anknüpfen, sondern verschiedene Merkmale kön-\n"
        "nen auch gleichzeitig Anknüpfungspunkte für Diskriminierung sein. Deshalb berücksichtigt der Gesetz-\n"
        "geber mit § 4 AGG auch, dass mehrere der in § 1 genannten Gründe zu Diskriminierung führen können \n"
        "und jeder einzelne Grund einer gesonderten Rechtfertigung bedarf. Man spricht in diesem Fall von Mehr-\n"
        "fachdiskriminierung, mehrdimensionaler oder intersektionaler Diskriminierung, die aber im AGG nicht \n"
        "näher – auch im Hinblick auf die Rechtsfolgen – definiert wird.\n"
        "Einerseits kann eine Person aufgrund unterschiedlicher Zuschreibungen bzw. Merkmale in unterschied-\n"
        "lichen Situationen Diskriminierung erleben. So kann beispielsweise eine behinderte Frau bei der Bewer-\n"
        "bung um eine neue Anstellung wegen ihrer Behinderung schlechtere Zugangschancen am Arbeitsmarkt \n"
        "haben und im Arbeitsverhältnis als Frau schlechter bezahlt werden als Männer im gleichen Arbeitsverhält-\n"
        "nis (Gender Pay Gap). Beide Formen der Diskriminierung sind hierbei getrennt voneinander benenn- und \n"
        "analysierbar, betreffen aber dieselbe Person. Das erste Diskriminierungsrisiko kann alle Menschen mit Be-\n"
        "hinderung unabhängig vom Geschlecht treffen, die zweite Diskriminierungsform stellt ein Risiko für alle \n"
        "Frauen dar, unabhängig von einer etwaigen Behinderung. Hier kann von einer additiven mehrdimen-\n"
        "sionalen Diskriminierung gesprochen werden.\n"
        "Daneben gibt es die intersektionale Diskriminierung. Eine Diskriminierungserfahrung verläuft demnach \n"
        "intersektional, wenn sich verschiedene Merkmale in der Situation überschneiden und qualitativ eine neue \n"
        "Diskriminierungserfahrung hervorbringen (Fredman 2016, S. 7). Wird beispielsweise eine Frau mit Behin-\n"
        "derungen bei der Bewerbung um einen Arbeitsplatz diskriminiert, weil sie behindert ist und man ihr die \n"
        "Arbeit nicht zutraut und gleichzeitig weil sie eine Frau ist und vermutet wird, dass sie bald schwanger wird, \n"
        "handelt es sich um eine intersektionale Diskriminierung. Dabei wirken Geschlecht und Behinderung der-\n"
        "art spezifisch zusammen, dass sie nicht mehr getrennt voneinander zu betrachten sind. Durch diese Be-\n"
        "trachtungsweise kann Spezifisches der Diskriminierungserfahrung herausgestellt (Walgenbach 2012, S. 11) \n"
        "und das Ineinandergreifen verschiedener Machtverhältnisse aufgezeigt werden. Die verschiedenen For-\n"
        "men mehrdimensionaler Diskriminierung sind nicht immer trennscharf voneinander abzugrenzen, bei \n"
        "allen aber geht es um die Komplexität von Diskriminierung (vgl. Baer et al. 2010).\n"
        "23Beratungsanfragen und Problemlagen in unterschiedlichen Lebensbereichen",
        toc[2].sections[1].text,
    )
    tc.assertEqual(
        [
            "3  Di ese Rechtsnormen sind z. B. Art. 3 Abs. 2 und 3 GG, § 33c SGB I, § 7 Abs. 1 BGG, Menschenrechtliche Übereinkommen.",
            "4   Di e Evaluation des AGG schlägt vor, dass der Begriff der Benachteiligung durch den der Diskriminierung ersetzt werden müsse, um \n"
            "einerseits den Zielvorgaben der europäischen Antidiskriminierungsrichtlinien gerecht zu werden sowie andererseits durch präzise \n"
            "Begriffsbestimmungen Rechtssicherheit zu stärken und eine gesellschaftliche Bewusstseinsbildung zu befördern (Antidiskriminie-\n"
            "rungsstelle des Bundes 2016 a, S. 25).",
            "5   Da viele Diskriminierungen sich nicht auf tatsächlich vorhandene Merkmale beziehen, sondern auf Zuschreibungen beruhen, \n"
            "werden diese Diskriminierungsmerkmale auch oft als Dimensionen von Diskriminierung oder Diskriminierungskategorien \n"
            "beschreiben. (Antidiskriminierungsstelle des Bundes 2014, S. 35).",
            "6   § 1 AGG verbietet Benachteiligungen aus Gründen der „Rasse“ oder ethnischen Herkunft. Der hochproblematische Begriff der \n"
            "„Rasse“, wie er auch in Artikel 3 Absatz 3 Satz 1 des Grundgesetzes steht, steht dabei in der Kritik. Der Begriff der „Rasse“ soll nach \n"
            "einem Vorschlag vom Bundesministerium der Justiz und für Verbraucherschutz (BMJV) im Grundgesetz durch die Formulierung \n"
            "„aus rassistischen Gründen“ ersetzt werden. (Antidiskriminierungsstelle des Bundes 2016, S. 38 ff., Cremer 2010).",
            "7   F ür eine Übersicht über die Schutzgründe bzw. Diskriminierungsmerkmale in den Staaten der europäischen Union vgl. European \n"
            "Network of legal experts in gender Equality and non discrimination 2016, S. 108 ff.).",
            "8  § 2 LADG",
        ],
        toc[2].sections[1].footnote,
    )
    tc.assertEqual(
        toc[2].sections[0].footnote + toc[2].sections[1].footnote,
        toc[2].footnote,
    )

    #
    tc.assertEqual(
        "Beratungsanfragen und Problemlagen in unterschiedlichen Lebensbereichen",
        toc[3].name,
    )
    tc.assertEqual("23", toc[3].start_page)

    tc.assertEqual("Inhalt", toc.name)
    tc.assertEqual(10, len(toc.entries))


def test_pdf_bookmark_hierarchy() -> None:
    """Preserve bookmark hierarchy and destination labels without a printed index."""
    writer = PdfWriter()
    for _ in range(3):
        writer.add_blank_page(width=200, height=200)
    parent = writer.add_outline_item(title="1. Introduction", page_number=0)
    writer.add_outline_item(title="1.1\tScope", page_number=1, parent=parent)
    writer.add_outline_item(title="2. Summary", page_number=2)
    stream = BytesIO()
    writer.write(stream)
    (document,) = read_pdf(stream)
    (table,) = document.tables_of_contents
    assert table.name == ""
    assert table[0] is table.entries[0]
    assert (table[0].name, table[0].level, table[0].start_page) == (
        "Introduction",
        "1",
        "1",
    )
    (child,) = table[0].sections
    assert (child.name, child.level, child.start_page) == ("Scope", "1.1", "2")
    assert table[1].name == "Summary"
    assert document_from_dict(document_to_dict(document)).tables_of_contents == [table]


def test_pdf_without_bookmarks() -> None:
    """Leave a blank document without any tables of contents."""
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    stream = BytesIO()
    writer.write(stream)
    (document,) = read_pdf(stream)
    assert document.tables_of_contents == []


def test_pdf_printed_contents() -> None:
    """Exclude nonlisted bookmarks and split nested sections on the same page."""
    writer = PdfWriter()
    for _ in range(5):
        writer.add_blank_page(width=200, height=200)
    writer.add_outline_item(title="Cover", page_number=0)
    writer.add_outline_item(title="Index", page_number=1)
    parent = writer.add_outline_item(title="1. Start", page_number=2)
    writer.add_outline_item(title="1.1 Detail", page_number=2, parent=parent)
    writer.add_outline_item(title="2. End", page_number=3)
    writer.add_outline_item(title="Credits", page_number=4)
    stream = BytesIO()
    writer.write(stream)
    pages = [
        "Cover",
        "Index\n1. Start ... 3\n1.1 Detail ... 3\n2. End ... 4",
        "1. Start\nBody\n1.1 Detail\nMore",
        "2. End\nLast",
        "Credits",
    ]
    units = [
        ContentUnit(number=i, kind="page", text=text) for i, text in enumerate(pages, 1)
    ]
    (table,) = extract_tables_of_contents(PdfReader(stream), units)
    assert table.name == "Index"
    first, last = table.entries
    assert first.text == pages[2]
    assert first.sections[0].text == "1.1 Detail\nMore"
    assert last.text == pages[3]


def test_pdf_wrapped_section_heading() -> None:
    """Start at a hyphenated heading after the page header."""
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    writer.add_outline_item(title="1. Introduction", page_number=0)
    stream = BytesIO()
    writer.write(stream)
    heading = "1. Intro-\nduction\nBody"
    page = ContentUnit(number=1, kind="page", text="Header\n" + heading)
    (table,) = extract_tables_of_contents(PdfReader(stream), [page])
    assert table[0].text == heading


def _tagged_pdf() -> BytesIO:
    """Build a page with a tagged note above a numbered body paragraph."""
    writer = PdfWriter()
    page = writer.add_blank_page(width=200, height=200)
    writer.add_outline_item(title="Start", page_number=0)
    page[NameObject("/Resources")] = DictionaryObject.read_from_stream(
        BytesIO(
            b"<< /Font << /F << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>"
        ),
        writer,
    )
    contents = DecodedStreamObject()
    contents.set_data(
        b"BT /F 10 Tf 10 150 Td (Start) Tj ET "
        b"/P <</MCID 0>> BDC BT /F 10 Tf 10 130 Td (Aside) Tj ET EMC "
        b"BT /F 10 Tf 10 110 Td (1 Main paragraph) Tj ET "
        b"BT /F 10 Tf 10 90 Td (Aside) Tj ET"
    )
    page[NameObject("/Contents")] = writer._add_object(contents)
    writer.root_object[NameObject("/StructTreeRoot")] = DictionaryObject(
        {
            NameObject("/K"): DictionaryObject(
                {
                    NameObject("/S"): NameObject("/Note"),
                    NameObject("/Pg"): page.indirect_reference,
                    NameObject("/K"): NumberObject(0),
                }
            )
        }
    )
    stream = BytesIO()
    writer.write(stream)
    return stream


def test_tagged_note_reuses_page_text_and_operations() -> None:
    """Resolve a separate note without reparsing the page or decoding prefixes."""
    stream = _tagged_pdf()
    with (
        patch.object(
            ContentStream,
            "_parse_content_stream",
            autospec=True,
            side_effect=ContentStream._parse_content_stream,
        ) as parse,
        patch.object(
            PageObject,
            "extract_text",
            autospec=True,
            side_effect=PageObject.extract_text,
        ) as extract,
    ):
        (document,) = read_pdf(stream)

    entry = document.tables_of_contents[0][0]
    tc.assertEqual("Start\n1 Main paragraph\nAside", entry.text)
    tc.assertEqual(["Aside"], entry.footnote)
    parse.assert_called_once()
    extract.assert_called_once()


def test_tagged_note_inside_text_object_preserves_adjacent_text() -> None:
    """Resolve inline boundaries when the font does not flush between strings."""
    writer = PdfWriter(clone_from=_tagged_pdf())
    contents = DecodedStreamObject()
    contents.set_data(
        b"BT /F 10 Tf 10 150 Td (Start) Tj "
        b"/P <</MCID 0>> BDC (Aside) Tj EMC (End) Tj ET"
    )
    writer.pages[0][NameObject("/Contents")] = writer._add_object(contents)
    stream = BytesIO()
    writer.write(stream)
    with patch.object(
        ContentStream,
        "_parse_content_stream",
        autospec=True,
        side_effect=ContentStream._parse_content_stream,
    ) as parse:
        (document,) = read_pdf(stream)

    entry = document.tables_of_contents[0][0]
    tc.assertEqual("StartAsideEnd", document.units[0].text)
    tc.assertEqual("StartEnd", entry.text)
    tc.assertEqual(["Aside"], entry.footnote)
    parse.assert_called_once()


def test_pdf_tagged_note() -> None:
    """Separate an unnumbered note and retain a numbered body paragraph."""
    (document,) = read_pdf(_tagged_pdf())
    entry = document.tables_of_contents[0][0]
    assert entry.text == "Start\n1 Main paragraph\nAside"
    assert entry.footnote == ["Aside"]
    assert document.units[0].text == "Start\nAside\n1 Main paragraph\nAside"
    assert (
        document_from_dict(document_to_dict(document)).tables_of_contents
        == document.tables_of_contents
    )


def test_pdf_table_extraction_1() -> None:
    """Verify the report’s key figures and statement of changes in equity."""
    path = "sharepoint2text/tests/resources/pdf/tables/DHL-Group-Halbjahresbericht-2026.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )

    # Page 1
    expected = [
        ["", "", "H1 2025", "H1 2026", "+/- %", "Q2 2025", "Q2 2026", "+/- %"],
        ["Umsatz", "MIO €", "40.634", "42.787", "5,3", "19.826", "22.367", "12,8"],
        [
            "Ergebnis der betrieblichen Tätigkeit (EBIT)",
            "MIO €",
            "2.799",
            "3.335",
            "19,1",
            "1.429",
            "1.858",
            "30,0",
        ],
        ["Umsatzrendite1", "%", "6,9", "7,8", "-", "7,2", "8,3", "-"],
        [
            "ROIC (Return on Invested Capital, Kapitalrendite)",
            "%",
            "13,8",
            "14,9",
            "-",
            "-",
            "-",
            "-",
        ],
        [
            "Konzernperiodenergebnis2",
            "MIO €",
            "1.602",
            "1.818",
            "13,5",
            "815",
            "1.010",
            "23,9",
        ],
        [
            "Free Cashflow ohne Akquisitionen und Desinvestitionen",
            "MIO €",
            "1.061",
            "1.776",
            "67,4",
            "329",
            "569",
            "72,8",
        ],
        ["Nettofinanzverschuldung3", "MIO €", "21.516", "22.724", "5,6", "-", "-", "-"],
        ["Ergebnis je Aktie4", "€", "1,40", "1,63", "16,7", "0,72", "0,91", "26,9"],
        ["Anzahl der Beschäftigten5", None, "573.100", "576.627", "0,6", "-", "-", "-"],
    ]
    tc.assertEqual(1, len(pdf.units[0].tables))
    table = pdf.units[0].tables[0]
    tc.assertEqual("Ausgewählte Kennzahlen", table.caption)
    tc.assertEqual((10, 8), table.dimensions)
    tc.assertEqual(expected, table.rows)
    tc.assertIs(table, next(pdf.iter_tables()))

    # Page 3
    expected = [
        ["", "", "", "Andere Rücklagen", "", "", "", "", "", ""],
        [
            "MIO €",
            "Gezeichnetes Kapital",
            "Kapitalrücklage",
            "Hedge-Rücklagen",
            "Eigenkapitalinstrumente ohne Umgliederung",
            "Währungsumrechnungsrücklage",
            "Gewinnrücklagen",
            "Aktionären der Deutsche Post AG zuzuordnendes Eigenkapital",
            "Nicht beherrschende Anteile",
            "Eigenkapital gesamt",
        ],
        ["Textziffer", "14", "15", None, None, None, "15", None, None, None],
        [
            "Stand 1. Januar 2025",
            "1.153",
            "3.635",
            "106",
            "-19",
            "-551",
            "19.468",
            "23.793",
            "417",
            "24.210",
        ],
        [
            "Dividende",
            None,
            None,
            None,
            None,
            None,
            "-2.123",
            "-2.123",
            "-19",
            "-2.142",
        ],
        [
            "Transaktionen mit nicht beherrschenden Anteilen",
            None,
            None,
            "0",
            "0",
            "0",
            "15",
            "15",
            "-15",
            "0",
        ],
        [
            "Konsolidierungskreisbedingte Veränderung der nicht beherrschenden Anteile",
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            "11",
            "11",
        ],
        [
            "Kapitalerhöhung/-herabsetzung",
            "-21",
            "-15",
            None,
            None,
            None,
            "-1.026",
            "-1.063",
            "1",
            "-1.062",
        ],
        [
            "Inflationsanpassungen gemäß IAS 29",
            None,
            None,
            None,
            None,
            None,
            "21",
            "21",
            "0",
            "21",
        ],
        [None, None, None, None, None, None, None, "-3.150", "-22", "-3.172"],
        ["Gesamtergebnis", None, None, None, None, None, None, None, None, None],
        [
            "Konzernperiodenergebnis",
            None,
            None,
            None,
            None,
            None,
            "1.602",
            "1.602",
            "87",
            "1.689",
        ],
        [
            "Währungsumrechnungsdifferenzen",
            None,
            None,
            None,
            None,
            "-1.765",
            None,
            "-1.765",
            "-44",
            "-1.809",
        ],
        [
            "Veränderung durch Neubewertungen der Nettopensionsrückstellungen",
            None,
            None,
            None,
            None,
            None,
            "184",
            "184",
            "0",
            "184",
        ],
        ["Übrige Veränderungen", None, None, "-23", "1", None, "-1", "-22", "0", "-22"],
        [None, None, None, None, None, None, None, "-1", "43", "42"],
        [
            "Stand 30. Juni 2025",
            "1.132",
            "3.620",
            "83",
            "-18",
            "-2.315",
            "18.139",
            "20.641",
            "438",
            "21.080",
        ],
        [
            "Stand 1. Januar 2026",
            "1.119",
            "3.690",
            "75",
            "-14",
            "-2.416",
            "19.773",
            "22.227",
            "396",
            "22.623",
        ],
        ["Anpassung", None, None, None, None, None, "-5", "-5", None, "-5"],
        [
            "Angepasster Stand 1. Januar 2026",
            "1.119",
            "3.690",
            "75",
            "-14",
            "-2.416",
            "19.768",
            "22.221",
            "396",
            "22.617",
        ],
        [
            "Dividende",
            None,
            None,
            None,
            None,
            None,
            "-2.117",
            "-2.117",
            "-17",
            "-2.134",
        ],
        [
            "Transaktionen mit nicht beherrschenden Anteilen",
            None,
            None,
            "0",
            "0",
            "1",
            "43",
            "44",
            "-3",
            "41",
        ],
        [
            "Kapitalerhöhung/-herabsetzung",
            "-9",
            "-17",
            None,
            None,
            None,
            "-173",
            "-199",
            "1",
            "-198",
        ],
        [
            "Inflationsanpassungen gemäß IAS 29",
            None,
            None,
            None,
            None,
            None,
            "25",
            "25",
            "0",
            "25",
        ],
        [None, None, None, None, None, None, None, "-2.246", "-19", "-2.265"],
        ["Gesamtergebnis", None, None, None, None, None, None, None, None, None],
        [
            "Konzernperiodenergebnis",
            None,
            None,
            None,
            None,
            None,
            "1.818",
            "1.818",
            "135",
            "1.953",
        ],
        [
            "Währungsumrechnungsdifferenzen",
            None,
            None,
            None,
            None,
            "502",
            None,
            "502",
            "16",
            "518",
        ],
        [
            "Veränderung durch Neubewertungen der Nettopensionsrückstellungen",
            None,
            None,
            None,
            None,
            None,
            "43",
            "43",
            "0",
            "43",
        ],
        ["Übrige Veränderungen", None, None, "-50", "-3", None, "0", "-53", "0", "-53"],
        [None, None, None, None, None, None, None, "2.310", "151", "2.461"],
        [
            "Stand 30. Juni 2026",
            "1.110",
            "3.673",
            "25",
            "-17",
            "-1.913",
            "19.407",
            "22.285",
            "528",
            "22.813",
        ],
    ]
    tc.assertEqual(3, len(pdf.units))
    tc.assertEqual(1, len(pdf.units[-1].tables))
    table = pdf.units[-1].tables[0]
    tc.assertEqual("Eigenkapitalveränderungsrechnung", table.caption)
    tc.assertEqual("1. Januar bis 30. Juni", table.name)
    tc.assertEqual((32, 10), table.dimensions)
    tc.assertEqual(expected, table.rows)


def test_pdf_table_extraction_2() -> None:
    """Verify the field labels, choices and blank entries of the family arrival form."""
    path = "sharepoint2text/tests/resources/pdf/tables/formulaire_notification_arrivee_famille.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(1, len(pdf.units[0].tables))
    table = pdf.units[0].tables[0]
    tc.assertEqual(
        "NOTIFICATION D’ARRIVEE EN FRANCE D’UN MEMBRE DE FAMILLE (2 ex.)", table.caption
    )
    tc.assertEqual((22, 7), table.dimensions)
    expected = [
        [
            "Ambassade",
            "Consulat",
            "Organisation internationale",
            "Délégation permanente",
        ],
        ["Pays/Organisme", None, "Ville", None],
        ["Titulaire", "M. Mme Mlle", "Carte n°", None],
        ["Nom de naissance", None, "Prénoms", None],
        ["Nom marital", None, "Nationalité", None],
        [
            "Membre de famille (actes de naissance, mariage, fiche état civil 137P+ photo)",
            "Titre",
            "M. Mme Mlle",
        ],
        [
            "Conjoint Parent Beau-parent Enfant – 21 ans",
            "Possède-t-il la double nationalité française ?",
            "OUI NON",
        ],
        ["Nom de naissance", None, "Prénoms", None],
        ["Nom marital", None, "Né(e) le", None],
        ["Lieu de naissance", None, "Pays", None],
        ["Nationalité", None, "Acquise par", "Filiation Mariage Naturalisation"],
        ["Date du mariage", None, "Lieu du mariage", None],
        [
            "Arrivée en France le",
            None,
            "Enfant + 18 ans: attestation de prise en charge signée par le titulaire",
        ],
        ["Passeport", "diplomatique", "de service", "officiel", "ordinaire", "Visa"],
        [
            "Autre",
            "Carte Nationale Identité.",
            "Carte de résident",
            "Type",
            "«D»",
            "«C»",
            "Autre",
        ],
        ["Numéro", None, "Délivré à", None],
        ["Délivré à", None, "Le", None],
        ["Le", None, "Valable jusqu’au", None, None],
        [None, None, "Photographie récente Format 35x40"],
        ["Signature du titulaire", "Signature du Chef de mission et cachet"],
        ["Fait à", None, "Le", None],
        ["Cadre réservé au Protocole", "Carte n°", "Enregistrée le"],
    ]
    tc.assertEqual(expected, table.rows)


def test_pdf_table_extraction_3() -> None:
    """Verify one committee, qualifications and equity table on each respective page."""
    path = "sharepoint2text/tests/resources/pdf/tables/microsoft_d908201ddef14a1.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(3, len(pdf.units))

    tc.assertEqual(1, len(pdf.units[0].tables))
    committees = pdf.units[0].tables[0]
    tc.assertIsNone(committees.caption)
    tc.assertEqual((14, 5), committees.dimensions)
    tc.assertEqual(
        [
            [
                "Director",
                "Audit",
                "Compensation",
                "Environmental, Social, and Public Policy",
                "Governance and Nominating",
            ],
            ["Reid G. Hoffman", None, None, "Member", None],
            ["Hugh F. Johnston", "Chair, Financial Expert", None, None, None],
            ["Teri L. List", "Financial Expert and Member", None, None, "Member"],
            ["Catherine MacGregor", None, "Member", "Member", None],
            ["Mark A. L. Mason", None, None, None, "Member"],
            ["Satya Nadella", None, None, None, None],
            ["Sandra E. Peterson", None, "Member", None, "Chair"],
            ["Penny S. Pritzker", None, None, "Chair", None],
            [
                "Carlos A. Rodriguez*",
                "Financial Expert and Member",
                "Chair",
                None,
                None,
            ],
            ["Charles W. Scharf", None, "Member", None, "Member"],
            ["John W. Stanton", "Member", None, "Member", None],
            ["Emma N. Walmsley", None, "Member", "Member", None],
            ["Number of meetings in fiscal year 2025", "8", "5", "4", "4"],
        ],
        committees.rows,
    )

    tc.assertEqual(1, len(pdf.units[1].tables))
    qualifications = pdf.units[1].tables[0]
    tc.assertIsNone(qualifications.caption)
    tc.assertEqual((8, 13), qualifications.dimensions)
    tc.assertEqual(
        [
            [
                "Qualifications and Expertise",
                "Hoffman",
                "Johnston",
                "List",
                "MacGregor",
                "Mason",
                "Nadella",
                "Peterson",
                "Pritzker",
                "Rainey",
                "Scharf",
                "Stanton",
                "Walmsley",
            ],
            [
                "Board Diversity Representation of gender, ethnic, or other perspectives that expand the Board’s understanding of the needs and viewpoint of our customers, partners, employees, governments, and other stakeholders worldwide.",
                None,
                None,
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                None,
                None,
                None,
                "✓",
            ],
            [
                "Financial Leadership of a financial firm or management of the finance function of an enterprise, resulting in proficiency in complex financial management, capital allocation, and financial reporting processes.",
                None,
                "✓",
                "✓",
                None,
                "✓",
                None,
                None,
                None,
                "✓",
                "✓",
                "✓",
                None,
            ],
            [
                "Global Business Experience driving business success in markets around the world, with an understanding of diverse business environments, economic conditions, cultures, and regulatory frameworks, and a broad perspective on global market opportunities.",
                None,
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
            ],
            [
                "Leadership Extended leadership experience for a significant enterprise, resulting in a practical understanding of organizations, processes, strategic planning, and risk management. Demonstrated strengths in developing talent, planning succession, and driving change and long-term growth.",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
            ],
            [
                "Mergers and Acquisitions A history of leading growth through acquisitions and other business combinations, with the ability to assess “build or buy” decisions, analyze the fit of a target with a company’s strategy and culture, accurately value transactions, and evaluate operational integration plans.",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
                "✓",
            ],
            [
                "Sales and Marketing Experience developing strategies to grow sales and market share, build brand awareness and equity, and enhance enterprise reputation.",
                None,
                None,
                "✓",
                "✓",
                None,
                "✓",
                "✓",
                None,
                None,
                "✓",
                None,
                "✓",
            ],
            [
                "Technology A significant background working in technology, resulting in knowledge of how to anticipate technological trends, innovate through disruptive technologies like artificial intelligence, extend or create new business models, or oversee complex risks like cybersecurity.",
                "✓",
                None,
                None,
                None,
                None,
                "✓",
                "✓",
                None,
                None,
                "✓",
                "✓",
                None,
            ],
        ],
        qualifications.rows,
    )

    tc.assertEqual(1, len(pdf.units[2].tables))
    awards = pdf.units[2].tables[0]
    tc.assertEqual("Stock Awards", awards.caption)
    tc.assertEqual((33, 6), awards.dimensions)
    tc.assertEqual(
        [
            [
                "Named Executive",
                "Award Date",
                "Number of Shares or Units of Stock That Have Not Vested1 (#)",
                "Market Value of Shares or Units of Stock That Have Not Vested2 ($)",
                "Equity Incentive Plan Awards: Number of Unearned Shares, Units or Other Rights That Have Not Vested3 (#)",
                "Equity Incentive Plan Awards: Market or Payout Value of Unearned Shares, Units, or Other Rights That Have Not Vested2 ($)",
            ],
            ["Satya Nadella", "9/19/2022", "308,8704", "153,635,027", None, None],
            [None, "9/19/2023", None, None, "305,100", "151,759,791"],
            [None, "9/16/2024", None, None, "119,865", "59,622,050"],
            ["Amy E. Hood", "9/13/2021", "3,624", "1,802,614", None, None],
            [None, "9/19/2022", "12,550", "6,242,496", None, None],
            [None, "9/19/2022", "54,0534", "26,886,503", None, None],
            [None, "9/18/2023", "16,686", "8,299,783", None, None],
            [None, "9/18/2023", None, None, "53,394", "26,558,710"],
            [None, "9/16/2024", "23,374", "11,626,461", None, None],
            [None, "9/16/2024", None, None, "23,373", "11,625,964"],
            ["Judson B. Althoff", "9/13/2021", "2,609", "1,297,743", None, None],
            [None, "9/19/2022", "10,499", "5,222,308", None, None],
            [None, "9/19/2022", "45,2204", "22,492,880", None, None],
            [None, "9/18/2023", "15,866", "7,891,907", None, None],
            [None, "9/18/2023", None, None, "50,772", "25,254,501"],
            [None, "9/16/2024", "23,374", "11,626,461", None, None],
            [None, "9/16/2024", None, None, "23,373", "11,625,964"],
            ["Takeshi Numoto", "9/14/2020", "4045", "200,954", None, None],
            [None, "9/13/2021", "1,155", "574,509", None, None],
            [None, "9/19/2022", "3,999", "1,989,143", None, None],
            [None, "9/19/2022", "17,2234", "8,566,892", None, None],
            [None, "9/18/2023", "6,770", "3,367,466", None, None],
            [None, "9/18/2023", None, None, "21,666", "10,776,885"],
            [None, "9/16/2024", "8,511", "4,233,457", None, None],
            [None, "9/16/2024", None, None, "8,511", "4,233,457"],
            ["Bradford L. Smith", "9/13/2021", "3,210", "1,596,686", None, None],
            [None, "9/19/2022", "11,116", "5,529,210", None, None],
            [None, "9/19/2022", "47,8774", "23,814,499", None, None],
            [None, "9/18/2023", "14,779", "7,351,222", None, None],
            [None, "9/18/2023", None, None, "47,292", "23,523,514"],
            [None, "9/16/2024", "23,374", "11,626,461", None, None],
            [None, "9/16/2024", None, None, "23,373", "11,625,964"],
        ],
        awards.rows,
    )
    tc.assertEqual([committees, qualifications, awards], list(pdf.iter_tables()))


def test_pdf_table_extraction_4() -> None:
    """Verify every cell of the TrickCatcher comparison and ablation tables."""
    path = "sharepoint2text/tests/resources/pdf/tables/2025.acl-long.20.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(2, len(pdf.units))
    tc.assertEqual(1, len(pdf.units[0].tables))
    table = pdf.units[0].tables[0]
    tc.assertIsNone(table.name)
    tc.assertEqual(
        "Table 1: (RQ1) Effectiveness of different methods in detecting bugs in plausible programs. "
        "k denotes the number of generated program variants. R, P, and F denote recall, precision, "
        "and F1 score. Bold numbers indicate the best F1 scores. Overall, TrickCatcher shows the "
        "best effectiveness in detecting bugs in both human-written and AI-generated plausible programs.",
        table.caption,
    )
    tc.assertEqual((17, 11), table.dimensions)
    # fmt: off
    expected = [
        ["", "k", "TrickyBugs (C++)", "", "", "TrickyBugs (Python)", "", "", "EvalPlus", "", ""],
        ["", "", "R", "P", "F", "R", "P", "F", "R", "P", "F"],
        ["CHAT", "-", "3.78", "6.31", "4.27", "3.77", "8.85", "5.29", "1.21", "8.28", "2.12"],
        ["APR", "-", "16.46", "34.58", "22.30", "10.20", "36.64", "15.96", "41.39", "49.97", "45.28"],
        ["DPP", "2", "20.96", "26.37", "23.35", "32.54", "40.79", "36.20", "23.36", "53.54", "32.52"],
        [None, "4", "19.46", "32.22", "24.27", "28.72", "46.32", "35.46", "23.01", "61.16", "33.45"],
        [None, "6", "17.68", "41.60", "24.81", "26.17", "53.03", "35.05", "22.80", "72.71", "34.71"],
        [None, "8", "16.31", "53.09", "24.95", "24.41", "62.02", "35.03", "22.55", "80.51", "35.23"],
        [None, "10", "15.50", "60.80", "24.71", "23.22", "70.26", "34.90", "22.29", "90.36", "35.76"],
        ["TrickCatcher", "2", "25.06", "69.91", "36.90", "23.74", "78.95", "36.51", "32.78", "85.09", "47.33"],
        [None, "4", "27.74", "69.69", "39.68", "27.17", "77.81", "40.28", "35.35", "84.41", "49.83"],
        [None, "6", "28.65", "69.45", "40.57", "28.69", "77.81", "41.92", "36.32", "83.85", "50.69"],
        [None, "8", "29.19", "69.34", "41.09", "29.09", "77.81", "42.35", "36.90", "83.38", "51.16"],
        [None, "10", "29.38", "69.57", "41.31", "29.09", "77.81", "42.35", "37.14", "83.14", "51.34"],
        ["Improvement", "Average", "55.73% ↑", "62.54% ↑", "63.44% ↑", "2.01% ↑", "43.23% ↑", "15.16% ↑", "56.56% ↑", "17.19% ↑", "45.83% ↑"],
        [None, "Best vs. Best", "80.13% ↑", "31.04% ↑", "65.57% ↑", "10.61% ↓", "90.76% ↑", "16.99% ↑", "66.62% ↑", "7.99% ↓", "43.57% ↑"],
        [None, "Worst vs. Worst", "19.56% ↑", "165.11% ↑", "58.03% ↑", "2.24% ↑", "12.37% ↑", "4.61% ↑", "40.33% ↑", "58.93% ↑", "45.50% ↑"],
    ]
    # fmt: on
    tc.assertEqual(expected, table.rows)

    tc.assertEqual(1, len(pdf.units[1].tables))
    ablation = pdf.units[1].tables[0]
    tc.assertIsNone(ablation.name)
    tc.assertEqual(
        "Table 2: (RQ3) Results of ablation study. “PG”, “IG”, and “DT” represent different ways "
        "to perform program variant generation, input generation, and differential testing, "
        "respectively. “R”, “P”, and “F” represent recall, precision, and F1 score, respectively.",
        ablation.caption,
    )
    tc.assertEqual((8, 19), ablation.dimensions)
    # fmt: off
    expected_ablation = [
        ["Pattern", "PG", "IG", "DT", "k=2", "", "", "k=4", "", "", "k=6", "", "", "k=8", "", "", "k=10", "", ""],
        ["", "", "", "", "R", "P", "F", "R", "P", "F", "R", "P", "F", "R", "P", "F", "R", "P", "F"],
        ["1", "Basic", "Basic", "Basic", ".21", ".26", ".23", ".19", ".32", ".24", ".18", ".42", ".25", ".16", ".53", ".25", ".16", ".61", ".25"],
        ["2", "Filtered", "Basic", "Basic", ".20", ".27", ".23", ".19", ".34", ".24", ".17", ".45", ".25", ".16", ".50", ".25", ".16", ".48", ".24"],
        ["3", "Filtered", "Basic", "Ours", ".23", ".60", ".33", ".22", ".59", ".32", ".22", ".59", ".32", ".22", ".59", ".32", ".22", ".59", ".32"],
        ["4", "Ours", "Basic", "Ours", ".22", ".48", ".30", ".24", ".47", ".32", ".24", ".47", ".32", ".25", ".47", ".32", ".25", ".47", ".32"],
        ["5", "Filtered", "Ours", "Ours", ".26", ".76", ".38", ".26", ".76", ".38", ".26", ".76", ".38", ".26", ".76", ".38", ".26", ".76", ".38"],
        ["6", "Ours", "Ours", "Ours", ".25", ".70", ".37", ".28", ".70", ".40", ".29", ".69", ".41", ".29", ".69", ".41", ".29", ".70", ".41"],
    ]
    # fmt: on
    tc.assertEqual(expected_ablation, ablation.rows)
    tc.assertEqual([table, ablation], list(pdf.iter_tables()))


def test_pdf_table_extraction_5() -> None:
    """Verify all migration and national accounts tables in the Datenreport."""
    path = "sharepoint2text/tests/resources/pdf/tables/datenreport-2021.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(2, len(pdf.units))
    tc.assertEqual(1, len(pdf.units[0].tables))
    population = pdf.units[0].tables[0]
    tc.assertIsNone(population.name)
    tc.assertEqual("u Tab 1 Bevölkerung nach Migrationsstatus 2019", population.caption)
    tc.assertEqual((16, 7), population.dimensions)
    # fmt: off
    tc.assertEqual([
        ["", "Mit Migrationshintergrund", "", "", "", "", "Ohne Migrationshintergrund"],
        ["", "insgesamt", "Ausländer/-innen", "", "Deutsche", "", ""],
        ["", "", "mit eigener", "ohne eigene", "mit eigener", "ohne eigene", ""],
        ["", "", "Migrationserfahrung", "", "", "", ""],
        ["Anzahl in 1 000", "21 246", "8 556", "1 564", "5 125", "6 000", "60 603"],
        ["Anteil an der Gesamtbevölkerung in %", "26,0", "10,5", "1,9", "6,3", "7,3", "74,0"],
        ["Durchschnittsalter in Jahren", "35,6", "40,6", "23,6", "50,7", "18,7", "47,3"],
        ["Mittlere Aufenthaltsdauer in Jahren", "19,8", "16,0", "X", "29,5", "X", "X"],
        ["Durchschnittliche Haushaltsgröße in Personen", "3,2", "3,0", "3,6", "2,7", "3,7", "2,5"],
        ["Anteile der … in %", None, None, None, None, None, None],
        ["Frauen", "48,9", "47,5", "45,5", "52,4", "48,8", "51,1"],
        ["unter 15-Jährigen", "20,8", "9,2", "36,2", "1,9", "49,6", "11,2"],
        ["über 65-Jährigen", "9,7", "10,6", "1,7", "21,1", "1,0", "24,9"],
        ["Ledigen", "48,2", "34,9", "71,2", "19,3", "85,7", "39,5"],
        ["Verheirateten", "42,9", "54,6", "24,4", "65,0", "12,2", "45,5"],
        ["in einer Familie Lebenden (als Eltern oder Kinder)", "63,3", "53,6", "80,4", "47,7", "85,9", "43,1"],
    ], population.rows)
    # fmt: on

    tc.assertEqual(2, len(pdf.units[1].tables))
    sectors = pdf.units[1].tables[0]
    tc.assertIsNone(sectors.name)
    tc.assertEqual(
        "u Tab 1 Ergebnisse der Entstehungsrechnung nach Wirtschaftsbereichen 2019",
        sectors.caption,
    )
    tc.assertEqual((27, 4), sectors.dimensions)
    # fmt: off
    tc.assertEqual([
        ["", "Produktionswert", "Vorleistungen", "Bruttowertschöpfung"],
        [None, "in jeweiligen Preisen, in Milliarden Euro", None, None],
        ["Land- und Forstwirtschaft, Fischerei", "60,4", "35,5", "24,9"],
        ["Produzierendes Gewerbe ohne Baugewerbe", "2 163,0", "1 408,8", "754,2"],
        ["\uf039 Verarbeitendes Gewerbe", "1 932,0", "1 272,8", "659,2"],
        ["Baugewerbe", "368,5", "201,7", "166,8"],
        ["Handel, Verkehr, Gastgewerbe", "1 021,3", "520,5", "500,8"],
        ["Information und Kommunikation", "308,2", "155,0", "153,2"],
        ["Finanz- und Versicherungsdienstleister", "267,2", "150,3", "116,9"],
        ["Grundstücks- und Wohnungswesen", "440,8", "113,5", "327,2"],
        ["Unternehmensdienstleister", "643,9", "282,6", "361,3"],
        ["Öffentliche Dienstleister, Erziehung, Gesundheit", "856,3", "274,7", "581,6"],
        ["Sonstige Dienstleister", "175,4", "56,1", "119,2"],
        ["Alle Wirtschaftsbereiche", "6 304,8", "3 198,7", "3 106,2"],
        ["preisbereinigt, verkettet, Veränderung zum Vorjahr in %", None, None, None],
        ["Land- und Forstwirtschaft, Fischerei", "4,1", "4,3", "3,7"],
        ["Produzierendes Gewerbe ohne Baugewerbe", "– 4,2", "– 4,5", "– 3,6"],
        ["\uf039 Verarbeitendes Gewerbe", "– 4,1", "– 4,5", "– 3,5"],
        ["Baugewerbe", "3,4", "3,3", "3,5"],
        ["Handel, Verkehr, Gastgewerbe", "1,8", "1,5", "2,1"],
        ["Information und Kommunikation", "2,8", "1,9", "3,8"],
        ["Finanz- und Versicherungsdienstleister", "1,3", "0,7", "2,0"],
        ["Grundstücks- und Wohnungswesen", "0,7", "– 0,4", "1,0"],
        ["Unternehmensdienstleister", "0,8", "0,7", "0,9"],
        ["Öffentliche Dienstleister, Erziehung, Gesundheit", "2,1", "2,9", "1,6"],
        ["Sonstige Dienstleister", "1,0", "0,8", "1,1"],
        ["Alle Wirtschaftsbereiche", "– 0,4", "– 1,2", "0,4"],
    ], sectors.rows)
    # fmt: on

    gdp = pdf.units[1].tables[1]
    tc.assertIsNone(gdp.name)
    tc.assertEqual(
        "u Tab 2 Ableitung des Bruttoinlandsprodukts, in jeweiligen Preisen — in Milliarden Euro",
        gdp.caption,
    )
    tc.assertEqual((7, 5), gdp.dimensions)
    tc.assertEqual(
        [
            ["", "2016", "2017", "2018", "2019"],
            ["Produktionswert", "5 744,5", "6 015,1", "6 227,9", "6 304,8"],
            ["– Vorleistungen", "2 922,0", "3 078,4", "3 203,4", "3 198,7"],
            ["= Bruttowertschöpfung", "2 822,4", "2 936,7", "3 024,4", "3 106,2"],
            ["+ Gütersteuern", "319,1", "330,0", "339,6", "350,9"],
            ["– Gütersubventionen", "6,8", "6,8", "7,6", "8,0"],
            ["= Bruttoinlandsprodukt", "3 134,7", "3 259,9", "3 356,4", "3 449,1"],
        ],
        gdp.rows,
    )
    tc.assertEqual([population, sectors, gdp], list(pdf.iter_tables()))


def test_pdf_table_extraction_6() -> None:
    """Verify both fiscal years and every cell of Siemens' cash conversion table."""
    path = "sharepoint2text/tests/resources/pdf/tables/Siemens-Annual-Report-2024.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(1, len(pdf.units))
    tc.assertEqual(1, len(pdf.units[0].tables))
    table = pdf.units[0].tables[0]
    tc.assertIsNone(table.name)
    tc.assertEqual("Cash conversion rate", table.caption)
    tc.assertEqual((7, 7), table.dimensions)
    # fmt: off
    tc.assertEqual([
        ["", "Fiscal year 2024", "", "", "Fiscal year 2023", "", ""],
        ["(in millions of €)", "Continuing operations", "Discontinued operations", "Continuing and discontinued operations",
         "Continuing operations", "Discontinued operations", "Continuing and discontinued operations"],
        ["Cash flows from operating activities", "11,814", "(149)", "11,665", "12,293", "(54)", "12,239"],
        ["Additions to intangible assets and property, plant and equipment", "(2,088)", "(84)", "(2,172)", "(2,146)", "(72)", "(2,218)"],
        ["(I) Free cash flow", "9,726", "(233)", "9,494", "10,146", "(126)", "10,021"],
        ["(II) Net income", None, None, "8,992", None, None, "8,529"],
        ["(I) / (II) Cash conversion rate", None, None, "1.06", None, None, "1.17"],
    ], table.rows)
    # fmt: on
    tc.assertEqual([table], list(pdf.iter_tables()))


def test_pdf_table_extraction_7() -> None:
    """Verify every cell of the FedEx Freight operating results and statistics."""
    path = "sharepoint2text/tests/resources/pdf/tables/fedex-Annual-Report.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(1, len(pdf.units))
    tc.assertEqual(1, len(pdf.units[0].tables))
    table = pdf.units[0].tables[0]
    tc.assertIsNone(table.name)
    tc.assertIsNone(table.caption)
    tc.assertEqual((31, 6), table.dimensions)
    # fmt: off
    tc.assertEqual([
        ["", "", "", "", "Percent of Revenue", ""],
        ["", "2025", "2024", "Percent Change", "2025", "2024"],
        ["Revenue", "$ 8,892", "$ 9,429", "(6)", "100.0 %", "100.0 %"],
        ["Operating expenses:", None, None, None, None, None],
        ["Salaries and employee benefits", "3,865", "3,923", "(1)", "43.5", "41.6"],
        ["Purchased transportation", "807", "877", "(8)", "9.1", "9.3"],
        ["Rentals", "287", "280", "3", "3.2", "3.0"],
        ["Depreciation and amortization", "416", "404", "3", "4.7", "4.3"],
        ["Fuel", "457", "571", "(20)", "5.1", "6.0"],
        ["Maintenance and repairs", "332", "330", "1", "3.7", "3.5"],
        ["Intercompany charges", "573", "543", "6", "6.5", "5.8"],
        ["Other", "666", "680", "(2)", "7.5", "7.2"],
        ["Total operating expenses", "7,403", "7,608", "(3)", "83.3 %", "80.7 %"],
        ["Operating income", "$ 1,489", "$ 1,821", "(18)", None, None],
        ["Operating margin", "16.7%", "19.3%", "(260) bp", None, None],
        ["Average daily shipments (in thousands):", None, None, None, None, None],
        ["Priority", "61.8", "64.9", "(5)", None, None],
        ["Economy", "28.3", "29.1", "(3)", None, None],
        ["Total average daily shipments", "90.1", "94.0", "(4)", None, None],
        ["Weight per shipment (pounds):", None, None, None, None, None],
        ["Priority", "941", "977", "(4)", None, None],
        ["Economy", "873", "878", "(1)", None, None],
        ["Composite weight per shipment", "920", "946", "(3)", None, None],
        ["Revenue per shipment:", None, None, None, None, None],
        ["Priority", "$ 358.84", "$ 361.38", "(1)", None, None],
        ["Economy", "405.53", "411.25", "(1)", None, None],
        ["Composite revenue per shipment", "$ 373.52", "$ 376.81", "(1)", None, None],
        ["Revenue per hundredweight:", None, None, None, None, None],
        ["Priority", "$ 38.13", "$ 36.98", "3", None, None],
        ["Economy", "46.46", "46.86", "(1)", None, None],
        ["Composite revenue per hundredweight", "$ 40.61", "$ 39.82", "2", None, None],
    ], table.rows)
    # fmt: on
    tc.assertEqual([table], list(pdf.iter_tables()))


def test_pdf_table_extraction_8() -> None:
    """Verify the GRC table with wrapped cells and a two-line caption below it."""
    path = "sharepoint2text/tests/resources/pdf/tables/GRC-Leitlinien-2015-Kompakt.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(1, len(pdf.units))
    tc.assertEqual(1, len(pdf.units[0].tables))
    table = pdf.units[0].tables[0]
    tc.assertIsNone(table.name)
    tc.assertEqual(
        "Tabelle 1.2.: Empfehlungen für die Größenwahl von Endotrachealtuben mit und ohne Cuff "
        "bei Kindern (innerer Durchmesser in Millimetern)",
        table.caption,
    )
    tc.assertEqual((6, 3), table.dimensions)
    # fmt: off
    tc.assertEqual([
        ["", "Ohne Cuff", "Mit Cuff"],
        ["Frühgeborene", "Gestationsalter in Wochen/10", "nicht verwendet"],
        ["Reife Neugeborene", "3,5", "in der Regel nicht verwendet"],
        ["Säuglinge", "3,5–4,0", "3,0–3,5"],
        ["Kinder 1–2 Jahre", "4,0–4,5", "3,5–4,0"],
        ["Kinder > 2 Jahre", "Alter/4+4", "Alter/4+3,5"],
    ], table.rows)
    # fmt: on
    tc.assertEqual([table], list(pdf.iter_tables()))


def test_pdf_table_extraction_9() -> None:
    """Verify both DPDHL guidance tables in left-to-right reading order."""
    path = "sharepoint2text/tests/resources/pdf/tables/DPDHL-Presentation-Q1-2022.pdf"
    pdf: ExtractedDocument = next(
        read_pdf(file_like=read_file_to_file_like(path=path), path=path)
    )
    tc.assertEqual(1, len(pdf.units))
    tc.assertEqual(2, len(pdf.units[0].tables))

    annual = pdf.units[0].tables[0]
    tc.assertIsNone(annual.name)
    tc.assertEqual("in € bn", annual.caption)
    tc.assertEqual((8, 2), annual.dimensions)
    tc.assertEqual(
        [
            ["EBIT", "2022 Guidance"],
            ["Group", "8.0 +/- 5%"],
            ["DHL", "7.0 +/- 4%"],
            ["P&P Germany", "1.5 +/- 10%"],
            ["Group Functions", "~-0.45"],
            ["Free Cash Flow", "3.6 +/- 5%"],
            ["Gross Capex (excl. leases)", "~4.2"],
            ["Tax Rate", "~29%"],
        ],
        annual.rows,
    )

    mid_term = pdf.units[0].tables[1]
    tc.assertEqual("Mid-term Guidance", mid_term.name)
    tc.assertIsNone(mid_term.caption)
    tc.assertEqual((3, 2), mid_term.dimensions)
    tc.assertEqual(
        [
            ["2024 Group EBIT", "~8.5"],
            ["Free Cash Flow 2022-2024 cumulative", "~11"],
            ["Gross Capex (excl. leases) 2022-2024 cumulative", "~12"],
        ],
        mid_term.rows,
    )
    tc.assertEqual([annual, mid_term], list(pdf.iter_tables()))


def test_pdf_borderless_table_after_blank_page() -> None:
    """Keep a borderless table on its source page and preserve leading zeros."""
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    page = writer.add_blank_page(width=200, height=200)
    font = DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    page[NameObject("/Resources")] = DictionaryObject(
        {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font})}
    )
    content = DecodedStreamObject()
    content.set_data(
        b"BT /F1 10 Tf 20 160 Td (Item) Tj 90 0 Td (Code) Tj "
        b"-90 -16 Td (Hat) Tj 90 0 Td (001) Tj "
        b"-90 -16 Td (Bag) Tj 90 0 Td (002) Tj ET"
    )
    page[NameObject("/Contents")] = content
    stream = BytesIO()
    writer.write(stream)

    (document,) = read_pdf(stream)

    tc.assertEqual([], document.units[0].tables)
    tc.assertEqual(1, len(document.units[1].tables))
    table = document.units[1].tables[0]
    tc.assertEqual([["Item", "Code"], ["Hat", "001"], ["Bag", "002"]], table.rows)
    tc.assertEqual([table], list(document.iter_tables()))
