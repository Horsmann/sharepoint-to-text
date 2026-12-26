"""Verify extraction of Apple Keynote presentations."""

import gzip
import io
import plistlib
from dataclasses import asdict
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp
from sharepoint2text.tests.extractors.utils import normalize_text

tc = TestCase()
tc.maxDiff = None

_CAPTUM = "sharepoint2text/tests/resources/osx_formats/Captum_NeurIPS_2019_final.key"
_WORKSHOP = "sharepoint2text/tests/resources/osx_formats/Microservices Workshop.key"
_NETFLIX_NOTES = (
    "I started giving talks on what Netflix was doing in cloud in 2009. The first "
    "few times I presented the reaction was incredulous. People didn’t believe "
    "we would be attempting something so crazy.\n\n"
    "By 2010 as the migration continued the reaction shifted to accepting that "
    "we really were doing cloud, but that it wouldn’t work. We would be back "
    "building datacenters soon enough.\n\n"
    "In 2011 we had finished migrating Netflix to cloud and it was working well "
    "enough that people could see that it was an interesting thing to have done, "
    "but the consensus was that this was not relevant to anyone else in the "
    "industry. Netflix was a unique Unicorn case.\n\n"
    "The agility and speed of deployment started to win converts, and in 2012 "
    "the most common comment was that people would like to be doing what Netflix "
    "was doing in cloud, but there was no way to bridge the gap from where they "
    "were now, to where they needed to be.\n\n"
    "Netflix agressively open sourced it’s Cloud Native platform in 2012 and "
    "2013, ending the year with 39 projects on Github. When I met with companies "
    "in 2013 it became common to find that they were already using some parts "
    "of NetflixOSS and were working on how to use more.\n"
)
_DEFINITION = (
    "What is Model Interpretability ?\n"
    "The definition of interpretability is rather elusive but let’s define it as\n\n\n"
    "“The level of human understanding for the causes of decisions”"
)


def test_osx_keynote__1() -> None:
    """Verify the Captum deck's slide order, grouped text and presenter notes."""
    (deck,) = sp.read_file(_CAPTUM)
    tc.assertEqual("key", deck.format)
    tc.assertEqual("Captum_NeurIPS_2019_final.key", deck.source.filename)
    tc.assertEqual(".key", deck.source.extension)
    tc.assertEqual("application/vnd.apple.keynote", deck.source.media_type)
    tc.assertEqual(97, len(deck.units))
    tc.assertEqual(list(range(1, 98)), [slide.number for slide in deck.units])
    tc.assertEqual({"slide"}, {slide.kind for slide in deck.units})
    tc.assertEqual(92, len(list(deck.iter_annotations())))

    cover = deck.units[0]
    tc.assertEqual("~Team Captum~\nModel Interpretability", cover.text)
    tc.assertEqual([], cover.annotations)

    definition = deck.units[2]
    tc.assertEqual(_DEFINITION, definition.text)
    tc.assertEqual(
        [sp.Annotation(kind="note", text="What is model interpretability ?")],
        definition.annotations,
    )

    diagram = deck.units[35]
    tc.assertEqual("Feature 0\nFeature 1\nFeature 2\nTARGET 0\nTARGET 1", diagram.text)
    tc.assertEqual(
        "Our Team\nVivek Miglani\nEdward Wang\nCarlos Araya\nTony Chu\n"
        "Bilal Alsallakh\nJonathan Reynolds\nMiguel Martin",
        deck.units[-1].text,
    )


def test_osx_keynote__2() -> None:
    """Verify the Workshop metadata, visible slides and separate speaker notes."""
    (deck,) = sp.read_file(_WORKSHOP)
    tc.assertEqual(4, len(deck.units))
    tc.assertDictEqual(
        {
            "title": None,
            "author": None,
            "subject": None,
            "keywords": [],
            "language": "de",
            "created": None,
            "modified": None,
            "properties": {
                "key.locale": "de_DE",
                "key.theme_identifier": "Default",
                "key.slide_width": 720.0,
                "key.slide_height": 405.0,
                "key.document_identifier": "BA3A1226-F8F6-47EF-A48F-7161E8A2FD04",
                "key.document_uuid": "BA3A1226-F8F6-47EF-A48F-7161E8A2FD04",
                "key.version_uuid": "664AE043-2346-4589-9C00-7E5458388EAA",
                "key.private_uuid": "26492BDF-447A-432E-B84B-47FBE6C45661",
                "key.stable_document_uuid": "458BEB3A-A3FC-44A1-9087-A88B6964465E",
                "key.share_uuid": "BA3A1226-F8F6-47EF-A48F-7161E8A2FD04",
                "key.revision": "0::664AE043-2346-4589-9C00-7E5458388EAA",
                "key.file_format_version": "14.1.1",
                "key.is_multi_page": True,
                "key.build_version_history": [
                    "pptx",
                    "M6.2-1861-1",
                    "M6.2.2-1878-1",
                    "M6.5.3-2151-2",
                    "M6.6-2550-2",
                    "M6.6.1-2560-1",
                    "M6.6.2-2571-1",
                    "M14.1-7040.0.73-4",
                ],
            },
        },
        asdict(deck.metadata),
    )

    # Unit 1
    tc.assertEqual(
        "Microservices Workshop: Why, what, and how to get there "
        "Adrian Cockcroft @adrianco Technology Fellow - Battery Ventures "
        "October 2016 CC BY 4.0 https://creativecommons.org/licenses/by/4.0/legalcode",
        normalize_text(deck.units[0].text),
    )
    tc.assertEqual("Setting the Scene", deck.units[1].text)
    tc.assertIsNone(deck.units[1].annotation_text(kind="note", unit_kind="slide"))

    # Unit 2
    tc.assertEqual(
        "Why am I here? @adrianco’s job at the intersection of cloud and "
        "Enterprise IT, looking for disruption and opportunities. "
        "%*&!” By Simon Wardley http://enterpriseitadoption.com/ 2014 2009 "
        "Disruptions in 2016 coming from server-less computing and teraservices.",
        normalize_text(deck.units[2].text),
    )
    tc.assertEqual(4, len(deck.units[2].images))
    tc.assertEqual(
        "Analytics and Back Office are the current hot investments",
        deck.units[2].annotation_text(kind="note", unit_kind="slide"),
    )

    # Unit 3
    tc.assertEqual(
        "Typical reactions to my Netflix talks… "
        "“You guys are crazy! Can’t believe it” – 2009 "
        "“What Netflix is doing won’t work” – 2010 "
        "It only works for ‘Unicorns’ like Netflix” – 2011 "
        "“We’d like to do that but can’t” – 2012 "
        "“We’re on our way using Netflix OSS code” – 2013",
        normalize_text(deck.units[3].text),
    )
    tc.assertEqual(
        _NETFLIX_NOTES, deck.units[3].annotation_text(kind="note", unit_kind="slide")
    )
    tc.assertEqual(
        [sp.Annotation(kind="note", text=_NETFLIX_NOTES)], deck.units[3].annotations
    )


def test_keynote_workshop_notes_in_text() -> None:
    """Append the commentary once when requested and keep it available separately."""
    (deck,) = sp.read_file(
        _WORKSHOP,
        options=sp.ExtractionOptions(annotations_in_text=True, include_images=False),
    )
    slide = deck.units[3]
    tc.assertEqual(
        "Typical reactions to my Netflix talks…\n"
        "“You guys are crazy! Can’t believe it”\n– 2009\n\n"
        "“What Netflix is doing won’t work”\n– 2010\n\n"
        "It only works for ‘Unicorns’ like Netflix”\n– 2011\n\n"
        "“We’d like to do \nthat but can’t”\n– 2012\n\n"
        "“We’re on our way using Netflix OSS code”\n– 2013\n"
        f"[Note: {_NETFLIX_NOTES}]",
        slide.text,
    )
    tc.assertEqual(
        _NETFLIX_NOTES, slide.annotation_text(kind="note", unit_kind="slide")
    )
    restored = sp.document_from_json(sp.document_to_json(deck))
    tc.assertEqual(
        _NETFLIX_NOTES,
        restored.units[3].annotation_text(kind="note", unit_kind="slide"),
    )


def test_osx_keynote__3() -> None:
    """Verify the White theme metadata and the sample's single title slide."""
    (deck,) = sp.read_file("sharepoint2text/tests/resources/osx_formats/sample.key")
    tc.assertEqual(1, len(deck.units))
    tc.assertDictEqual(
        {
            "title": None,
            "author": None,
            "subject": None,
            "keywords": [],
            "language": "de",
            "created": None,
            "modified": None,
            "properties": {
                "key.locale": "de_DE",
                "key.theme_identifier": "White",
                "key.slide_width": 1920.0,
                "key.slide_height": 1080.0,
                "key.document_identifier": "9DBE3374-F86F-497F-A259-20B39088BB20",
                "key.document_uuid": "9DBE3374-F86F-497F-A259-20B39088BB20",
                "key.version_uuid": "1E1BCE9F-F4A5-4366-B975-4C2AC98A1717",
                "key.private_uuid": "EDAAF98A-15FA-4447-8483-12DA90B6A06B",
                "key.stable_document_uuid": "9DBE3374-F86F-497F-A259-20B39088BB20",
                "key.share_uuid": "9DBE3374-F86F-497F-A259-20B39088BB20",
                "key.revision": "0::1E1BCE9F-F4A5-4366-B975-4C2AC98A1717",
                "key.file_format_version": "14.1.1",
                "key.is_multi_page": False,
                "key.build_version_history": [
                    "Template: White (13.2)",
                    "M14.1-7040.0.73-4",
                ],
            },
        },
        asdict(deck.metadata),
    )
    tc.assertEqual(
        sp.ContentUnit(number=1, kind="slide", title="Title", text="Title"),
        deck.units[0],
    )


def test_keynote_metadata_without_images() -> None:
    """Preserve Captum metadata when skipping images and serializing the result."""
    (with_images,) = sp.read_file(_CAPTUM)
    (deck,) = sp.read_file(_CAPTUM, options=sp.ExtractionOptions(include_images=False))
    tc.assertEqual(with_images.metadata, deck.metadata)
    tc.assertEqual("PTDC", deck.metadata.properties["key.theme_identifier"])
    tc.assertEqual(960.0, deck.metadata.properties["key.slide_width"])
    tc.assertEqual(540.0, deck.metadata.properties["key.slide_height"])
    tc.assertEqual(
        deck.metadata, sp.document_from_json(sp.document_to_json(deck)).metadata
    )


def test_keynote_slide_and_layout_images() -> None:
    """Keep placed images and their original bytes in slide and layout order."""
    (deck,) = sp.read_file(_CAPTUM)
    tc.assertEqual(list(range(1, 267)), [image.number for image in deck.iter_images()])
    tc.assertEqual(2, len(deck.units[0].images))
    background, logo = deck.units[0].images
    tc.assertEqual("PTDC19_Background_2-9804.jpg", background.filename)
    tc.assertEqual("image/jpeg", background.media_type)
    tc.assertTrue(background.properties["key.layout"])
    tc.assertEqual("pasted-image-61.pdf", logo.filename)
    tc.assertEqual("application/pdf", logo.media_type)
    tc.assertIs(logo.data, deck.units[1].images[0].data)

    tc.assertEqual(3, len(deck.units[3].images))
    screenshot = deck.units[3].images[0]
    tc.assertEqual("Screen Shot 2019-10-03 at 4.33.04 PM-9822.png", screenshot.filename)
    tc.assertEqual("image/png", screenshot.media_type)
    tc.assertFalse(screenshot.properties["key.layout"])
    with ZipFile(_CAPTUM) as package:
        tc.assertEqual(
            package.read("Data/PTDC19_Background_2-9804.jpg"), background.data
        )
        tc.assertEqual(
            package.read("Data/Screen Shot 2019-10-03 at 4.33.04 PM-9822.png"),
            screenshot.data,
        )


def test_keynote_annotation_and_image_options() -> None:
    """Route by MIME type and include notes in text while omitting images."""
    with open(_CAPTUM, "rb") as source:
        (deck,) = sp.read_bytes(
            source.read(),
            mime_type="application/vnd.apple.keynote",
            options=sp.ExtractionOptions(
                include_images=False, annotations_in_text=True
            ),
        )
    tc.assertEqual([], list(deck.iter_images()))
    tc.assertEqual("~Team Captum~\nModel Interpretability", deck.units[0].text)
    tc.assertEqual(
        _DEFINITION + "\n[Note: What is model interpretability ?]", deck.units[2].text
    )


def _package(**entries: bytes) -> bytes:
    """Build a Keynote ZIP from the specified index and media files."""
    buffer = io.BytesIO()
    with ZipFile(buffer, "w") as package:
        for name, data in entries.items():
            package.writestr(name, data)
    return buffer.getvalue()


_LEGACY = b"""<key:presentation xmlns:key="http://developer.apple.com/namespaces/keynote2"
    xmlns:sf="http://developer.apple.com/namespaces/sf"
    xmlns:sfa="http://developer.apple.com/namespaces/sfa">
    <key:master sfa:ID="layout"><key:page>
        <sf:image><sf:data sf:path="back.jpg"/></sf:image>
    </key:page></key:master>
    <key:slide-list><key:slide>
        <key:title-placeholder sfa:ID="title"><sf:text-body>
            <sf:p>Visible</sf:p></sf:text-body></key:title-placeholder>
        <key:body-placeholder sfa:ID="hidden"><sf:text-body>
            <sf:p>Hidden</sf:p></sf:text-body></key:body-placeholder>
        <key:page>
            <key:title-placeholder-ref sfa:IDREF="title"/>
            <sf:text-body><sf:p>A<sf:span>B</sf:span>C<sf:tab/>D<sf:lnbr/>E<sf:br/></sf:p>
                <sf:p>F</sf:p></sf:text-body>
            <sf:image-media-ref sfa:IDREF="photo"/>
        </key:page>
        <key:notes><sf:text-body><sf:p>Note</sf:p></sf:text-body></key:notes>
        <key:master-ref sfa:IDREF="layout"/>
    </key:slide><key:slide/></key:slide-list>
    <sf:image-media sfa:ID="photo"><sf:data sf:path="photo.png"/></sf:image-media>
</key:presentation>"""


def test_keynote_legacy_indexes() -> None:
    """Resolve visible placeholders, rich text, images and empty slides in APXL."""
    for name, data in (
        ("index.apxl", _LEGACY),
        ("index.apxl.gz", gzip.compress(_LEGACY)),
    ):
        with tc.subTest(index=name):
            package = _package(
                **{name: data, "photo.png": b"photo", "back.jpg": b"back"}
            )
            (deck,) = sp.read_bytes(package, extension="key")
            tc.assertEqual("Visible\nABC\tD\nE\nF", deck.full_text)
            tc.assertEqual(2, len(deck.units))
            first, second = deck.units
            tc.assertEqual("Visible", first.title)
            tc.assertEqual([sp.Annotation(kind="note", text="Note")], first.annotations)
            tc.assertEqual(2, len(first.images))
            tc.assertEqual(b"photo", first.images[0].data)
            tc.assertEqual(b"back", first.images[1].data)
            tc.assertEqual(sp.ContentUnit(number=2, kind="slide"), second)


def test_keynote_legacy_metadata() -> None:
    """Read authored APXL properties separately from slide text."""
    index = _LEGACY.replace(
        b"<key:slide-list>",
        b"""
        <sf:metadata>
            <sf:title><sf:string sfa:string="The deck"/></sf:title>
            <sf:authors><sf:string sfa:string="Presenter"/></sf:authors>
            <sf:subject>Project</sf:subject>
            <sf:keywords><sf:string sfa:string="one, two; three"/></sf:keywords>
        </sf:metadata>
        <key:slide-list>""",
    )
    data = _package(**{"index.apxl.gz": gzip.compress(index)})
    (deck,) = sp.read_bytes(
        data, extension="key", options=sp.ExtractionOptions(include_images=False)
    )
    tc.assertEqual(
        sp.DocumentMetadata(
            title="The deck",
            author="Presenter",
            subject="Project",
            keywords=["one", "two", "three"],
        ),
        deck.metadata,
    )


def test_keynote_optional_metadata() -> None:
    """Keep slides readable with absent, malformed or mistyped optional metadata."""
    for entries in (
        {},
        {
            "Metadata/Properties.plist": b"invalid",
            "Metadata/BuildVersionHistory.plist": b"<plist><array>",
            "Metadata/DocumentIdentifier": b"\xff",
        },
        {
            "Metadata/Properties.plist": plistlib.dumps({"revision": b"binary"}),
            "Metadata/BuildVersionHistory.plist": plistlib.dumps({"unexpected": 1}),
        },
    ):
        with tc.subTest(entries=entries):
            data = _package(**{"index.apxl": _LEGACY, **entries})
            (deck,) = sp.read_bytes(
                data,
                extension="key",
                options=sp.ExtractionOptions(include_images=False),
            )
            tc.assertEqual(sp.DocumentMetadata(), deck.metadata)
            tc.assertEqual("Visible\nABC\tD\nE\nF", deck.full_text)


def test_keynote_invalid_package() -> None:
    """Report invalid ZIP, APXL and IWA inputs as extraction failures."""
    for data in (
        b"",
        _package(),
        _package(**{"index.apxl": b"<invalid/>"}),
        _package(**{"index.apxl.gz": b"\x1f\x8b"}),
        _package(**{"Index/Document.iwa": b"\x00\x02\x00\x00\x01"}),
    ):
        with tc.subTest(data=data), tc.assertRaises(sp.ExtractionFailedError) as raised:
            list(sp.read_bytes(data, extension="key"))
        tc.assertEqual("Failed to extract Keynote file", str(raised.exception))


def test_keynote_missing_media() -> None:
    """Skip unresolved image references only when images are disabled."""
    data = _package(**{"index.apxl": _LEGACY})
    with tc.assertRaises(sp.ExtractionFailedError) as raised:
        list(sp.read_bytes(data, filename="Missing.KEY"))
    tc.assertEqual("Failed to extract Keynote file", str(raised.exception))

    (deck,) = sp.read_bytes(
        data, filename="Missing.KEY", options=sp.ExtractionOptions(include_images=False)
    )
    tc.assertEqual("Visible\nABC\tD\nE\nF", deck.full_text)
    tc.assertEqual([], list(deck.iter_images()))


def test_keynote_zip_limits() -> None:
    """Apply the caller's ZIP limits before reading the presentation."""
    data = _package(**{"index.apxl": _LEGACY})
    limits = sp.ZipBombLimits(max_single_uncompressed_bytes=len(_LEGACY) - 1)
    with tc.assertRaises(sp.ExtractionZipBombError):
        list(
            sp.read_bytes(
                data,
                extension="key",
                options=sp.ExtractionOptions(zip_bomb_limits=limits),
            )
        )
