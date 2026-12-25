"""Verify annotation access across units and Office formats."""

from io import BytesIO
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp

tc = TestCase()
_RESOURCES = Path(__file__).parent / "resources"
_SAMPLE = _RESOURCES / "open_office/presentation_odp/sample_presentation.odp"
_PRESENTATION_NOTES = (
    (
        "legacy_ms/slide_with_notes.ppt",
        0,
        "This is an example text in the notes section",
    ),
    (
        "modern_ms/powerpoint/Scope Ratings_Italy_update_October_2022.pptx",
        0,
        "Cover_Company_Presentation",
    ),
    (
        "open_office/presentation_odp/slide_with_notes.odp",
        0,
        "This is an example text in the notes section",
    ),
    (
        "osx_formats/Captum_NeurIPS_2019_final.key",
        2,
        "What is model interpretability ?",
    ),
)


def test_docx_annotations_preserve_headings_without_comments() -> None:
    """Keep the title and every heading when there are no comments to add."""
    path = _RESOURCES / "modern_ms/word/word_structure.docx"
    expected = (
        "The document title\nblabla\nChapter 1\nThis is chapter 1\n"
        "Section 1.1\nA subsection\nChapter 2\nThis is chapter 2\n"
        "Chapter 3\nThis is chapter 3"
    )

    (original,) = sp.read_file(path)
    (annotated,) = sp.read_file(path, extract_annotations=True)

    tc.assertEqual(expected, original.full_text)
    tc.assertEqual(expected, annotated.full_text)
    tc.assertEqual(original.units, annotated.units)


def test_docx_annotations_append_comments_after_complete_body() -> None:
    """Preserve introductory text and headings while adding a comment once."""
    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    data = BytesIO()
    with ZipFile(data, "w") as archive:
        archive.writestr(
            "word/document.xml",
            f'<w:document xmlns:w="{namespace}"><w:body>'
            "<w:p><w:r><w:t>Intro</w:t></w:r></w:p>"
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
            "<w:r><w:t>Results</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>Body</w:t></w:r></w:p>"
            "</w:body></w:document>",
        )
        archive.writestr(
            "word/comments.xml",
            f'<w:comments xmlns:w="{namespace}">'
            '<w:comment w:id="0" w:author="Jo" w:date="2025-01-01T00:00:00Z">'
            "<w:p><w:r><w:t>Check</w:t></w:r></w:p></w:comment></w:comments>",
        )

    (original,) = sp.read_bytes(data, extension="docx")
    (annotated,) = sp.read_bytes(data, extension="docx", extract_annotations=True)
    comment = "[Comment: Jo@2025-01-01T00:00:00Z: Check]"
    tc.assertEqual("Intro\nResults\nBody", original.full_text)
    tc.assertEqual(f"Intro\nResults\nBody\n{comment}", annotated.full_text)
    tc.assertEqual(1, len(annotated.units))
    tc.assertEqual("Results", annotated.units[0].title)
    tc.assertEqual(f"Body\n{comment}", annotated.units[0].text)


def test_unit_groups_are_fresh_and_keep_original_annotations() -> None:
    """Keep record identity and first-seen order without caching mutable groups."""
    first = sp.Annotation("comment", "Check", author="Jo", target="A2")
    bookmark = sp.Annotation("bookmark", target="start")
    last = sp.Annotation("comment", "Done", author="Sam")
    unit = sp.ContentUnit(number=1, kind="sheet", annotations=[first, bookmark, last])

    groups = unit.annotations_by_kind()
    tc.assertEqual(["comment", "bookmark"], list(groups))
    tc.assertEqual([first, last], groups["comment"])
    tc.assertIs(first, groups["comment"][0])
    tc.assertEqual([bookmark], groups["bookmark"])
    groups["comment"].clear()
    groups.pop("bookmark")
    tc.assertEqual([first, bookmark, last], unit.annotations)

    extra = sp.Annotation("custom", "More")
    unit.annotations.append(extra)
    tc.assertEqual(
        {"comment": [first, last], "bookmark": [bookmark], "custom": [extra]},
        unit.annotations_by_kind(),
    )


def test_document_grouping_preserves_unit_order_and_json() -> None:
    """Combine kinds across units without adding derived data to the wire format."""
    (deck,) = sp.read_file(_SAMPLE, ignore_images=True)
    payload = sp.document_to_json(deck)
    first, second, third = deck.units
    groups = deck.annotations_by_kind()
    tc.assertEqual(["note", "comment"], list(groups))
    tc.assertEqual(3, len(groups["note"]))
    tc.assertIs(first.annotations[0], groups["note"][0])
    tc.assertIs(second.annotations[1], groups["note"][1])
    tc.assertIs(third.annotations[0], groups["note"][2])
    tc.assertEqual([second.annotations[0]], groups["comment"])
    tc.assertEqual(payload, sp.document_to_json(deck))
    restored = sp.document_from_json(payload)
    tc.assertEqual(groups, restored.annotations_by_kind())


def test_annotation_text_preserves_order_across_kinds_and_units() -> None:
    """Skip blank texts while preserving duplicates, line breaks and exact kinds."""
    first = sp.ContentUnit(
        number=1,
        kind="section",
        annotations=[
            sp.Annotation("comment", " One "),
            sp.Annotation("bookmark", target="here"),
            sp.Annotation("footnote", "Source\n"),
            sp.Annotation("comment", " \t"),
            sp.Annotation("comment", "Two"),
        ],
    )
    second = sp.ContentUnit(
        number=2, kind="section", annotations=[sp.Annotation("comment", "Two")]
    )
    document = sp.ExtractedDocument(format="docx", units=[first, second])

    tc.assertEqual(" One \nSource\n\nTwo", first.annotation_text())
    tc.assertEqual(" One \nTwo", first.annotation_text(kind="comment"))
    tc.assertIsNone(first.annotation_text(kind="Comment"))
    tc.assertIsNone(first.annotation_text(kind="bookmark"))
    tc.assertEqual(" One \nSource\n\nTwo\nTwo", document.annotation_text(kind=None))
    tc.assertEqual(" One \nTwo\nTwo", document.annotation_text(kind="comment"))
    tc.assertIsNone(document.annotation_text(kind="endnote"))


def test_annotation_access_on_empty_document() -> None:
    """Return no groups or text when no records exist."""
    document = sp.ExtractedDocument(format="txt")
    tc.assertEqual({}, document.annotations_by_kind())
    tc.assertIsNone(document.annotation_text())
    tc.assertEqual({}, document.units[0].annotations_by_kind())
    tc.assertIsNone(document.units[0].annotation_text(kind=""))


def test_annotation_unit_filter_keeps_generic_notes_distinct() -> None:
    """Select presenter notes by unit kind without hiding notes on pages."""
    note = sp.Annotation("note", "Present")
    page = sp.ContentUnit(
        number=1, kind="page", annotations=[sp.Annotation("note", "Page note")]
    )
    slide = sp.ContentUnit(number=2, kind="slide", annotations=[note])
    document = sp.ExtractedDocument(format="example", units=[page, slide])

    tc.assertEqual("Page note", page.annotation_text(kind="note"))
    tc.assertEqual("Page note\nPresent", document.annotation_text(kind="note"))
    tc.assertEqual("Present", document.annotation_text(kind="note", unit_kind="slide"))
    tc.assertEqual([note], list(document.iter_annotations(unit_kind="slide")))
    tc.assertEqual({"note": [note]}, document.annotations_by_kind(unit_kind="slide"))
    tc.assertEqual({}, page.annotations_by_kind(unit_kind="slide"))


def test_speaker_notes_require_a_slide_with_nonblank_notes() -> None:
    """Keep note whitespace and order without folding feedback into speaker text."""
    slide = sp.ContentUnit(number=1, kind="slide")
    tc.assertIsNone(slide.annotation_text(kind="note", unit_kind="slide"))
    slide.annotations.extend(
        [
            sp.Annotation("note", ""),
            sp.Annotation("note", " \n"),
            sp.Annotation("comment", "Check"),
        ]
    )
    tc.assertIsNone(slide.annotation_text(kind="note", unit_kind="slide"))
    slide.annotations.extend(
        [sp.Annotation("note", " First "), sp.Annotation("note", "Next.\n")]
    )
    tc.assertEqual(
        " First \nNext.\n", slide.annotation_text(kind="note", unit_kind="slide")
    )
    page = sp.ContentUnit(number=1, kind="page", annotations=slide.annotations)
    tc.assertIsNone(page.annotation_text(kind="note", unit_kind="slide"))


def test_speaker_notes_across_presentation_formats() -> None:
    """Read presenter text from existing slide records before and after JSON export."""
    for path, index, expected in _PRESENTATION_NOTES:
        with tc.subTest(path=path):
            (deck,) = sp.read_file(_RESOURCES / path, ignore_images=True)
            tc.assertEqual(
                expected,
                deck.units[index].annotation_text(kind="note", unit_kind="slide"),
            )
            restored = sp.document_from_json(sp.document_to_json(deck))
            tc.assertEqual(
                expected,
                restored.units[index].annotation_text(kind="note", unit_kind="slide"),
            )


def test_unit_annotation_filter_preserves_original_records() -> None:
    """Select exact kinds without losing empty text, metadata, or record identity."""
    note = sp.Annotation("note", "Present")
    comment = sp.Annotation("comment", "", author="Jo", target="A2")
    unit = sp.ContentUnit(number=1, kind="sheet", annotations=[note, comment])

    tc.assertEqual([note, comment], list(unit.iter_annotations()))
    tc.assertEqual([comment], list(unit.iter_annotations(kind="comment")))
    tc.assertIs(comment, next(unit.iter_annotations(kind="comment")))
    tc.assertEqual([], list(unit.iter_annotations(kind="Comment")))
    tc.assertEqual([], list(unit.iter_annotations(kind="")))


def test_document_annotation_filter_preserves_order_across_units() -> None:
    """Yield matching records in unit order and keep the unfiltered iterator intact."""
    first = sp.Annotation("comment", "Check", author="Jo")
    note = sp.Annotation("note", "Present")
    last = sp.Annotation("comment", "Done", author="Sam")
    deck = sp.ExtractedDocument(
        format="pptx",
        units=[
            sp.ContentUnit(number=1, kind="slide", annotations=[first, note]),
            sp.ContentUnit(number=2, kind="slide"),
            sp.ContentUnit(number=3, kind="slide", annotations=[last]),
        ],
    )

    tc.assertEqual([first, note, last], list(deck.iter_annotations(kind=None)))
    comments = list(deck.iter_annotations(kind="comment"))
    tc.assertEqual(2, len(comments))
    tc.assertIs(first, comments[0])
    tc.assertIs(last, comments[1])
    tc.assertEqual([], list(deck.iter_annotations(kind="footnote")))


def test_odp_slide_keeps_comments_and_notes_separate() -> None:
    """Expose comments and notes separately and include each in text only on request."""
    visible = (
        "This slide demonstrates various ODP features including tables and comments.\n"
        "Sample Presentation - Header\nConfidential | Page 2 | 2025"
    )
    comment = sp.Annotation(
        "comment",
        "This is a comment by User on the presentation content.",
        author="User",
        properties={"odp.date": "2025-12-28T12:00:00"},
    )
    notes = (
        "Speaker notes for Slide 2: Explain the table data and highlight key features."
    )
    for enabled in (False, True):
        with tc.subTest(enabled=enabled):
            (deck,) = sp.read_file(_SAMPLE, extract_annotations=enabled)
            slide = deck.units[1]
            suffix = (
                f"\n[Comment: User@2025-12-28T12:00:00: {comment.text}]\n[Note: {notes}]"
                if enabled
                else ""
            )
            tc.assertEqual(visible + suffix, slide.text)
            tc.assertEqual([comment], list(deck.iter_annotations(kind="comment")))
            tc.assertEqual(
                [sp.Annotation("note", notes)],
                list(slide.iter_annotations(kind="note")),
            )


def test_odp_comments_inside_presenter_notes_and_tables() -> None:
    """Keep anonymous feedback out of notes and cells while retaining adjacent text."""
    data = BytesIO()
    with ZipFile(data, "w") as archive:
        archive.writestr(
            "content.xml",
            """<office:document-content
            xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
            xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
            xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
            xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
            xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0">
            <office:body><office:presentation><draw:page>
            <draw:frame><table:table><table:table-row><table:table-cell>
            <text:p>10<office:annotation><text:p>Check</text:p></office:annotation>%</text:p>
            </table:table-cell></table:table-row></table:table></draw:frame>
            <presentation:notes><draw:frame><draw:text-box>
            <text:p>Talk<office:annotation><text:p>Review</text:p></office:annotation> now</text:p>
            </draw:text-box></draw:frame></presentation:notes>
            </draw:page></office:presentation></office:body></office:document-content>""",
        )
    (deck,) = sp.read_bytes(data.getvalue(), extension="odp", extract_annotations=True)
    slide = deck.units[0]
    tc.assertEqual([["10%"]], slide.tables[0].rows)
    tc.assertEqual(
        [
            sp.Annotation("comment", "Check"),
            sp.Annotation("comment", "Review"),
            sp.Annotation("note", "Talk now"),
        ],
        slide.annotations,
    )
    tc.assertEqual(
        "[Comment: Check]\n[Comment: Review]\n[Note: Talk now]", deck.full_text
    )
