"""Verify document queries, exports, annotations, attachments, and navigation."""

from collections.abc import Sequence
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path
from typing import Any, assert_type, cast
from unittest import TestCase
from zipfile import ZipFile

import sharepoint2text as sp
from sharepoint2text import TableOfContents, TocEntry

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


# Document queries and exports


def test_unit_selection_and_lookup() -> None:
    """Use stored numbers and exact sheet titles, keeping source order."""
    page = sp.ContentUnit(4, "page")
    sheet = sp.ContentUnit(1, "sheet", title="Revenue")
    section = sp.ContentUnit(2, "section", title="Revenue")
    slide = sp.ContentUnit(4, "slide")
    other = sp.ContentUnit(7, "page")
    units = [section, page, sheet, slide, other]
    doc = sp.ExtractedDocument("mixed", units=units)
    tc.assertEqual(units, list(doc.iter_units()))
    tc.assertEqual([page, other], list(doc.iter_units(kind="page")))
    tc.assertEqual([page, other], doc.pages)
    tc.assertEqual([sheet], doc.sheets)
    tc.assertEqual([section], doc.sections)
    tc.assertEqual([section], list(doc.iter_sections()))
    tc.assertEqual([slide], doc.slides)
    tc.assertIs(page, doc.get_page(4))
    tc.assertIs(other, doc.get_page(7))
    tc.assertIs(slide, doc.get_slide(4))
    tc.assertIs(sheet, doc.get_sheet("Revenue"))
    tc.assertIsNone(doc.get_sheet("revenue"))
    tc.assertIsNone(doc.get_slide(1))
    tc.assertIsNone(doc.get_page(1))
    tc.assertIsNone(doc.get_page(0))
    tc.assertIsNone(doc.get_page(-1))


def test_selections_are_fresh_lists_of_original_records() -> None:
    """Keep edits to a selection independent of the canonical unit lists."""
    image = sp.ImageAsset(1)
    table = sp.Table([["A"]])
    link = sp.Annotation("hyperlink", "Read", target="https://example.org")
    note = sp.Annotation("note", "Check")
    page = sp.ContentUnit(1, "page", images=[image], annotations=[note])
    other = sp.ContentUnit(2, "page", tables=[table], annotations=[link])
    doc = sp.ExtractedDocument("pdf", units=[page, other])
    tc.assertTrue(doc.has_images)
    tc.assertTrue(doc.has_tables)
    tc.assertTrue(doc.has_annotations)
    tc.assertFalse(doc.has_attachments)
    doc.pages.clear()
    doc.images.clear()
    doc.tables.clear()
    doc.annotations.clear()
    tc.assertIs(page, doc.pages[0])
    tc.assertIs(image, doc.images[0])
    tc.assertIs(table, doc.tables[0])
    tc.assertEqual([note, link], doc.annotations)
    tc.assertIs(link, next(doc.iter_links()))
    tc.assertEqual([link], list(doc.iter_links()))
    doc.units.pop()
    tc.assertFalse(doc.has_tables)
    tc.assertEqual([note], doc.annotations)
    tc.assertEqual([], list(doc.iter_links()))


def test_document_without_content() -> None:
    """Ignore metadata and the empty fallback unit when looking for content."""
    doc = sp.ExtractedDocument("txt", metadata=sp.DocumentMetadata(title="Metadata"))
    tc.assertTrue(doc.is_empty)
    tc.assertFalse(doc.has_images)
    tc.assertFalse(doc.has_tables)
    tc.assertFalse(doc.has_annotations)
    tc.assertFalse(doc.has_attachments)
    tc.assertEqual([], doc.images)
    tc.assertEqual([], doc.tables)
    tc.assertEqual([], doc.annotations)
    tc.assertEqual([], doc.pages)
    tc.assertEqual([], doc.sections)
    tc.assertEqual([], doc.sheets)
    tc.assertEqual([], doc.slides)
    tc.assertEqual([], list(doc.iter_headings()))
    tc.assertEqual([], list(doc.iter_toc_entries()))
    tc.assertEqual([], list(doc.iter_units(kind="sheet")))
    tc.assertIsNone(doc.get_sheet("Sales"))
    doc.units[0].text = " \t\n"
    tc.assertTrue(doc.is_empty)
    doc.properties["document.full_text"] = "Intro"
    tc.assertFalse(doc.is_empty)


def test_non_text_content_keeps_document_nonempty() -> None:
    """Recognize independent content even without rendered text."""
    for unit in (
        sp.ContentUnit(1, "page", images=[sp.ImageAsset(1)]),
        sp.ContentUnit(1, "sheet", tables=[sp.Table([[0]])]),
        sp.ContentUnit(1, "slide", annotations=[sp.Annotation("note", "Hello")]),
        sp.ContentUnit(1, "section", title="Title"),
        sp.ContentUnit(1, "section", heading_path=["Heading"]),
        sp.ContentUnit(1, "document", text="Body"),
    ):
        with tc.subTest(unit=unit):
            tc.assertFalse(sp.ExtractedDocument("test", units=[unit]).is_empty)
    mail = sp.ExtractedDocument("eml", attachments=[sp.Attachment("notes.txt")])
    tc.assertTrue(mail.has_attachments)
    tc.assertFalse(mail.is_empty)
    toc = sp.TableOfContents(entries=[sp.TocEntry("Introduction")])
    tc.assertFalse(sp.ExtractedDocument("docx", tables_of_contents=[toc]).is_empty)


def test_heading_paths_preserve_intermediate_headings() -> None:
    """Include the Word parent heading that has no separate body unit."""
    (doc,) = sp.read_file(_RESOURCES / "modern_ms/word/headings.docx")
    tc.assertEqual(
        [
            "Sample Document",
            "Headings",
            "Lists",
            "Links",
            "Images",
            "Tables",
            "Simple Tables",
            "Complex Tables",
            "Columns",
        ],
        list(doc.iter_headings()),
    )


def test_heading_fallbacks() -> None:
    """Keep repeated headings and ignore blank labels and sheet names."""
    doc = sp.ExtractedDocument(
        "mixed",
        units=[
            sp.ContentUnit(1, "section", title="Intro"),
            sp.ContentUnit(2, "chapter", title="Intro"),
            sp.ContentUnit(3, "section", title=" "),
            sp.ContentUnit(4, "sheet", title="Revenue"),
            sp.ContentUnit(5, "section", heading_path=["A", "B"]),
            sp.ContentUnit(6, "section", heading_path=["A", "B"]),
        ],
    )
    tc.assertEqual(["Intro", "Intro", "A", "B", "B"], list(doc.iter_headings()))


def test_toc_entry_traversal() -> None:
    """Visit multiple outlines and nested entries in reading order."""
    detail = sp.TocEntry("Detail")
    child = sp.TocEntry("Child", sections=[detail])
    root = sp.TocEntry("Root", sections=[child])
    sibling = sp.TocEntry("Next")
    appendix = sp.TocEntry("Appendix")
    doc = sp.ExtractedDocument(
        "pdf",
        tables_of_contents=[
            sp.TableOfContents(entries=[root, sibling]),
            sp.TableOfContents(entries=[appendix]),
        ],
    )
    tc.assertEqual([root, sibling, appendix], list(doc.iter_toc_entries()))
    visited = list(doc.iter_toc_entries(recursive=True))
    tc.assertEqual([root, child, detail, sibling, appendix], visited)
    tc.assertIs(detail, visited[2])


def test_document_exports_use_the_existing_wire_format() -> None:
    """Preserve the versioned schema and binary omission and inclusion modes."""
    doc = sp.ExtractedDocument(
        "txt",
        units=[sp.ContentUnit(1, "document", text="Café")],
        attachments=[sp.Attachment("notes.txt", data=b"Hello")],
    )
    tc.assertEqual(sp.document_to_dict(doc), doc.to_dict())
    tc.assertEqual(sp.document_to_json(doc), doc.to_json())
    tc.assertIsNone(sp.document_from_json(doc.to_json()).attachments[0].data)
    tc.assertEqual(doc, sp.document_from_dict(doc.to_dict(binary="base64")))
    tc.assertEqual(doc, sp.document_from_json(doc.to_json(binary="base64")))
    tc.assertEqual("Café", doc.to_markdown())
    tc.assertEqual(sp.render_markdown(doc), doc.to_markdown())
    for export in (doc.to_json, doc.to_dict):
        with tc.assertRaises(sp.InvalidConfigurationError) as raised:
            export(binary=cast(Any, "hex"))
        tc.assertEqual("Unsupported binary mode: hex", str(raised.exception))
        with tc.assertRaises(TypeError) as invalid:
            export(binary=cast(Any, None))
        tc.assertEqual("binary must be a string", str(invalid.exception))


def test_real_sheet_lookup_and_export() -> None:
    """Use normalized sheet units from an extracted workbook."""
    (doc,) = sp.read_file(_RESOURCES / "modern_ms/excel/mwe.xlsx")
    sheet = doc.get_sheet("Blatt 1")
    tc.assertIs(doc.units[0], sheet)
    tc.assertEqual([{"ColA": 1, "ColB": 2}], doc.tables[0].to_dicts())
    tc.assertEqual(sp.render_markdown(doc), doc.to_markdown())


def test_toc_traversal_skips_cycles_but_preserves_shared_entries() -> None:
    """Stop at a repeated ancestor while allowing the same child in a new branch."""
    from itertools import islice

    shared = sp.TocEntry("Shared")
    first = sp.TocEntry("First", sections=[shared])
    second = sp.TocEntry("Second", sections=[shared])
    first.sections.append(first)
    toc = sp.TableOfContents(entries=[first, second])
    doc = sp.ExtractedDocument("pdf", tables_of_contents=[toc])
    entries = doc.iter_toc_entries(recursive=True)
    tc.assertEqual(
        ["First", "Shared", "Second", "Shared"],
        [entry.name for entry in islice(entries, 5)],
    )


# Markdown


def test_markdown_preserves_intro_single_heading_and_tables() -> None:
    """Keep the original introduction and body, then append the table once."""
    document = sp.ExtractedDocument(
        "docx",
        properties={"document.full_text": "Intro\nResults\nBody"},
        units=[
            sp.ContentUnit(
                1,
                "section",
                title="Results",
                text="Body",
                tables=[sp.Table(rows=[["A"]])],
            )
        ],
    )
    tc.assertEqual(
        "Intro\n\n## Results\n\nBody\n\n## Tables\n\n| A   |\n|-----|",
        document.to_markdown(),
    )


def test_markdown_keeps_title_and_nested_headings() -> None:
    """Render a level-zero document title above the numbered headings."""
    (document,) = sp.read_file(_RESOURCES / "modern_ms/word/word_structure.docx")
    tc.assertEqual(
        "# The document title\n\nblabla\n\n## Chapter 1\n\nThis is chapter 1\n\n"
        "### Section 1.1\n\nA subsection\n\n## Chapter 2\n\nThis is chapter 2\n\n"
        "## Chapter 3\n\nThis is chapter 3",
        document.to_markdown(),
    )


def test_markdown_preserves_text_outside_units() -> None:
    """Retain repeated headings, gaps, and text only present in a section."""
    document = sp.ExtractedDocument(
        "odt", properties={"document.full_text": "Intro\nA\nOne\nBetween\nA\nTwo\nEnd"}
    )
    tc.assertEqual("Intro\nA\nOne\nBetween\nA\nTwo\nEnd", document.to_markdown())
    document.units = [
        sp.ContentUnit(1, "section", title="A", text="One\nNote"),
        sp.ContentUnit(2, "section", heading_path=["A"], text="Two"),
    ]
    tc.assertEqual(
        "Intro\n\n## A\n\nOne\nNote\n\nBetween\n\n## A\n\nTwo\n\nEnd",
        document.to_markdown(),
    )


def test_markdown_keeps_single_slide_title() -> None:
    """Include the slide title even when there is only one slide."""
    (document,) = sp.read_file(
        _RESOURCES / "open_office/presentation_odp/slide_with_notes.odp"
    )
    tc.assertEqual("## Headline\n\nWith reader notes", document.to_markdown())


# Annotations


def test_docx_annotations_preserve_headings_without_comments() -> None:
    """Keep the title and every heading when there are no comments to add."""
    path = _RESOURCES / "modern_ms/word/word_structure.docx"
    expected = (
        "The document title\nblabla\nChapter 1\nThis is chapter 1\n"
        "Section 1.1\nA subsection\nChapter 2\nThis is chapter 2\n"
        "Chapter 3\nThis is chapter 3"
    )

    (original,) = sp.read_file(path)
    (annotated,) = sp.read_file(
        path, options=sp.ExtractionOptions(annotations_in_text=True)
    )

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
    (annotated,) = sp.read_bytes(
        data, extension="docx", options=sp.ExtractionOptions(annotations_in_text=True)
    )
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
    (deck,) = sp.read_file(_SAMPLE, options=sp.ExtractionOptions(include_images=False))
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
            (deck,) = sp.read_file(
                _RESOURCES / path, options=sp.ExtractionOptions(include_images=False)
            )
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
            (deck,) = sp.read_file(
                _SAMPLE, options=sp.ExtractionOptions(annotations_in_text=enabled)
            )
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
    (deck,) = sp.read_bytes(
        data.getvalue(),
        extension="odp",
        options=sp.ExtractionOptions(annotations_in_text=True),
    )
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


# Attachment traversal


def _message() -> sp.ExtractedDocument:
    """Build nested raw mail containing a plain-text attachment."""
    child = EmailMessage()
    child.set_content("Body")
    child.add_attachment(
        b"Details",
        maintype="application",
        subtype="octet-stream",
        filename="Detail.TXT",
    )
    return sp.ExtractedDocument(
        format="eml",
        attachments=[
            sp.Attachment("Unknown.xyzzy", data=b"unknown"),
            sp.Attachment("Missing.txt"),
            sp.Attachment("Child.EML", data=child.as_bytes()),
            sp.Attachment("Readme", media_type="text/plain", data=b"Done"),
        ],
    )


def test_attachment_iterators_default_to_direct_children() -> None:
    """Keep nested attachments opt-in even when the depth limit allows them."""
    mail = _message()

    tc.assertEqual(mail.attachments, list(mail.iter_attachments()))
    tc.assertEqual(
        ["Child.EML", "Readme"],
        [doc.source.filename for doc in mail.iter_attachment_documents()],
    )
    tc.assertEqual(
        ["Child.EML", "Readme"],
        [doc.source.filename for doc in mail.iter_attachment_documents(max_depth=2)],
    )


def test_attachment_order_and_depth() -> None:
    """Preserve direct records, traverse supported children and skip absent payloads."""
    mail = _message()
    tc.assertEqual(mail.attachments, list(mail.iter_attachments()))
    tc.assertEqual(
        ["Unknown.xyzzy", "Missing.txt", "Child.EML", "Detail.TXT", "Readme"],
        [item.filename for item in mail.iter_attachments(recursive=True)],
    )
    tc.assertEqual(
        mail.attachments, list(mail.iter_attachments(recursive=True, max_depth=1))
    )
    tc.assertEqual(
        ["Child.EML", "Readme"],
        [
            doc.source.filename
            for doc in mail.iter_attachment_documents(recursive=False)
        ],
    )
    tc.assertEqual(
        ["Body", "Details", "Done"],
        [doc.full_text for doc in mail.iter_attachment_documents(recursive=True)],
    )
    tc.assertEqual(
        ["Body", "Done"],
        [doc.full_text for doc in mail.iter_attachment_documents(max_depth=1)],
    )
    tc.assertIsNone(mail.attachments[2].extracted_document)


def test_preparsed_documents_and_cycles() -> None:
    """Reuse existing documents, even without payloads, and terminate cycles."""
    parent = sp.ExtractedDocument(format="msg")
    child = sp.ExtractedDocument(format="eml")
    parent.attachments.append(sp.Attachment("child.eml", extracted_document=child))
    child.attachments.append(sp.Attachment("parent.msg", extracted_document=parent))
    tc.assertEqual([child], list(parent.iter_attachment_documents(recursive=True)))
    tc.assertEqual(
        ["child.eml", "parent.msg"],
        [item.filename for item in parent.iter_attachments(recursive=True)],
    )


def test_multiple_documents_in_one_attachment() -> None:
    """Yield every archive member in order."""
    data = BytesIO()
    with ZipFile(data, "w") as archive:
        archive.writestr("a.txt", b"First")
        archive.writestr("b.txt", b"Second")
    mail = sp.ExtractedDocument(
        format="msg", attachments=[sp.Attachment("Bundle.zip", data=data.getvalue())]
    )
    tc.assertEqual(
        ["First", "Second"], [doc.full_text for doc in mail.iter_attachment_documents()]
    )


def test_traversal_limits_and_errors() -> None:
    """Stop at a zero depth and propagate real extraction errors lazily."""
    mail = _message()
    tc.assertEqual([], list(mail.iter_attachments(recursive=True, max_depth=0)))
    tc.assertEqual([], list(mail.iter_attachment_documents(max_depth=0)))
    with tc.assertRaises(ValueError) as raised:
        list(mail.iter_attachment_documents(max_depth=-1))
    tc.assertEqual("max_depth must be non-negative", str(raised.exception))
    mail.attachments = [sp.Attachment("Broken.pdf", data=b"invalid")]
    with tc.assertRaises(sp.ExtractionFailedError):
        list(mail.iter_attachment_documents())


def test_extensionless_attachments_do_not_stop_traversal() -> None:
    """Skip unknown dotfiles and extensionless names, including under dotted folders."""
    mail = sp.ExtractedDocument(
        format="eml",
        attachments=[
            sp.Attachment(".DS_Store", data=b"unknown"),
            sp.Attachment("a.b/README", data=b"unknown"),
            sp.Attachment("README", media_type="  ", data=b"unknown"),
            sp.Attachment("notes.txt", data=b"After"),
        ],
    )
    tc.assertEqual(
        ["After"], [doc.full_text for doc in mail.iter_attachment_documents()]
    )


# Table of contents sequence behavior


def test_toc_sequence_uses_top_level_entries_in_reading_order() -> None:
    """Keep nested sections under their parent and reflect edits to entries."""
    section = TocEntry("Sampling")
    methods = TocEntry("Methods", sections=[section])
    results = TocEntry("Results")
    toc = TableOfContents(entries=[methods, results])

    tc.assertIsInstance(toc, Sequence)
    tc.assertEqual(2, len(toc))
    tc.assertTrue(toc)
    tc.assertEqual([methods, results], list(toc))
    tc.assertEqual([results, methods], list(reversed(toc)))
    tc.assertIs(methods, assert_type(toc[0], TocEntry))
    tc.assertIs(results, toc[-1])
    tc.assertIs(section, toc[0].sections[0])
    tc.assertEqual(0, toc.count(section))
    tc.assertEqual(1, toc.index(results))

    toc.entries.pop()
    tc.assertEqual(1, len(toc))
    tc.assertEqual([methods], list(toc))
    with tc.assertRaises(IndexError):
        _ = toc[1]


def test_toc_slices_return_independent_lists_of_original_entries() -> None:
    """Preserve list slicing semantics and entry identity in either direction."""
    first = TocEntry("Introduction")
    middle = TocEntry("Methods")
    last = TocEntry("Results")
    toc = TableOfContents(entries=[first, middle, last])

    selection = assert_type(toc[1:], list[TocEntry])
    tc.assertEqual([middle, last], selection)
    tc.assertIs(middle, selection[0])
    tc.assertEqual([last, first], toc[::-2])
    tc.assertEqual([], toc[3:])
    with tc.assertRaises(ValueError):
        _ = toc[::0]
    selection.clear()
    tc.assertEqual([first, middle, last], list(toc))
    tc.assertEqual(3, len(toc))


def test_empty_toc_is_an_empty_sequence() -> None:
    """Treat a named table without entries as empty for all sequence operations."""
    toc = TableOfContents(name="Contents")
    tc.assertFalse(toc)
    tc.assertEqual(0, len(toc))
    tc.assertEqual([], list(toc))
    tc.assertEqual([], list(reversed(toc)))
    tc.assertEqual([], toc[:])
    with tc.assertRaises(IndexError):
        _ = toc[-1]
