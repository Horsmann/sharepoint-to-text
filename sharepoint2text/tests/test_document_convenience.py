"""Check document queries and exports against the existing normalized model."""

from pathlib import Path
from typing import Any, cast
from unittest import TestCase

import sharepoint2text as sp

tc = TestCase()
_RESOURCES = Path(__file__).parent / "resources"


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
