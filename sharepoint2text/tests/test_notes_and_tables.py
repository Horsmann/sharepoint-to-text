"""Check relationship-based slide notes and nested ebook tables."""

import io
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import pytest

import sharepoint2text as sp
from sharepoint2text.tests.test_epub_toc import _book

tc = TestCase()
POWERPOINT = Path(__file__).parent / "resources/modern_ms/powerpoint"
NOTES = b"""<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>
 <p:sp><p:nvSpPr><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr>
 <p:txBody><a:p><a:r><a:t>1</a:t></a:r></a:p></p:txBody></p:sp>
 <p:sp><p:nvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>
 <p:txBody><a:p><a:r><a:t>Explain </a:t></a:r><a:r><a:t>sales</a:t></a:r></a:p>
 <a:p><a:r><a:t>Then pause.</a:t></a:r></a:p></p:txBody></p:sp>
 </p:spTree></p:cSld></p:notes>"""


def _presentation(name: str, target: str) -> bytes:
    """Add an out-of-order notes part to a real slide."""
    result = io.BytesIO()
    rel = (
        '<Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/'
        f'2006/relationships/notesSlide" Target="{target}"/></Relationships>'
    )
    with ZipFile(POWERPOINT / name) as source, ZipFile(result, "w") as archive:
        for path in source.namelist():
            data = source.read(path)
            if path == "ppt/slides/_rels/slide1.xml.rels":
                data = data.replace(b"</Relationships>", rel.encode())
            archive.writestr(path, data)
        archive.writestr("ppt/notesSlides/notesSlide7.xml", NOTES)
    return result.getvalue()


@pytest.mark.parametrize(
    ("name", "target"),
    [
        ("pptx_table.pptx", "../notesSlides/notesSlide7.xml"),
        ("sample.pptm", "/ppt/notesSlides/notesSlide7.xml"),
    ],
)
def test_speaker_notes(name: str, target: str) -> None:
    """Read only speaker text and append it to the slide text on request."""
    data = _presentation(name, target)
    expected = "2020\t2021\t2022\nA\t1\t2\t3\nB\t4\t5\t6\nC\t7\t8\t9\nD\t10\t11\t12"
    notes = [sp.Annotation(kind="note", text="Explain sales\nThen pause.")]
    for enabled in (False, True):
        with tc.subTest(enabled=enabled):
            (document,) = sp.read_bytes(
                data, filename=name, ignore_images=True, extract_annotations=enabled
            )
            tc.assertEqual(notes, list(document.iter_annotations()))
            suffix = "\n[Note: Explain sales\nThen pause.]" if enabled else ""
            tc.assertEqual(expected + suffix, document.full_text)


def test_missing_notes_relationship_target() -> None:
    """Ignore unlinked notes and tolerate a missing destination."""
    data = _presentation("pptx_table.pptx", "../notesSlides/missing.xml")
    (doc,) = sp.read_bytes(data, filename="deck.pptx")
    tc.assertEqual([], list(doc.iter_annotations()))


def test_epub_nested_tables_keep_order_captions_and_cell_tails() -> None:
    """Keep inner rows separate while preserving inline labels and surrounding prose."""
    chapter = b"""<html><body><p>Before</p><table><caption> Sales <b>report</b> </caption>
    <thead><tr><th>Title</th><th>Total</th></tr></thead><tbody>
    <tr><td>A<b>B</b><table><caption>Details</caption>
    <tr><td>Inner</td></tr></table>after</td><td>5</td></tr></tbody></table>
    <table><tr><td>Last</td></tr></table><p>After</p></body></html>"""
    result = io.BytesIO()
    with ZipFile(io.BytesIO(_book())) as source, ZipFile(result, "w") as archive:
        for path in source.namelist():
            archive.writestr(
                path, chapter if path == "Book/Text/part 1.xhtml" else source.read(path)
            )
    (doc,) = sp.read_bytes(result, filename="Example.epub")
    tc.assertEqual(
        [
            sp.Table(
                rows=[["Title", "Total"], ["AB after", "5"]], caption="Sales report"
            ),
            sp.Table(rows=[["Inner"]], caption="Details"),
            sp.Table(rows=[["Last"]]),
        ],
        list(doc.iter_tables()),
    )
    tc.assertEqual("Before\n\nAfter", doc.full_text)


def test_html_table_line_breaks_separate_words() -> None:
    """Keep words separated across hard line breaks in captions and cells."""
    (doc,) = sp.read_bytes(
        b"<table><caption>One<br/>two</caption><tr><td>First<br/>last</td></tr></table>",
        extension="html",
    )
    tc.assertEqual(
        [sp.Table(rows=[["First last"]], caption="One two")], list(doc.iter_tables())
    )
