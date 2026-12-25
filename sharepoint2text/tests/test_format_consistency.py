"""Check normalized results across file, MIME and container routes."""

import io
import tarfile
import zipfile
from pathlib import Path
from unittest import TestCase

import pytest
from openpyxl import Workbook

import sharepoint2text as sp
from sharepoint2text.parsing.mime_types import is_supported_mime_type
from sharepoint2text.parsing.models import TableOfContents, TocEntry

tc = TestCase()
RESOURCES = Path(__file__).parent / "resources"
MODERN = RESOURCES / "modern_ms"


def test_public_toc_types() -> None:
    """Expose the same navigation records through the top-level API."""
    tc.assertIs(TableOfContents, sp.TableOfContents)
    tc.assertIs(TocEntry, sp.TocEntry)
    tc.assertTrue({"TableOfContents", "TocEntry"} <= set(sp.__all__))


@pytest.mark.parametrize(
    ("filename", "media_type", "expected"),
    [
        (
            "word/sample.docm",
            "application/vnd.ms-word.document.macroEnabled.12",
            "docm",
        ),
        ("excel/sample.xlsm", "application/vnd.ms-excel.sheet.macroEnabled.12", "xlsm"),
        (
            "powerpoint/sample.pptm",
            "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
            "pptm",
        ),
        (
            "excel/excel.xlsb",
            "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
            "xlsb",
        ),
    ],
)
def test_office_mime_routing(filename: str, media_type: str, expected: str) -> None:
    """Resolve advertised Office MIME types independent of case and parameters."""
    raw = (MODERN / filename).read_bytes()
    for hint in (media_type, f' {media_type.upper()} ; name="report; copy"'):
        with tc.subTest(hint=hint):
            (document,) = sp.read_bytes(raw, mime_type=hint)
            tc.assertEqual(expected, document.format)
            tc.assertTrue(is_supported_mime_type(hint))


def test_parameterized_mime_fallback_and_extension_precedence() -> None:
    """Normalize MIME fallback without overriding a supported explicit filename."""
    hint = " Text/Plain ; charset=UTF-8 "
    (document,) = sp.read_bytes(b"Text", extension="item.unknown", mime_type=hint)
    tc.assertEqual("txt", document.format)
    tc.assertEqual("Text", document.full_text)
    (preferred,) = sp.read_bytes(b"Text", extension="md", mime_type=hint)
    tc.assertEqual("md", preferred.format)
    tc.assertTrue(is_supported_mime_type(hint))
    for invalid in (None, "", " ", "; charset=utf-8", "application/unknown; name=a"):
        with tc.subTest(invalid=invalid):
            tc.assertFalse(is_supported_mime_type(invalid))


def test_word_identifies_macro_enabled_documents() -> None:
    """Preserve DOCM identity for disk and case-insensitive bytes routing."""
    path = MODERN / "word/sample.docm"
    (document,) = sp.read_file(path)
    tc.assertEqual("docm", document.format)
    (document,) = sp.read_bytes(path.read_bytes(), extension="FILE.DOCM")
    tc.assertEqual("docm", document.format)
    (regular,) = sp.read_file(MODERN / "word/word_structure.docx")
    tc.assertEqual("docx", regular.format)


@pytest.mark.parametrize("subject", ["Finance", None])
def test_excel_subject_and_description(subject: str | None) -> None:
    """Keep the workbook description separate even when the subject is missing."""
    workbook = Workbook()
    workbook.properties.subject = subject
    workbook.properties.description = "For review"
    data = io.BytesIO()
    workbook.save(data)

    (document,) = sp.read_bytes(data, extension="xlsx")

    tc.assertEqual(subject, document.metadata.subject)
    tc.assertEqual("For review", document.metadata.properties["xlsx.description"])


@pytest.mark.parametrize("extension", ["xlsx", "xlsm"])
def test_excel_sheet_visibility(extension: str) -> None:
    """Expose visible, hidden and very hidden worksheets without dropping data."""
    workbook = Workbook()
    workbook.active.title = "Summary"
    workbook.create_sheet("Rates").sheet_state = "hidden"
    workbook.create_sheet("Notes").sheet_state = "veryHidden"
    data = io.BytesIO()
    workbook.save(data)

    (document,) = sp.read_bytes(data, extension=extension)

    tc.assertEqual(
        ["Summary", "Rates", "Notes"], [t.name for t in document.iter_tables()]
    )
    tc.assertIs(False, document.units[0].properties["xlsx.hidden"])
    tc.assertIs(True, document.units[1].properties["xlsx.hidden"])
    tc.assertIs(True, document.units[2].properties["xlsx.hidden"])


def test_xls_sheet_name_and_visibility() -> None:
    """Carry the legacy worksheet name into its table and expose visibility."""
    (document,) = sp.read_file(RESOURCES / "legacy_ms/mwe.xls")
    tc.assertEqual("Sheet1", document.units[0].tables[0].name)
    tc.assertIs(False, document.units[0].properties["xls.hidden"])


def test_binary_excel_metadata_and_visibility() -> None:
    """Read workbook core properties and visibility for binary Excel sheets."""
    (document,) = sp.read_file(MODERN / "excel/excel.xlsb")
    tc.assertEqual("William Hart", document.metadata.author)
    tc.assertEqual("2008-02-19T00:48:51", document.metadata.created)
    tc.assertEqual(
        [False, False, False],
        [unit.properties["xlsb.hidden"] for unit in document.units],
    )


def _archived_word_document(extension: str) -> io.BytesIO:
    """Wrap the annotated Word fixture in the selected container."""
    raw = (MODERN / "word/sample_with_comment_and_table.docx").read_bytes()
    source = io.BytesIO()
    if extension == "zip":
        with zipfile.ZipFile(source, "w") as archive:
            archive.writestr("draft.docx", raw)
    else:
        mode = "w:gz" if extension == "tar.gz" else "w"
        with tarfile.open(fileobj=source, mode=mode) as bundle:
            info = tarfile.TarInfo("draft.docx")
            info.size = len(raw)
            bundle.addfile(info, io.BytesIO(raw))
    return source


@pytest.mark.parametrize("extension", ["zip", "tar", "tar.gz"])
def test_archive_annotation_options_are_per_call(extension: str) -> None:
    """Keep cached member extractors separate for each annotation setting."""
    source = _archived_word_document(extension)
    text = (
        "Hello World!\nAn image of space\nIncome\ntax\n119\n19\n"
        "Another sentence after the table.\n"
        r"$$\frac{3}{4}\times4=\sqrt{9}$$"
    )
    comment = "\n[Comment: User@2025-12-28T09:16:57Z: Nice!]"
    for enabled in (False, True, False):
        with tc.subTest(enabled=enabled):
            (document,) = sp.read_bytes(
                source,
                extension=extension,
                extract_annotations=enabled,
                ignore_images=True,
            )
            tc.assertEqual(text + (comment if enabled else ""), document.full_text)
            tc.assertEqual([], list(document.iter_images()))


@pytest.mark.parametrize("extension", ["eml", "mbox"])
def test_html_mail_preserves_raw_body_and_renders_text(extension: str) -> None:
    """Use decoded HTML for readable text, regardless of embedded charset hints."""
    html = '<html><head><meta charset="windows-1252"></head><body><p>Café &amp; <b>tea</b></p><script>hidden</script></body></html>'
    message = (
        "From: sender@example.org\nMIME-Version: 1.0\n"
        "Content-Type: text/html; charset=utf-8\n\n" + html
    )
    if extension == "mbox":
        message = "From sender@example.org Fri Jan  2 00:00:00 2026\n" + message + "\n"

    (document,) = sp.read_bytes(message.encode(), extension=extension)

    tc.assertEqual("Café & tea", document.full_text)
    tc.assertEqual("Café & tea", document.units[0].text)
    tc.assertEqual("html", document.units[0].properties[f"{extension}.body_type"])
    tc.assertEqual(html, document.properties[f"{extension}.body_html"])


def test_empty_msg_html_does_not_leak_markup() -> None:
    """Keep an HTML message with only invisible separators empty."""
    (document,) = sp.read_file(RESOURCES / "mails/msg_with_attachment.msg")
    tc.assertEqual("", document.full_text)
    tc.assertEqual("html", document.units[0].properties["msg.body_type"])


def test_mail_prefers_plain_text_alternative() -> None:
    """Use the author's plain version when both message bodies exist."""
    data = (
        b'From: sender@example.org\nMIME-Version: 1.0\nContent-Type: multipart/alternative; boundary="part"\n\n'
        b"--part\nContent-Type: text/plain\n\nPlain version\n"
        b"--part\nContent-Type: text/html\n\n<p>HTML version</p>\n--part--\n"
    )
    (document,) = sp.read_bytes(data, extension="eml")
    tc.assertEqual("Plain version", document.full_text)
    tc.assertEqual("<p>HTML version</p>", document.properties["eml.body_html"])


@pytest.mark.parametrize("filename", ["excel/mwe.xlsx", "excel/sample.xlsm"])
def test_empty_core_properties_do_not_invent_metadata(filename: str) -> None:
    """Leave missing authors and timestamps empty across repeated reads."""
    (document,) = sp.read_file(MODERN / filename)
    tc.assertEqual(sp.DocumentMetadata(), document.metadata)


def test_xlsb_hidden_sheets_and_missing_metadata() -> None:
    """Preserve both hidden states in a copy of the binary fixture without metadata."""
    source = io.BytesIO()
    # The fixture has three BrtBundleSh records, each with a 36-byte payload.
    sheet_record = b"\x9c\x01\x24"
    with (
        zipfile.ZipFile(MODERN / "excel/excel.xlsb") as original,
        zipfile.ZipFile(source, "w") as modified,
    ):
        for name in original.namelist():
            if name == "docProps/core.xml":
                continue
            data = original.read(name)
            if name == "xl/workbook.bin":
                prefix, first, second, third = data.split(sheet_record)
                data = sheet_record.join(
                    [prefix, first, b"\x01" + second[1:], b"\x02" + third[1:]]
                )
            modified.writestr(name, data)

    (document,) = sp.read_bytes(source, extension="xlsb")

    tc.assertEqual(sp.DocumentMetadata(), document.metadata)
    tc.assertIs(False, document.units[0].properties["xlsb.hidden"])
    tc.assertIs(True, document.units[1].properties["xlsb.hidden"])
    tc.assertIs(True, document.units[2].properties["xlsb.hidden"])


def test_empty_mail_alternatives_do_not_leak_invisible_text() -> None:
    """Keep invisible placeholder text out of the extracted body."""
    (document,) = sp.read_file(RESOURCES / "mails/msg_with_attachment.eml")
    tc.assertEqual("", document.full_text)


def test_presentation_comments_in_a_zip() -> None:
    """Include slide comments when annotations are requested on an archive."""
    source = io.BytesIO()
    with zipfile.ZipFile(source, "w") as archive:
        archive.write(MODERN / "powerpoint/pptx_formula_image.pptx", "slides.pptx")

    (document,) = sp.read_bytes(source, extension="zip", extract_annotations=True)

    tc.assertEqual(
        "The slide title\nThe first text line\n\n\n\n\nThe last text line\n"
        "[Comment: 0@2025-12-28T11:15:49.694: Not second?]\nA beach\n"
        r"$$f(x)=\frac{1}{\sqrt{2\pi\sigma^{2}}}e^{-\frac{(x-\mu)^{2}}{2\sigma^{2}}}$$",
        document.full_text,
    )
