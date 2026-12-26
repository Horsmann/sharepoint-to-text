"""Verify extractor selection and consistent results across file, MIME, and container routes."""

import io
import logging
import tarfile
import unittest
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook

import sharepoint2text as sp
from sharepoint2text.parsing.exceptions import ExtractionFileFormatNotSupportedError
from sharepoint2text.parsing.extractors.archive_extractor import read_archive
from sharepoint2text.parsing.extractors.csv_extractor import read_csv
from sharepoint2text.parsing.extractors.epub_extractor import read_epub
from sharepoint2text.parsing.extractors.html_extractor import read_html
from sharepoint2text.parsing.extractors.mail.eml_email_extractor import (
    read_eml_format_mail,
)
from sharepoint2text.parsing.extractors.mail.mbox_email_extractor import (
    read_mbox_format_mail,
)
from sharepoint2text.parsing.extractors.mail.msg_email_extractor import (
    read_msg_format_mail,
)
from sharepoint2text.parsing.extractors.mhtml_extractor import read_mhtml
from sharepoint2text.parsing.extractors.ms_legacy.doc_extractor import read_doc
from sharepoint2text.parsing.extractors.ms_legacy.ppt_extractor import read_ppt
from sharepoint2text.parsing.extractors.ms_legacy.rtf_extractor import read_rtf
from sharepoint2text.parsing.extractors.ms_legacy.xls_extractor import read_xls
from sharepoint2text.parsing.extractors.ms_modern.docx_extractor import read_docx
from sharepoint2text.parsing.extractors.ms_modern.pptx_extractor import read_pptx
from sharepoint2text.parsing.extractors.ms_modern.xlsx_extractor import read_xlsx
from sharepoint2text.parsing.extractors.open_office.odf_extractor import read_odf
from sharepoint2text.parsing.extractors.open_office.odg_extractor import read_odg
from sharepoint2text.parsing.extractors.open_office.odp_extractor import read_odp
from sharepoint2text.parsing.extractors.open_office.ods_extractor import read_ods
from sharepoint2text.parsing.extractors.open_office.odt_extractor import read_odt
from sharepoint2text.parsing.extractors.pdf.pdf_extractor import read_pdf
from sharepoint2text.parsing.extractors.plain_extractor import read_plain_text
from sharepoint2text.parsing.mime_types import is_supported_mime_type
from sharepoint2text.parsing.models import TableOfContents, TocEntry
from sharepoint2text.parsing.router import _get_extractor, is_supported_file

logger = logging.getLogger(__name__)

tc = unittest.TestCase()
RESOURCES = Path(__file__).parent / "resources"
MODERN = RESOURCES / "modern_ms"


def test_is_supported() -> None:
    """Check which filename extensions the router supports."""
    # supported
    tc.assertTrue(is_supported_file("myfile.ppt"))
    tc.assertTrue(is_supported_file("myfile.pptx"))
    tc.assertTrue(is_supported_file("myfile.xls"))
    tc.assertTrue(is_supported_file("myfile.xlsx"))
    tc.assertTrue(is_supported_file("myfile.xlsb"))
    tc.assertTrue(is_supported_file("myfile.doc"))
    tc.assertTrue(is_supported_file("myfile.docx"))
    # Office templates / slide shows (aliases)
    tc.assertTrue(is_supported_file("myfile.dot"))
    tc.assertTrue(is_supported_file("myfile.dotx"))
    tc.assertTrue(is_supported_file("myfile.dotm"))
    tc.assertTrue(is_supported_file("myfile.xlt"))
    tc.assertTrue(is_supported_file("myfile.xltx"))
    tc.assertTrue(is_supported_file("myfile.xltm"))
    tc.assertTrue(is_supported_file("myfile.xlsb"))
    tc.assertTrue(is_supported_file("myfile.pot"))
    tc.assertTrue(is_supported_file("myfile.potx"))
    tc.assertTrue(is_supported_file("myfile.potm"))
    tc.assertTrue(is_supported_file("myfile.pps"))
    tc.assertTrue(is_supported_file("myfile.ppsx"))
    tc.assertTrue(is_supported_file("myfile.ppsm"))
    tc.assertTrue(is_supported_file("myfile.pdf"))
    tc.assertTrue(is_supported_file("myfile.eml"))
    tc.assertTrue(is_supported_file("myfile.msg"))
    tc.assertTrue(is_supported_file("myfile.mbox"))
    tc.assertTrue(is_supported_file("myfile.txt"))
    tc.assertTrue(is_supported_file("myfile.md"))
    tc.assertTrue(is_supported_file("myfile.csv"))
    tc.assertTrue(is_supported_file("myfile.tsv"))
    tc.assertTrue(is_supported_file("myfile.rtf"))
    tc.assertTrue(is_supported_file("myfile.html"))
    tc.assertTrue(is_supported_file("myfile.htm"))
    tc.assertTrue(is_supported_file("myfile.HTML"))
    tc.assertTrue(is_supported_file("myfile.HTM"))
    tc.assertTrue(is_supported_file("myfile.odt"))
    tc.assertTrue(is_supported_file("myfile.odp"))
    tc.assertTrue(is_supported_file("myfile.ods"))
    tc.assertTrue(is_supported_file("myfile.odg"))
    tc.assertTrue(is_supported_file("myfile.odf"))
    # OpenDocument templates (aliases)
    tc.assertTrue(is_supported_file("myfile.ott"))
    tc.assertTrue(is_supported_file("myfile.otp"))
    tc.assertTrue(is_supported_file("myfile.ots"))
    tc.assertTrue(is_supported_file("myfile.epub"))
    tc.assertTrue(is_supported_file("myfile.mhtml"))
    tc.assertTrue(is_supported_file("myfile.mht"))
    # Macro-enabled Office formats
    tc.assertTrue(is_supported_file("myfile.docm"))
    tc.assertTrue(is_supported_file("myfile.xlsm"))
    tc.assertTrue(is_supported_file("myfile.pptm"))
    # Archive formats
    tc.assertTrue(is_supported_file("myfile.zip"))
    tc.assertTrue(is_supported_file("myfile.tar"))
    tc.assertTrue(is_supported_file("myfile.tar.gz"))
    tc.assertTrue(is_supported_file("myfile.tgz"))
    tc.assertTrue(is_supported_file("myfile.tar.bz2"))
    tc.assertTrue(is_supported_file("myfile.tbz2"))
    tc.assertTrue(is_supported_file("myfile.tar.xz"))
    tc.assertTrue(is_supported_file("myfile.txz"))
    # Check that archive extensions are supported
    tc.assertTrue(is_supported_file("documents.zip"))
    tc.assertTrue(is_supported_file("archive.tar"))
    tc.assertTrue(is_supported_file("archive.tar.gz"))
    tc.assertTrue(is_supported_file("archive.tgz"))
    tc.assertTrue(is_supported_file("archive.tar.bz2"))
    tc.assertTrue(is_supported_file("archive.tbz2"))
    tc.assertTrue(is_supported_file("archive.tar.xz"))
    tc.assertTrue(is_supported_file("archive.txz"))
    tc.assertTrue(is_supported_file("myfile.7z"))
    tc.assertFalse(is_supported_file("archive.gz"))
    tc.assertFalse(is_supported_file("archive.bz2"))
    tc.assertFalse(is_supported_file("archive.xz"))
    # not supported
    tc.assertFalse(is_supported_file("myfile.rar"))
    tc.assertFalse(is_supported_file("myfile.exe"))
    tc.assertFalse(is_supported_file("myfile.bat"))


def test_router() -> None:
    """Verify that supported extensions select the expected extractors."""

    # xls
    func = _get_extractor("myfile.xls")
    tc.assertEqual(read_xls, func)
    func = _get_extractor("myfile.xlt")
    tc.assertEqual(read_xls, func)

    # xlsx
    func = _get_extractor("myfile.xlsx")
    tc.assertEqual(read_xlsx, func)
    func = _get_extractor("myfile.xltx")
    tc.assertEqual(read_xlsx, func)

    # xlsb
    func = _get_extractor("myfile.xlsb")
    tc.assertEqual(read_xlsx, func)

    # pdf
    func = _get_extractor("myfile.pdf")
    tc.assertEqual(read_pdf, func)

    # ppt
    func = _get_extractor("myfile.ppt")
    tc.assertEqual(read_ppt, func)
    func = _get_extractor("myfile.pot")
    tc.assertEqual(read_ppt, func)
    func = _get_extractor("myfile.pps")
    tc.assertEqual(read_ppt, func)

    # pptx
    func = _get_extractor("myfile.pptx")
    tc.assertEqual(read_pptx, func)
    func = _get_extractor("myfile.potx")
    tc.assertEqual(read_pptx, func)
    func = _get_extractor("myfile.ppsx")
    tc.assertEqual(read_pptx, func)

    # doc
    func = _get_extractor("myfile.doc")
    tc.assertEqual(read_doc, func)
    func = _get_extractor("myfile.dot")
    tc.assertEqual(read_doc, func)

    # docx
    func = _get_extractor("myfile.docx")
    tc.assertEqual(read_docx, func)
    func = _get_extractor("myfile.dotx")
    tc.assertEqual(read_docx, func)

    # json
    func = _get_extractor("myfile.json")
    tc.assertEqual(read_plain_text, func)

    # txt
    func = _get_extractor("myfile.txt")
    tc.assertEqual(read_plain_text, func)

    # md
    func = _get_extractor("myfile.md")
    tc.assertEqual(read_plain_text, func)

    # csv
    func = _get_extractor("myfile.csv")
    tc.assertEqual(read_csv, func)

    # tsv
    func = _get_extractor("myfile.tsv")
    tc.assertEqual(read_csv, func)

    # rtf
    func = _get_extractor("myfile.rtf")
    tc.assertEqual(read_rtf, func)

    # open office - document - odt
    func = _get_extractor("myfile.odt")
    tc.assertEqual(read_odt, func)
    func = _get_extractor("myfile.ott")
    tc.assertEqual(read_odt, func)

    # open office - presentation - odp
    func = _get_extractor("myfile.odp")
    tc.assertEqual(read_odp, func)
    func = _get_extractor("myfile.otp")
    tc.assertEqual(read_odp, func)

    # open office - spreadsheet - ods
    func = _get_extractor("myfile.ods")
    tc.assertEqual(read_ods, func)
    func = _get_extractor("myfile.ots")
    tc.assertEqual(read_ods, func)

    # open office - drawing - odg
    func = _get_extractor("myfile.odg")
    tc.assertEqual(read_odg, func)

    # open office - formula - odf
    func = _get_extractor("myfile.odf")
    tc.assertEqual(read_odf, func)

    # html
    func = _get_extractor("myfile.html")
    tc.assertEqual(read_html, func)

    # htm
    func = _get_extractor("myfile.htm")
    tc.assertEqual(read_html, func)

    # msg
    func = _get_extractor("myfile.msg")
    tc.assertEqual(read_msg_format_mail, func)

    # eml
    func = _get_extractor("myfile.eml")
    tc.assertEqual(read_eml_format_mail, func)

    # mbox
    func = _get_extractor("myfile.mbox")
    tc.assertEqual(read_mbox_format_mail, func)

    # epub
    func = _get_extractor("myfile.epub")
    tc.assertEqual(read_epub, func)

    # mhtml
    func = _get_extractor("myfile.mhtml")
    tc.assertEqual(read_mhtml, func)

    # mht (alias for mhtml)
    func = _get_extractor("myfile.mht")
    tc.assertEqual(read_mhtml, func)

    # Macro-enabled Office formats (use same extractors as non-macro)
    # docm -> read_docx
    func = _get_extractor("myfile.docm")
    tc.assertEqual(read_docx, func)
    func = _get_extractor("myfile.dotm")
    tc.assertEqual(read_docx, func)

    # xlsm -> read_xlsx
    func = _get_extractor("myfile.xlsm")
    tc.assertEqual(read_xlsx, func)
    func = _get_extractor("myfile.xltm")
    tc.assertEqual(read_xlsx, func)

    # pptm -> read_pptx
    func = _get_extractor("myfile.pptm")
    tc.assertEqual(read_pptx, func)
    func = _get_extractor("myfile.potm")
    tc.assertEqual(read_pptx, func)
    func = _get_extractor("myfile.ppsm")
    tc.assertEqual(read_pptx, func)

    # zip -> read_archive
    func = _get_extractor("myfile.zip")
    tc.assertEqual(read_archive, func)

    # tar -> read_archive
    func = _get_extractor("myfile.tar")
    tc.assertEqual(read_archive, func)

    # tar.gz -> read_archive
    func = _get_extractor("myfile.tar.gz")
    tc.assertEqual(read_archive, func)

    # 7z -> read_archive
    func = _get_extractor("myfile.7z")
    tc.assertEqual(read_archive, func)

    tc.assertRaises(
        ExtractionFileFormatNotSupportedError,
        _get_extractor,
        "not_supported.misc",
    )

    tc.assertRaises(
        ExtractionFileFormatNotSupportedError,
        _get_extractor,
        "i-have-no-file-type",
    )


def test_router_force_plain_text() -> None:
    """Route unknown or missing extensions to the plain text extractor on request."""
    func = _get_extractor(
        "not_supported.misc", options=sp.ExtractionOptions(force_plain_text=True)
    )
    tc.assertEqual(read_plain_text, func)

    func = _get_extractor(
        "i-have-no-file-type", options=sp.ExtractionOptions(force_plain_text=True)
    )
    tc.assertEqual(read_plain_text, func)

    func = _get_extractor(
        "afile.dzs", options=sp.ExtractionOptions(force_plain_text=True)
    )
    tc.assertEqual(read_plain_text, func)


def test_router_accepts_path_objects() -> None:
    """Accept path objects for format checks and extractor selection."""
    tc.assertTrue(is_supported_file(Path("myfile.pdf")))
    tc.assertTrue(is_supported_file(Path("myfile.tar.gz")))
    tc.assertFalse(is_supported_file(Path("myfile.unsupported")))

    func = _get_extractor(Path("myfile.pdf"))
    tc.assertEqual(read_pdf, func)


def test_router_error_message_contains_path_and_extension() -> None:
    """Include the path and extension in unsupported format errors."""
    try:
        _get_extractor(Path("no_extension"))
    except ExtractionFileFormatNotSupportedError as exc:
        message = str(exc)
        tc.assertIn("no_extension", message)
        tc.assertIn("extension: <none>", message)
        tc.assertIn("MIME: <unknown>", message)
    else:
        tc.fail("Expected ExtractionFileFormatNotSupportedError")


def test_unsupported_type_is_raised_without_duplicate_warning(
    caplog: pytest.LogCaptureFixture,
) -> None:
    """Leave unsupported-file reporting to the caller handling the exception."""
    with (
        caplog.at_level(logging.WARNING, logger="sharepoint2text.parsing.router"),
        pytest.raises(ExtractionFileFormatNotSupportedError),
    ):
        _get_extractor("unsupported.misc")

    assert not caplog.records


# Format consistency across extraction routes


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
                options=sp.ExtractionOptions(
                    annotations_in_text=enabled, include_images=False
                ),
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

    (document,) = sp.read_bytes(
        source, extension="zip", options=sp.ExtractionOptions(annotations_in_text=True)
    )

    tc.assertEqual(
        "The slide title\nThe first text line\n\n\n\n\nThe last text line\n"
        "[Comment: 0@2025-12-28T11:15:49.694: Not second?]\nA beach\n"
        r"$$f(x)=\frac{1}{\sqrt{2\pi\sigma^{2}}}e^{-\frac{(x-\mu)^{2}}{2\sigma^{2}}}$$",
        document.full_text,
    )
