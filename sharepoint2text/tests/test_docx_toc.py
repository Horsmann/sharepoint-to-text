"""Exercise Word field handling independently of localized document text."""

from io import BytesIO
from zipfile import ZipFile

from sharepoint2text.parsing.extractors.ms_modern.docx_extractor import read_docx
from sharepoint2text.parsing.extractors.ms_modern.ooxml_namespaces import W_NS
from sharepoint2text.parsing.models import (
    ExtractedDocument,
    TocEntry,
    document_from_dict,
    document_to_dict,
)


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
    document.toc.append(TocEntry(name="Overview"))
    restored = document_from_dict(document_to_dict(document))
    assert restored.toc[0].name == "Overview"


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
    (root,) = document.toc
    assert (root.level, root.name, root.page) == ("第一章", "概要", "iv")
    (child,) = root.sections
    assert (child.level, child.name, child.page) == ("", "2026 年", "v")
    assert document_from_dict(document_to_dict(document)).toc == document.toc


def test_toc_requires_word_field() -> None:
    """Ignore paragraphs that only resemble table of contents entries."""
    document = _document(
        """
        <w:p><w:pPr><w:pStyle w:val="子"/></w:pPr>
        <w:r><w:t>1.2</w:t><w:tab/><w:t>本文</w:t><w:tab/><w:t>3</w:t></w:r></w:p>
    """
    )
    assert document.toc == []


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
    first, second = document.toc
    assert (first.level, first.name, first.page) == ("١", "تمهيد", "")
    assert (second.level, second.name, second.page) == ("", "内容", "１２")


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
    first, last = document.toc
    assert first.text == "1. Start\n\n1.1. Detail\nSome\u00a0text\nCell"
    assert first.sections[0].text == "1.1. Detail\nSome\u00a0text\nCell"
    assert last.text == "2. End\nLast"
    assert document_from_dict(document_to_dict(document)).toc == document.toc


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
    assert document.toc[0].text == "Appendix\nNotes"
