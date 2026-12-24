"""Exercise Word field handling independently of localized document text."""

from io import BytesIO
from zipfile import ZipFile

from sharepoint2text.parsing.extractors.ms_modern.docx_extractor import read_docx
from sharepoint2text.parsing.extractors.ms_modern.ooxml_namespaces import W_NS
from sharepoint2text.parsing.models import (
    ExtractedDocument,
    TableOfContents,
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
    (first_table, second_table) = document.tables_of_contents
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
