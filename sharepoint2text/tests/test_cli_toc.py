"""Verify that CLI unit exports keep document navigation separate from page text."""

import json
from io import StringIO
from pathlib import Path
from unittest import TestCase

import pytest

import sharepoint2text as sp
from sharepoint2text.cli import _build_parser, _write_stream, main
from sharepoint2text.tests.test_epub_toc import _book

tc = TestCase()
NAVIGATION = """<html><body><nav role="doc-toc"><h2>Contents</h2><ol>
<li><a href="../Text/part%201.xhtml#one">Start</a><ol>
<li><a href="../Text/part%201.xhtml#two">Topic</a></li></ol></li>
</ol></nav></body></html>"""
CONTENTS = {
    "name": "Contents",
    "entries": [
        {
            "name": "Start",
            "text": "Intro\n\nFirst.",
            "footnote": [],
            "level": "",
            "start_page": "",
            "sections": [
                {
                    "name": "Topic",
                    "text": "Detail\n\nSecond.",
                    "footnote": [],
                    "level": "",
                    "start_page": "",
                    "sections": [],
                }
            ],
        }
    ],
}


@pytest.mark.parametrize("flag", ["--json-unit", "--jsonl-unit"])
def test_unit_output_excludes_bookmark_text(flag: str) -> None:
    """Keep distinct page texts without copying the chapter into either page.

    Args:
        flag: Unit output format to exercise.
    """
    chapter = sp.TocEntry("Chapter", text="First\nSecond")
    document = sp.ExtractedDocument(
        "pdf",
        units=[sp.ContentUnit(1, "page", "First"), sp.ContentUnit(2, "page", "Second")],
        tables_of_contents=[sp.TableOfContents(entries=[chapter])],
    )
    args = _build_parser().parse_args(["-f", "report.pdf", flag])
    output = StringIO()

    _write_stream(iter([document]), output, args)

    if flag == "--jsonl-unit":
        records = [json.loads(line) for line in output.getvalue().splitlines()]
    else:
        records = json.loads(output.getvalue())
    first, second = records
    tc.assertEqual([], first["document"]["tables_of_contents"])
    first_page = sp.document_from_dict(first).units
    tc.assertEqual([sp.ContentUnit(1, "page", "First")], first_page)
    tc.assertEqual([], second["document"]["tables_of_contents"])
    second_page = sp.document_from_dict(second).units
    tc.assertEqual([sp.ContentUnit(2, "page", "Second")], second_page)
    tc.assertEqual([sp.TableOfContents(entries=[chapter])], document.tables_of_contents)


def test_epub_unit_excludes_flat_navigation(tmp_path: Path) -> None:
    """Keep the chapter and its location without duplicating EPUB navigation.

    Args:
        tmp_path: Temporary directory for the book and its unit output.
    """
    path = tmp_path / "book.epub"
    path.write_bytes(_book(NAVIGATION))
    output = tmp_path / "chapter.jsonl"

    tc.assertEqual(0, main(["-f", str(path), "--jsonl-unit", "-o", str(output)]))
    document = sp.document_from_json(output.read_text(encoding="utf-8"))
    tc.assertEqual([], document.tables_of_contents)
    tc.assertEqual({}, document.properties)
    (chapter,) = document.units
    tc.assertEqual("Intro\n\nFirst.\n\nDetail\n\nSecond.", chapter.text)
    tc.assertEqual({"epub.href": "Book/Text/part 1.xhtml"}, chapter.properties)


@pytest.mark.parametrize("flags", [[], ["--jsonl"], ["--json"]])
def test_toc_only_output(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], flags: list[str]
) -> None:
    """Write only the original table with its nested entries and section text.

    Args:
        tmp_path: Temporary directory for the test book.
        capsys: Captured CLI output.
        flags: Optional JSON format override.
    """
    path = tmp_path / "book.epub"
    path.write_bytes(_book(NAVIGATION))

    tc.assertEqual(0, main(["-f", str(path), "--toc", *flags]))
    output = capsys.readouterr()
    tc.assertEqual("", output.err)
    if flags == ["--json"]:
        tc.assertEqual([CONTENTS], json.loads(output.out))
    else:
        tc.assertEqual(json.dumps(CONTENTS, separators=(",", ":")) + "\n", output.out)


def test_toc_stream_keeps_table_order_across_documents() -> None:
    """Write one line per table and skip documents with no table."""
    first = sp.ExtractedDocument(
        "docx",
        tables_of_contents=[sp.TableOfContents("One"), sp.TableOfContents("Two")],
    )
    second = sp.ExtractedDocument("txt", units=[sp.ContentUnit(1, "document", "Body")])
    third = sp.ExtractedDocument(
        "odt", tables_of_contents=[sp.TableOfContents("Three")]
    )
    args = _build_parser().parse_args(["-d", "books", "--toc"])
    output = StringIO()

    _write_stream(iter([first, second, third]), output, args)

    tc.assertEqual(
        '{"name":"One","entries":[]}\n'
        '{"name":"Two","entries":[]}\n'
        '{"name":"Three","entries":[]}\n',
        output.getvalue(),
    )


@pytest.mark.parametrize(
    ("flags", "suffix", "expected"), [([], ".jsonl", ""), (["--json"], ".json", "[]\n")]
)
def test_toc_mirrors_files_without_navigation(
    tmp_path: Path, flags: list[str], suffix: str, expected: str
) -> None:
    """Mirror sources without a table as an empty result in the chosen format.

    Args:
        tmp_path: Temporary directory for the input and mirrored output.
        flags: Optional JSON format override.
        suffix: Expected output file extension.
        expected: Exact contents of the empty output.
    """
    source = tmp_path / "in"
    source.mkdir()
    (source / "plain.txt").write_text("Body", encoding="utf-8")
    output = tmp_path / "out"

    tc.assertEqual(0, main(["-d", str(source), "--toc", *flags, "-o", str(output)]))
    tc.assertEqual(expected, (output / ("plain" + suffix)).read_text(encoding="utf-8"))


@pytest.mark.parametrize("flag", ["-u", "--json-unit", "--jsonl-unit", "--markdown"])
def test_toc_rejects_conflicting_modes(
    flag: str, capsys: pytest.CaptureFixture[str]
) -> None:
    """Reject conflicting output selections before opening the input.

    Args:
        flag: Output option incompatible with the table of contents.
        capsys: Captured CLI output.
    """
    tc.assertEqual(2, main(["-f", "unused.pdf", "--toc", flag]))
    tc.assertEqual("", capsys.readouterr().out)
