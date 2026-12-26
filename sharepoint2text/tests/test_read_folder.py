"""Tests for the read_folder() batch extraction function."""

import glob
import logging
import tempfile
import unittest
from pathlib import Path
from typing import Any, Iterator, cast

import pytest

from sharepoint2text import (
    BatchFileResult,
    ExtractedDocument,
    ExtractionOptions,
    read_folder,
)

tc = unittest.TestCase()
tc.maxDiff = None

# Path to test resources
RESOURCES_PATH = Path("sharepoint2text/tests/resources")


def _is_normalized_document(obj: Any) -> bool:
    """Return whether an object is a normalized public extraction result."""
    return isinstance(obj, ExtractedDocument)


def test_read_folder_with_specific_extensions() -> None:
    """read_folder should extract only files matching the specified extensions."""
    # Use the plain_text folder which has .txt files
    results = list(
        read_folder(
            RESOURCES_PATH / "plain_text",
            extensions=[".txt"],
            recursive=True,
        )
    )

    tc.assertGreater(len(results), 0)
    for result in results:
        tc.assertTrue(
            _is_normalized_document(result),
            f"Result should be an ExtractedDocument: {type(result)}",
        )
        tc.assertTrue(
            result.source.path is not None and result.source.path.endswith(".txt"),
            f"Expected .txt file, got: {result.source.path}",
        )


def test_read_folder_with_multiple_extensions() -> None:
    """read_folder should handle multiple extensions."""
    results = list(
        read_folder(
            RESOURCES_PATH / "modern_ms",
            extensions=[".docx", ".xlsx"],
            recursive=True,
        )
    )

    tc.assertGreater(len(results), 0)
    for result in results:
        file_path = result.source.path or ""
        tc.assertTrue(
            file_path.endswith(".docx") or file_path.endswith(".xlsx"),
            f"Expected .docx or .xlsx file, got: {file_path}",
        )


def test_read_folder_matches_compound_archive_suffix() -> None:
    """Match a compressed TAR when its complete compound suffix is requested."""
    results = list(
        read_folder(
            RESOURCES_PATH / "archives",
            extensions=[".tar.gz"],
            recursive=False,
        )
    )

    tc.assertEqual(1, len(results))
    tc.assertIn("test_archive.tar.gz!/", results[0].source.path or "")


def test_read_folder_all_supported() -> None:
    """read_folder by default should extract all supported files."""
    results = list(
        read_folder(
            RESOURCES_PATH / "plain_text",
            recursive=True,
        )
    )

    tc.assertGreater(len(results), 0)
    for result in results:
        tc.assertTrue(
            _is_normalized_document(result),
            f"Result should be an ExtractedDocument: {type(result)}",
        )


def test_read_folder_rejects_old_selection_arguments() -> None:
    """Reject the former selection flags individually and together."""
    for settings in (
        {"suffixes": [".txt"]},
        {"extract_all_supported": True},
        {"suffixes": [".txt"], "extract_all_supported": True},
    ):
        with tc.subTest(settings=settings), tc.assertRaises(TypeError):
            read_folder(RESOURCES_PATH, **cast(Any, settings))


def test_read_folder_reports_only_supported_files_by_default(tmp_path: Path) -> None:
    """Report each supported file when the caller omits the extension filter.

    Args:
        tmp_path: Temporary directory for supported and unknown files.
    """
    path = tmp_path / "report.txt"
    path.write_bytes(b"Report")
    (tmp_path / "skip.unknown").write_bytes(b"Unknown")
    reports: list[BatchFileResult] = []
    (document,) = read_folder(tmp_path, on_file_result=reports.append)
    tc.assertEqual("Report", document.full_text)
    tc.assertEqual([BatchFileResult(path, 1)], reports)


def test_read_folder_rejects_invalid_result_callback_eagerly() -> None:
    """Reject a non-callable reporting callback when the API is called."""
    with pytest.raises(TypeError, match="on_file_result must be callable or None"):
        read_folder(
            RESOURCES_PATH,
            extensions=[".txt"],
            on_file_result=cast(Any, object()),
        )


def test_read_folder_nonexistent_folder() -> None:
    """read_folder should raise FileNotFoundError for non-existent folder."""
    with tc.assertRaises(FileNotFoundError):
        read_folder("/nonexistent/path/to/folder", extensions=[".txt"])


def test_read_folder_file_instead_of_folder() -> None:
    """read_folder should raise NotADirectoryError when path is a file."""
    # Use an actual file path
    file_path = RESOURCES_PATH / "plain_text" / "lorem_ipsum.txt"
    if file_path.exists():
        with tc.assertRaises(NotADirectoryError):
            read_folder(file_path, extensions=[".txt"])


def test_read_folder_non_recursive() -> None:
    """read_folder with recursive=False should only look in the top folder."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)

        # Create files at root level
        (tmpdir_path / "root.txt").write_text("root content")

        # Create files in subdirectory
        subdir = tmpdir_path / "subdir"
        subdir.mkdir()
        (subdir / "nested.txt").write_text("nested content")

        # Non-recursive should only find root.txt
        results_non_recursive = list(
            read_folder(tmpdir_path, extensions=[".txt"], recursive=False)
        )
        tc.assertEqual(len(results_non_recursive), 1)
        tc.assertIn("root content", results_non_recursive[0].full_text)

        # Recursive should find both
        results_recursive = list(
            read_folder(tmpdir_path, extensions=[".txt"], recursive=True)
        )
        tc.assertEqual(len(results_recursive), 2)


def test_read_folder_suffix_normalization() -> None:
    """read_folder should normalize extensions (with/without leading dot)."""
    # Test with suffix without leading dot
    results_without_dot = list(
        read_folder(
            RESOURCES_PATH / "plain_text",
            extensions=["txt"],  # No leading dot
            recursive=True,
        )
    )

    # Test with suffix with leading dot
    results_with_dot = list(
        read_folder(
            RESOURCES_PATH / "plain_text",
            extensions=[".txt"],  # With leading dot
            recursive=True,
        )
    )

    # Should find the same files
    tc.assertEqual(len(results_without_dot), len(results_with_dot))


def test_read_folder_empty_folder() -> None:
    """read_folder should handle empty folders gracefully."""
    with tempfile.TemporaryDirectory() as tmpdir:
        results = list(read_folder(tmpdir, extensions=[".txt"]))
        tc.assertEqual(0, len(results))


def test_read_folder_logs_only_batch_lifecycle_at_info(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    """Keep INFO output bounded to one batch start and one batch summary."""
    (tmp_path / "first.txt").write_text("first")
    (tmp_path / "second.txt").write_text("second")

    with caplog.at_level(logging.INFO, logger="sharepoint2text"):
        results = list(read_folder(tmp_path, extensions=[".txt"]))

    info_records = [
        record
        for record in caplog.records
        if record.levelno == logging.INFO and record.name.startswith("sharepoint2text")
    ]

    tc.assertEqual(2, len(results))
    tc.assertEqual(2, len(info_records))
    start, summary = info_records
    tc.assertIs(True, start.recursive)
    tc.assertIs(False, start.extract_all_supported)
    tc.assertEqual(2, summary.files_found)
    tc.assertEqual(2, summary.documents_extracted)
    tc.assertEqual(0, summary.files_skipped)


def test_read_folder_no_matching_files() -> None:
    """read_folder should return empty when no files match the extensions."""
    results = list(
        read_folder(
            RESOURCES_PATH / "plain_text",
            extensions=[".nonexistent_extension"],
            recursive=True,
        )
    )
    tc.assertEqual(0, len(results))


def test_read_folder_ignores_unsupported_in_extract_all_mode() -> None:
    """read_folder by default should skip unsupported files."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)

        # Create a supported file
        (tmpdir_path / "supported.txt").write_text("supported content")

        # Create an unsupported file
        (tmpdir_path / "unsupported.xyz").write_text("unsupported content")

        results = list(read_folder(tmpdir_path))

        # Should only extract the .txt file
        tc.assertEqual(len(results), 1)
        tc.assertIn("supported content", results[0].full_text)


def test_read_folder_force_plain_text_extracts_unknown_extensions() -> None:
    """Forced plain-text mode should include files with unknown extensions."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        (tmpdir_path / "unknown.xyz").write_text("unknown plain-text content")

        results = list(
            read_folder(
                tmpdir_path,
                options=ExtractionOptions(force_plain_text=True),
            )
        )

        tc.assertEqual(1, len(results))
        tc.assertEqual("unknown plain-text content", results[0].full_text)


def test_read_folder_with_path_object() -> None:
    """read_folder should accept both string and Path objects."""
    # Test with Path object
    results_path = list(
        read_folder(
            Path(RESOURCES_PATH / "plain_text"),
            extensions=[".txt"],
            recursive=True,
        )
    )

    # Test with string
    results_str = list(
        read_folder(
            str(RESOURCES_PATH / "plain_text"),
            extensions=[".txt"],
            recursive=True,
        )
    )

    tc.assertEqual(len(results_path), len(results_str))


def test_read_folder_continues_on_extraction_error(monkeypatch: Any) -> None:
    """read_folder should continue processing other files when one fails."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)

        # Create two valid text files
        (tmpdir_path / "file1.txt").write_text("content 1")
        (tmpdir_path / "file2.txt").write_text("content 2")

        # Patch read_file to fail on file1.txt but succeed on file2.txt
        original_read_file = read_folder.__globals__["read_file"]
        call_count = {"value": 0}

        def patched_read_file(path: Any, **kwargs: Any) -> Any:
            call_count["value"] += 1
            if "file1.txt" in str(path):
                raise OSError("Simulated IO error")
            return original_read_file(path, **kwargs)

        monkeypatch.setattr(
            "sharepoint2text._api.read_file",
            patched_read_file,
        )

        results = list(read_folder(tmpdir_path, extensions=[".txt"]))

        # Should have processed at least one file successfully
        tc.assertGreaterEqual(len(results), 1)


def test_read_folder_reports_each_selected_file(tmp_path: Path) -> None:
    """Report one successful structured result per selected file."""
    (tmp_path / "first.txt").write_text("first")
    (tmp_path / "second.txt").write_text("second")
    reports: list[BatchFileResult] = []

    documents = list(
        read_folder(
            tmp_path,
            extensions=[".txt"],
            on_file_result=reports.append,
        )
    )

    assert len(reports) == 2
    assert {report.path.name for report in reports} == {"first.txt", "second.txt"}
    assert all(report.succeeded for report in reports)
    assert all(report.error is None for report in reports)
    assert sum(report.documents_extracted for report in reports) == len(documents)


def test_read_folder_reports_recoverable_failure_and_continues(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Report a recoverable file error while continuing later extraction."""
    (tmp_path / "failed.txt").write_text("failed")
    (tmp_path / "successful.txt").write_text("successful")
    original_read_file = read_folder.__globals__["read_file"]
    reports: list[BatchFileResult] = []

    def failing_read_file(path: Path, **kwargs: Any) -> Iterator[ExtractedDocument]:
        """Fail one selected file and delegate all others."""
        if path.name == "failed.txt":
            raise OSError("simulated failure")
        return original_read_file(path, **kwargs)

    monkeypatch.setattr("sharepoint2text._api.read_file", failing_read_file)

    documents = list(
        read_folder(
            tmp_path,
            extensions=[".txt"],
            on_file_result=reports.append,
        )
    )

    reports_by_name = {report.path.name: report for report in reports}
    assert len(documents) == 1
    assert reports_by_name["successful.txt"].succeeded
    assert not reports_by_name["failed.txt"].succeeded
    assert isinstance(reports_by_name["failed.txt"].error, OSError)


def test_read_folder_reports_partial_documents_before_failure(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Include documents emitted before a selected file fails."""
    (tmp_path / "partial.txt").write_text("partial")
    reports: list[BatchFileResult] = []

    def partially_failing_read_file(
        path: Path, **kwargs: Any
    ) -> Iterator[ExtractedDocument]:
        """Yield one document before raising a recoverable error."""
        del path, kwargs
        yield ExtractedDocument(format="txt")
        raise OSError("failure after document")

    monkeypatch.setattr(
        "sharepoint2text._api.read_file",
        partially_failing_read_file,
    )

    documents = list(
        read_folder(
            tmp_path,
            extensions=[".txt"],
            on_file_result=reports.append,
        )
    )

    assert len(documents) == 1
    assert len(reports) == 1
    assert reports[0].documents_extracted == 1
    assert isinstance(reports[0].error, OSError)


def test_read_folder_propagates_callback_failure(tmp_path: Path) -> None:
    """Stop batch iteration when the reporting callback raises."""
    (tmp_path / "document.txt").write_text("content")

    def reject_result(result: BatchFileResult) -> None:
        """Reject the completed per-file result."""
        del result
        raise RuntimeError("callback failed")

    with pytest.raises(RuntimeError, match="callback failed"):
        list(
            read_folder(
                tmp_path,
                extensions=[".txt"],
                on_file_result=reject_result,
            )
        )


def test_read_folder_reports_lazily_without_accumulation(tmp_path: Path) -> None:
    """Deliver reports as files complete without retaining a batch report."""
    (tmp_path / "first.txt").write_text("first")
    (tmp_path / "second.txt").write_text("second")
    reports: list[BatchFileResult] = []
    documents = read_folder(
        tmp_path,
        extensions=[".txt"],
        on_file_result=reports.append,
    )

    next(documents)
    assert reports == []

    next(documents)
    assert len(reports) == 1

    assert list(documents) == []
    assert len(reports) == 2


def test_read_folder_case_insensitive_suffix_matching() -> None:
    """read_folder should match extensions case-insensitively."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)

        # Create files with different case extensions
        (tmpdir_path / "lower.txt").write_text("lower")
        (tmpdir_path / "upper.TXT").write_text("upper")
        (tmpdir_path / "mixed.TxT").write_text("mixed")

        results = list(read_folder(tmpdir_path, extensions=[".txt"]))

        # Should find all three files
        tc.assertEqual(3, len(results))


@pytest.mark.parametrize("recursive", [False, True])
def test_read_folder_treats_folder_name_literally(
    tmp_path: Path, recursive: bool
) -> None:
    """Keep brackets in the requested folder from selecting a different tree."""
    folder = tmp_path / "report[1]"
    other = tmp_path / "report1"
    for root in (folder, other):
        destination = root / "nested" if recursive else root
        destination.mkdir(parents=True)
        (destination / "contents.txt").write_text(root.name, encoding="utf-8")

    documents = list(read_folder(folder, extensions=["txt"], recursive=recursive))

    tc.assertEqual(1, len(documents))
    tc.assertEqual("report[1]", documents[0].full_text)


def test_read_folder_enumerates_folder_lazily(monkeypatch: Any) -> None:
    """Use lazy glob iteration instead of materializing every folder path."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        (tmpdir_path / "document.txt").write_text("content")

        def reject_eager_glob(*args: Any, **kwargs: Any) -> list[str]:
            """Fail if read_folder calls the eager glob implementation."""
            raise AssertionError("read_folder must not materialize glob results")

        traversal_started = False
        original_iglob = glob.iglob

        def recording_iglob(*args: Any, **kwargs: Any) -> Iterator[str]:
            """Record when iteration requests filesystem traversal."""
            nonlocal traversal_started
            traversal_started = True
            return original_iglob(*args, **kwargs)

        monkeypatch.setattr("glob.glob", reject_eager_glob)
        monkeypatch.setattr("glob.iglob", recording_iglob)

        documents = read_folder(tmpdir_path, extensions=[".txt"])
        tc.assertFalse(traversal_started)

        results = list(documents)

    tc.assertTrue(traversal_started)
    tc.assertEqual(1, len(results))
    tc.assertEqual("content", results[0].full_text)


def test_read_folder_without_images() -> None:
    """Skip image records when read_folder ignores images."""
    results = list(
        read_folder(
            RESOURCES_PATH / "modern_ms",
            extensions=[".docx"],
            options=ExtractionOptions(include_images=False),
            recursive=True,
        )
    )

    # Should still extract files
    tc.assertGreater(len(results), 0)

    images = [image for result in results for image in result.iter_images()]
    tc.assertEqual([], images)
