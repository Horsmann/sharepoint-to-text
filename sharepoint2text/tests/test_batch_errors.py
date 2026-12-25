"""Check batch failure policies, diagnostic logs and partial results."""

import logging
from pathlib import Path
from typing import Any, Iterator, Literal, cast
from unittest import TestCase

import pytest

import sharepoint2text as sp

tc = TestCase()


def test_default_warns_without_logging_handlers(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    """Keep the default warning visible even with a result callback.

    Args:
        tmp_path: Directory for the oversized file.
        capsys: Capture the logging fallback on stderr.
        monkeypatch: Isolate the API logger from pytest's root handlers.
    """
    path = tmp_path / "large.txt"
    path.write_bytes(b"123")
    reports: list[sp.BatchFileResult] = []
    monkeypatch.setattr(logging.getLogger("sharepoint2text._api"), "propagate", False)

    documents = sp.read_many(
        tmp_path, ["txt"], max_file_size=2, on_file_result=reports.append
    )
    tc.assertEqual([], list(documents))
    tc.assertEqual(1, len(reports))
    tc.assertEqual(
        f"sharepoint2text: {path}: File size 3 bytes exceeds maximum allowed size of 2 bytes\n",
        capsys.readouterr().err,
    )


@pytest.mark.parametrize("errors", ["continue", "raise"])
def test_batch_failure_logs_and_reports_before_policy_action(
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
    errors: Literal["continue", "raise"],
) -> None:
    """Visit both failed files or stop at the first and preserve its exception.

    Args:
        tmp_path: Folder containing two oversized files.
        caplog: Log records emitted while reading files.
        errors: Requested batch policy.
    """
    for name in ("first.txt", "second.txt"):
        (tmp_path / name).write_bytes(b"123")
    reports: list[sp.BatchFileResult] = []
    documents = sp.read_many(
        tmp_path, ["txt"], errors=errors, max_file_size=2, on_file_result=reports.append
    )
    tc.assertEqual([], reports)
    if errors == "raise":
        with tc.assertRaises(sp.ExtractionFileTooLargeError) as raised:
            next(documents)
        tc.assertEqual(1, len(reports))
        tc.assertIs(raised.exception, reports[0].error)
        tc.assertEqual([], list(documents))
    else:
        tc.assertEqual([], list(documents))
        tc.assertEqual(2, len(reports))

    level = logging.ERROR if errors == "raise" else logging.WARNING
    reason = "File size 3 bytes exceeds maximum allowed size of 2 bytes"
    tc.assertEqual(
        [
            ("sharepoint2text._api", level, f"sharepoint2text: {report.path}: {reason}")
            for report in reports
        ],
        [record for record in caplog.record_tuples if record[1] >= logging.WARNING],
    )


def test_raise_preserves_partial_documents_and_io_failure(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Log the reason and propagate the original I/O error after a partial result.

    Args:
        tmp_path: Directory containing the selected file.
        caplog: Capture the error and its document count.
        monkeypatch: Simulate an interrupted input stream.
    """
    path = tmp_path / "partial.txt"
    path.touch()
    failure = OSError("read interrupted")
    first = sp.ExtractedDocument(format="txt")
    reports: list[sp.BatchFileResult] = []

    def interrupted_read(path: Path, **kwargs: Any) -> Iterator[sp.ExtractedDocument]:
        """Simulate a read error after the first document."""
        yield first
        raise failure

    monkeypatch.setattr("sharepoint2text._api.read_file", interrupted_read)
    documents = sp.read_many(
        tmp_path, ["txt"], errors="raise", on_file_result=reports.append
    )
    tc.assertIs(first, next(documents))
    with tc.assertRaises(OSError) as raised:
        next(documents)
    tc.assertIs(failure, raised.exception)
    tc.assertEqual([sp.BatchFileResult(path, 1, failure)], reports)
    (record,) = [item for item in caplog.records if item.levelno >= logging.WARNING]
    tc.assertEqual(logging.ERROR, record.levelno)
    tc.assertEqual(f"sharepoint2text: {path}: read interrupted", record.getMessage())
    tc.assertEqual(1, record.__dict__["documents_extracted"])
    tc.assertEqual("OSError", record.__dict__["error_type"])


def test_invalid_batch_policy_is_rejected_immediately(tmp_path: Path) -> None:
    """Validate the error policy before returning an iterator over an empty folder.

    Args:
        tmp_path: Empty input folder.
    """
    with tc.assertRaises(sp.InvalidConfigurationError) as invalid:
        sp.read_many(tmp_path, ["txt"], errors=cast(Any, "ignore"))
    tc.assertEqual("errors must be 'continue' or 'raise'", str(invalid.exception))
    with tc.assertRaises(TypeError) as wrong_type:
        sp.read_many(tmp_path, ["txt"], errors=cast(Any, None))
    tc.assertEqual("errors must be a string", str(wrong_type.exception))


@pytest.mark.parametrize("errors", ["continue", "raise"])
def test_failed_callback_cannot_hide_batch_log(
    tmp_path: Path,
    caplog: pytest.LogCaptureFixture,
    monkeypatch: pytest.MonkeyPatch,
    errors: Literal["continue", "raise"],
) -> None:
    """Preserve file and cause evidence even when the result callback fails.

    Args:
        tmp_path: Directory containing the selected file.
        caplog: Capture the diagnostic produced before the callback.
        monkeypatch: Simulate an extractor wrapping a parser error.
        errors: Requested batch policy.
    """
    path = tmp_path / "broken.txt"
    path.touch()

    def failed_read(path: Path, **kwargs: Any) -> Iterator[sp.ExtractedDocument]:
        """Simulate an extractor reporting a parser failure."""
        raise sp.ExtractionFailedError("parse failed") from ValueError("invalid header")

    def failed_callback(result: sp.BatchFileResult) -> None:
        """Fail after the batch reader has logged the original problem."""
        raise RuntimeError("callback failed")

    monkeypatch.setattr("sharepoint2text._api.read_file", failed_read)
    documents = sp.read_many(
        tmp_path, ["txt"], errors=errors, on_file_result=failed_callback
    )
    with tc.assertRaises(RuntimeError) as raised:
        next(documents)
    tc.assertEqual("callback failed", str(raised.exception))
    (record,) = [item for item in caplog.records if item.levelno >= logging.WARNING]
    tc.assertEqual(
        logging.ERROR if errors == "raise" else logging.WARNING, record.levelno
    )
    tc.assertEqual(str(path), record.__dict__["file_path"])
    reason = "parse failed (ValueError: invalid header)"
    tc.assertEqual(reason, record.__dict__["error_message"])
    tc.assertEqual(f"sharepoint2text: {path}: {reason}", record.getMessage())
