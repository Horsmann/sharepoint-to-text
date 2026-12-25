"""Verify that filesystem extraction skips symbolic links with a warning."""

import logging
from pathlib import Path
from unittest import TestCase

import pytest

from sharepoint2text import BatchFileResult, read_file, read_many
from sharepoint2text.cli import main

tc = TestCase()


def _warnings(caplog: pytest.LogCaptureFixture) -> list[str]:
    """Collect complete warning messages independently of the configured log level."""
    return [
        record.getMessage()
        for record in caplog.records
        if record.levelno == logging.WARNING
    ]


@pytest.mark.parametrize("recursive", [False, True])
def test_batch_skips_links(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, recursive: bool
) -> None:
    """Skip linked files, directories and dangling links before selecting inputs.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        recursive: Whether to descend into real directories.

    Returns:
        None.
    """
    folder = tmp_path / "input"
    folder.mkdir()
    regular = folder / "regular.txt"
    regular.write_bytes(b"regular")
    outside = tmp_path / "outside"
    outside.mkdir()
    target = outside / "private.txt"
    target.write_bytes(b"private")
    links = [folder / "file.txt", folder / "directory", folder / "broken.txt"]
    links[0].symlink_to(target)
    links[1].symlink_to(outside, target_is_directory=True)
    links[2].symlink_to(tmp_path / "missing")
    reports: list[BatchFileResult] = []
    documents = read_many(
        folder, ["txt"], recursive=recursive, on_file_result=reports.append
    )
    tc.assertEqual(["regular"], [document.full_text for document in documents])
    tc.assertEqual([regular], [report.path for report in reports])
    tc.assertCountEqual(
        [f"Skipping symbolic link {str(link)!r}" for link in links], _warnings(caplog)
    )


@pytest.mark.parametrize("directory", [False, True])
@pytest.mark.parametrize("dangling", [False, True])
def test_explicit_input_link(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, directory: bool, dangling: bool
) -> None:
    """Skip explicitly requested links before checking the target or routing the file.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        directory: Whether the input is a folder.
        dangling: Whether the link has no target.

    Returns:
        None.
    """
    target = tmp_path / "target"
    if not dangling:
        if directory:
            target.mkdir()
            (target / "nested.txt").write_bytes(b"nested")
        else:
            target.write_bytes(b"content")
    link = tmp_path / "link.txt"
    link.symlink_to(target, target_is_directory=directory)
    documents = read_many(link, ["txt"]) if directory else read_file(link)
    tc.assertEqual([], list(documents))
    tc.assertEqual([f"Skipping symbolic link {str(link)!r}"], _warnings(caplog))


@pytest.mark.parametrize("directory", [False, True])
def test_input_replaced_before_iteration(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, directory: bool
) -> None:
    """Recheck a lazy input if it becomes a link before iteration.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        directory: Whether to replace a folder or a file.

    Returns:
        None.
    """
    source = tmp_path / "source.txt"
    if directory:
        source.mkdir()
        (source / "file.txt").write_bytes(b"content")
        documents = read_many(source, ["txt"])
    else:
        source.write_bytes(b"content")
        documents = read_file(source)
    target = source.rename(tmp_path / "target")
    source.symlink_to(target, target_is_directory=directory)
    tc.assertEqual([], list(documents))
    tc.assertEqual([f"Skipping symbolic link {str(source)!r}"], _warnings(caplog))


@pytest.mark.parametrize("option", ["--file", "--folder"])
def test_cli_skips_dangling_input(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, option: str
) -> None:
    """Warn about a dangling CLI input without touching previous output.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        option: CLI input selection flag.

    Returns:
        None.
    """
    link = tmp_path / "link.txt"
    link.symlink_to(tmp_path / "missing", target_is_directory=option == "--folder")
    output = tmp_path / "export.txt"
    output.write_bytes(b"previous")
    tc.assertEqual(1, main([option, str(link), "-o", str(output)]))
    tc.assertEqual(b"previous", output.read_bytes())
    tc.assertEqual([f"Skipping symbolic link {str(link)!r}"], _warnings(caplog))


@pytest.mark.parametrize("cycle", [False, True])
def test_cli_warns_once_when_replacing_output(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, cycle: bool
) -> None:
    """Keep warnings unique during CLI output safety checks.

    Args:
        tmp_path: Isolated test directory.
        caplog: Captured log records.
        cycle: Whether the symbolic link points to itself.

    Returns:
        None.
    """
    folder = tmp_path / "input"
    folder.mkdir()
    regular = folder / "regular.txt"
    regular.write_bytes(b"regular")
    link = folder / "alias.txt"
    link.symlink_to(link if cycle else regular)
    output = tmp_path / "export.txt"
    output.write_bytes(b"previous")
    tc.assertEqual(0, main(["-d", str(folder), "-o", str(output), "--strict"]))
    tc.assertEqual(b"regular\n", output.read_bytes())
    tc.assertEqual([f"Skipping symbolic link {str(link)!r}"], _warnings(caplog))
