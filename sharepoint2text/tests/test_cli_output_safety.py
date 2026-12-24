"""Verify that CLI output never replaces extraction inputs."""

from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

import pytest

from sharepoint2text.cli import main

tc = TestCase()


@pytest.mark.parametrize("alias", ["same", "relative", "symlink", "hardlink"])
def test_file_output_cannot_replace_input(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    alias: str,
) -> None:
    """Reject alternate names for the input before opening a text or JSON file."""
    monkeypatch.chdir(tmp_path)
    source = tmp_path / "source.txt"
    source.write_bytes(b"original")
    output = source
    if alias == "relative":
        output = Path("source.txt")
    elif alias == "symlink":
        output = tmp_path / "link.txt"
        output.symlink_to(source)
    elif alias == "hardlink":
        output = tmp_path / "alias.txt"
        output.hardlink_to(source)

    status = main(["--file", str(source), "--output", str(output), "--json"])

    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual(1, status)
    tc.assertEqual(
        f"sharepoint2text: --output must differ from the input file: {output}\n",
        capsys.readouterr().err,
    )


@pytest.mark.parametrize("destination", [".", "existing.txt", "new.json", "sub/out"])
def test_folder_output_must_be_outside_input(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], destination: str
) -> None:
    """Protect the entire input tree before creating directories or opening files."""
    folder = tmp_path / "docs"
    folder.mkdir()
    source = folder / "existing.txt"
    source.write_bytes(b"original")
    output = folder / destination

    status = main(["--folder", str(folder), "--output", str(output), "--no-recursive"])

    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual([source], list(folder.iterdir()))
    tc.assertEqual(1, status)
    tc.assertEqual(
        f"sharepoint2text: --output must be outside the input folder: {output}\n",
        capsys.readouterr().err,
    )


@pytest.mark.parametrize("mirror", [False, True])
@pytest.mark.parametrize("alias", ["symlink", "hardlink", "input-symlink"])
def test_folder_output_cannot_replace_linked_input(
    tmp_path: Path, mirror: bool, alias: str
) -> None:
    """Protect linked inputs for combined output and individual mirrored files."""
    folder = tmp_path / "docs"
    folder.mkdir()
    source = folder / "report.txt"
    output = tmp_path / "export"
    output.mkdir()
    target = output / "report.txt"
    if alias == "input-symlink":
        source.symlink_to(target)
    elif alias == "symlink":
        target.symlink_to(source)
    else:
        source.touch()
        target.hardlink_to(source)
    source.write_bytes(b"original")

    status = main(["-d", str(folder), "-o", str(output if mirror else target)])

    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual(1, status)


def test_mirrored_subdirectory_link_cannot_write_into_input(tmp_path: Path) -> None:
    """Check each mirrored path for redirects into the source tree."""
    folder = tmp_path / "docs"
    nested = folder / "chapter"
    nested.mkdir(parents=True)
    source = nested / "part.md"
    source.write_bytes(b"original")
    output = tmp_path / "export"
    output.mkdir()
    (output / "chapter").symlink_to(nested, target_is_directory=True)

    status = main(["-d", str(folder), "-o", str(output)])

    tc.assertEqual([source], list(nested.iterdir()))
    tc.assertEqual(1, status)


def test_output_folder_link_inside_input_is_rejected(tmp_path: Path) -> None:
    """Reject a destination that folder traversal could follow into the export."""
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "report.md").write_bytes(b"original")
    export = tmp_path / "export"
    export.mkdir()
    link = folder / "out"
    link.symlink_to(export, target_is_directory=True)

    status = main(["-d", str(folder), "-o", str(link), "-s", "md"])

    tc.assertEqual([], list(export.iterdir()))
    tc.assertEqual(1, status)


def test_relative_folder_keeps_mirrored_paths(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Preserve subdirectories for both ordinary files and archive members."""
    monkeypatch.chdir(tmp_path)
    nested = Path("docs/chapter")
    nested.mkdir(parents=True)
    (nested / "part.md").write_bytes(b"original")
    with ZipFile(nested / "book.zip", "w") as archive:
        archive.writestr("page.md", "page")

    status = main(["-d", "docs", "-o", "export"])

    tc.assertEqual(0, status)
    output = Path("export/chapter")
    tc.assertEqual("original\n", (output / "part.txt").read_text(encoding="utf-8"))
    tc.assertEqual(
        "page\n", (output / "book.zip!/page.txt").read_text(encoding="utf-8")
    )


@pytest.mark.parametrize("option", ["--file", "--folder"])
def test_missing_input_preserves_previous_output(tmp_path: Path, option: str) -> None:
    """Keep the previous output intact when the input is missing."""
    output = tmp_path / "previous.txt"
    output.write_bytes(b"previous")

    status = main([option, str(tmp_path / "missing"), "-o", str(output)])

    tc.assertEqual(b"previous", output.read_bytes())
    tc.assertEqual(1, status)


@pytest.mark.parametrize("mode", ["file", "combined", "mirrored"])
def test_unrelated_output_can_be_updated(tmp_path: Path, mode: str) -> None:
    """Allow repeated extraction into a separate destination with a shared prefix."""
    folder = tmp_path / "docs"
    folder.mkdir()
    source = folder / "file.txt"
    source.write_bytes(b"original")
    output = tmp_path / "docs-export"
    output.mkdir()
    target = output / "file.txt"
    target.write_bytes(b"previous")
    args = ["-f", str(source)] if mode == "file" else ["-d", str(folder)]

    status = main([*args, "-o", str(output if mode == "mirrored" else target)])

    tc.assertEqual(0, status)
    tc.assertEqual(b"original", source.read_bytes())
    tc.assertEqual("original\n", target.read_text(encoding="utf-8"))
