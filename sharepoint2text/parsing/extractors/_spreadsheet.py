"""Common cell locations and opt-in comment rendering for spreadsheet readers."""

from string import ascii_uppercase

from sharepoint2text.parsing.models import ContentUnit


def _cell_address(row: int, column: int) -> str:
    """Convert zero-based worksheet coordinates to an A1 reference."""
    letters = ""
    index = column + 1
    while index > 0:
        index, remainder = divmod(index - 1, len(ascii_uppercase))
        letters = ascii_uppercase[remainder] + letters
    return f"{letters}{row + 1}"


def _append_cell_comments(sheets: list[ContentUnit]) -> None:
    """Append cell comments to sheet text while leaving table data untouched."""
    for sheet in sheets:
        lines = []
        for note in sheet.annotations:
            if note.kind == "comment":
                author = f" ({note.author})" if note.author else ""
                lines.append(f"[Comment: {note.target}{author}: {note.text}]")
        if lines:
            sheet.text = "\n".join([sheet.text.rstrip(), *lines]).lstrip("\n")
