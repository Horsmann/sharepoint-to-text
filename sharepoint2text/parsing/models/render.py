"""Render normalized extraction documents as human-readable text formats."""

from __future__ import annotations

from bisect import bisect_left
from collections import defaultdict
from collections.abc import Iterator

from sharepoint2text.parsing.models.core import (
    CellValue,
    ContentUnit,
    ExtractedDocument,
    Table,
)


def _markdown_cell(value: CellValue) -> str:
    """Keep literal delimiters and line breaks inside a single Markdown cell."""
    text = "" if value is None else str(value)
    text = text.replace("\\", "\\\\").replace("|", r"\|")
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")


def _table_labels(table: Table) -> list[str]:
    """Use a caption or name as heading and retain a distinct name below it."""
    caption = " ".join((table.caption or "").split())
    name = " ".join((table.name or "").split())
    labels = [f"### {caption or name}"] if caption or name else []
    if caption and name and name != caption:
        labels.append(f"*{name}*")
    return labels


def _table_markdown(table: Table) -> str:
    """Render one table as a padded Markdown pipe table."""
    _, column_count = table.dimensions
    if not column_count:
        return ""
    rows = [[_markdown_cell(cell) for cell in row] for row in table.rows]
    normalized = [row + [""] * (column_count - len(row)) for row in rows]
    widths = [
        max(3, *(len(row[index]) for row in normalized))
        for index in range(column_count)
    ]
    header = (
        "| "
        + " | ".join(cell.ljust(width) for cell, width in zip(normalized[0], widths))
        + " |"
    )
    separator = "|" + "|".join("-" * (width + 2) for width in widths) + "|"
    body = [
        "| " + " | ".join(cell.ljust(width) for cell, width in zip(row, widths)) + " |"
        for row in normalized[1:]
    ]
    grid = "\n".join([header, separator, *body])
    return "\n\n".join([*_table_labels(table), grid])


def _section_level(unit: ContentUnit) -> int:
    """Map source levels to Markdown, reserving level one for document titles."""
    for key, value in unit.properties.items():
        if key.endswith((".heading_level", ".outline_level")) and isinstance(
            value, int
        ):
            return max(1, value + 1)
    return 1 + max(1, len(unit.heading_path))


def _section_blocks(units: list[ContentUnit]) -> Iterator[tuple[int, str]]:
    """Yield headings with their levels and body paragraphs at level zero."""
    previous: list[str] = []
    for unit in units:
        path = unit.heading_path or ([unit.title] if unit.title else [])
        shared = 0
        for ancestor, label in zip(previous, path[:-1]):
            if ancestor != label:
                break
            shared += 1
        level = _section_level(unit)
        for index in range(shared, len(path)):
            yield min(6, max(1, level - len(path) + index + 1)), path[index]
        if unit.text.strip():
            yield 0, unit.text.strip()
        previous = path


def _render_sections(document: ExtractedDocument) -> list[str]:
    """Recover text between ordered section lines without repeating their bodies."""
    stored = document.properties.get("document.full_text")
    source = stored.splitlines() if isinstance(stored, str) else []
    positions: dict[str, list[int]] = defaultdict(list)
    for index, line in enumerate(source):
        if line.strip():
            positions[line.strip()].append(index)

    parts: list[str] = []
    cursor = 0
    for level, block in _section_blocks(document.units):
        body: list[str] = []
        for line in block.splitlines():
            matches = positions.get(line.strip(), [])
            offset = bisect_left(matches, cursor)
            if offset < len(matches):
                index = matches[offset]
                gap = "\n".join(source[cursor:index]).strip()
                if gap:
                    (body if body else parts).append(gap)
                cursor = index + 1
            body.append(line)
        prefix = "#" * level + " " if level else ""
        parts.append(prefix + "\n".join(body))
    if trailing := "\n".join(source[cursor:]).strip():
        parts.append(trailing)
    return parts


def _render_units(document: ExtractedDocument) -> list[str]:
    """Keep distinct slide titles and label units in multi-unit documents."""
    if all(unit.kind == "section" for unit in document.units):
        return _render_sections(document)
    parts: list[str] = []
    for unit in document.units:
        text = unit.text.strip()
        if len(document.units) > 1:
            label = unit.kind.title() if unit.kind in ("slide", "page") else "Section"
            title = unit.title or f"{label} {unit.number}"
            parts.append(f"## {title}")
        elif unit.kind in ("slide", "chapter") and unit.title:
            if not text or text.split("\n", 1)[0] != unit.title:
                parts.append(f"## {unit.title}")
        if text:
            parts.append(text)
    return parts or [document.full_text]


def render_markdown(document: ExtractedDocument) -> str:
    """Render a normalized document as Markdown in canonical source order.

    Args:
        document: Normalized extraction document to render.

    Returns:
        Markdown containing unit text and canonically owned tables.

    Example:
        >>> from sharepoint2text.parsing.models import CellValue, ContentUnit, ExtractedDocument
        >>> document = ExtractedDocument(
        ...     format="txt",
        ...     units=[ContentUnit(number=1, kind="document", text="Hello")],
        ... )
        >>> render_markdown(document)
        'Hello'
    """
    parts = _render_units(document)
    rendered_tables = [
        rendered
        for table in document.iter_tables()
        if (rendered := _table_markdown(table))
    ]
    if rendered_tables:
        parts.append("## Tables")
        parts.extend(rendered_tables)
    return "\n\n".join(parts).strip()
