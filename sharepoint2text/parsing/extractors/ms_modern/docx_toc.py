"""Read cached Word TOC field results from WordprocessingML."""

import re
from dataclasses import dataclass
from typing import Iterator

from sharepoint2text.parsing import _defused_xml as ET
from sharepoint2text.parsing.extractors.ms_modern.ooxml_namespaces import (
    W_NS_B,
    W_P,
    W_PPR,
    W_PSTYLE,
    W_T,
    W_VAL,
)
from sharepoint2text.parsing.models import TableOfContents, TocEntry

_FIELD = W_NS_B + "fldChar"
_FIELD_TYPE = W_NS_B + "fldCharType"
_INSTRUCTION = W_NS_B + "instrText"
_SIMPLE = W_NS_B + "fldSimple"
_TAB = W_NS_B + "tab"


@dataclass
class _Field:
    """Track a Word field across runs and paragraph boundaries."""

    name: str = ""
    instruction: str = ""
    result: str = ""

    def separate(self) -> None:
        """Identify the field command when its cached result starts.

        Returns:
            None.
        """
        command = self.instruction.strip().split(maxsplit=1)
        if command:
            self.result = command[0].upper()


def _events(paragraph: ET.Element) -> Iterator[ET.Element]:
    """Normalize simple fields to the same boundaries as complex fields."""
    pending = list(reversed(paragraph))
    while pending:
        node = pending.pop()
        if node.tag in (W_PPR, W_P):
            continue
        if node.tag == _SIMPLE:
            yield ET.Element(_FIELD, {_FIELD_TYPE: "begin"})
            instruction = ET.Element(_INSTRUCTION)
            instruction.text = node.get(W_NS_B + "instr", "")
            yield instruction
            yield ET.Element(_FIELD, {_FIELD_TYPE: "separate"})
            pending.append(ET.Element(_FIELD, {_FIELD_TYPE: "end"}))
        elif node.tag in (_FIELD, _INSTRUCTION, W_T, _TAB):
            yield node
        pending.extend(reversed(node))


def _update_fields(fields: list[_Field], node: ET.Element, name: str) -> None:
    """Collect split instructions and match nested field boundaries."""
    kind = node.get(_FIELD_TYPE)
    if kind == "begin":
        fields.append(_Field(name=name))
    elif fields:
        if node.tag == _INSTRUCTION:
            fields[-1].instruction += node.text or ""
        elif kind == "separate":
            fields[-1].separate()
        elif kind == "end":
            fields.pop()


def _results(
    paragraph: ET.Element, fields: list[_Field], heading: str
) -> Iterator[tuple[_Field, str, str]]:
    """Collect each field's visible row and separate nested page references."""
    prefix: list[str] = []
    title: list[str] = []
    start_page: list[str] = []
    owner = None
    for node in _events(paragraph):
        if node.tag in (_FIELD, _INSTRUCTION):
            _update_fields(fields, node, "".join(prefix).strip() or heading)
            if owner is not None and not any(field is owner for field in fields):
                yield owner, "".join(title), "".join(start_page).strip()
                owner, title, start_page = None, [], []
                prefix.clear()
                heading = ""
            continue
        if not fields:
            prefix.append(node.text or "")
            continue
        if not fields[-1].result:
            continue
        toc = next((field for field in fields if field.result == "TOC"), None)
        if toc is not None:
            owner = toc
            target = start_page if fields[-1].result == "PAGEREF" else title
            target.append("\t" if node.tag == _TAB else node.text or "")
    if owner is not None:
        yield owner, "".join(title), "".join(start_page).strip()


def _entry(raw: str, start_page: str, instruction: str) -> TocEntry:
    """Split Word's tab-delimited labels without interpreting their language."""
    no_pages = re.search(r"\\n(?:\s|$)", instruction, re.I)
    separator = re.search(r'\\p\s+"([^"]+)"', instruction, re.I)
    if separator:
        delimiter = separator[1]
        if start_page:
            raw = raw.removesuffix(delimiter)
        elif not no_pages and delimiter in raw:
            raw, _, label = raw.rpartition(delimiter)
            start_page = label.strip()
    parts = [part.strip() for part in raw.split("\t") if part.strip()]
    if not start_page and len(parts) > 1 and not no_pages and not separator:
        start_page = parts.pop()
    level = parts.pop(0) if len(parts) > 1 else ""
    return TocEntry(name=" ".join(parts), level=level, start_page=start_page)


def _style(paragraph: ET.Element, styles: dict[str, str]) -> str:
    """Resolve localized style identifiers to Word style names."""
    style = paragraph.find(f"{W_PPR}/{W_PSTYLE}")
    identifier = style.get(W_VAL, "") if style is not None else ""
    return styles.get(identifier, identifier)


def _depth(style: str, level: str) -> int:
    """Prefer the TOC style depth over the displayed section number."""
    match = re.fullmatch(r"toc\s*([1-9])", style, re.I)
    return int(match[1]) if match else level.rstrip(".").count(".") + 1


def _rows(
    body: ET.Element, styles: dict[str, str]
) -> Iterator[tuple[_Field, int, TocEntry]]:
    """Carry the preceding heading into fields that have no inline title."""
    fields: list[_Field] = []
    heading = ""
    previous_text = ""
    for paragraph in body.iter(W_P):
        if fields or any(
            next(paragraph.iter(tag), None) is not None for tag in (_FIELD, _SIMPLE)
        ):
            for owner, raw, start_page in _results(paragraph, fields, heading):
                if raw.strip():
                    entry = _entry(raw, start_page, owner.instruction)
                    yield owner, _depth(_style(paragraph, styles), entry.level), entry
            heading = previous_text = ""
            continue
        style = _style(paragraph, styles)
        text = "".join(node.text or "" for node in paragraph.iter(W_T)).strip()
        if re.fullmatch(r"(?:toc\s*heading|heading\s*\d+|title)", style, re.I) or (
            text and text.casefold() in style.casefold()
        ):
            heading = text
        elif not text and re.fullmatch(r"toc\s*[1-9]", style, re.I):
            heading = previous_text
        else:
            heading = ""
        previous_text = text


def extract_tables_of_contents(
    body: ET.Element | None, styles: dict[str, str]
) -> list[TableOfContents]:
    """Read each cached Word table of contents in document order.

    Args:
        body: Parsed Word document body, if present.
        styles: Mapping from Word style identifiers to names.

    Returns:
        One table per populated TOC field, each with its own hierarchy.

    Example:
        >>> extract_tables_of_contents(None, {})
        []
    """
    tables: list[TableOfContents] = []
    parents: list[tuple[int, TocEntry]] = []
    previous = None
    if body is None:
        return tables
    for owner, depth, entry in _rows(body, styles):
        if owner is not previous:
            parents.clear()
            tables.append(TableOfContents(name=owner.name))
            previous = owner
        while parents and parents[-1][0] >= depth:
            parents.pop()
        siblings = parents[-1][1].sections if parents else tables[-1].entries
        siblings.append(entry)
        parents.append((depth, entry))
    return tables
