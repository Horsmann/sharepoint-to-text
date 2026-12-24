"""
Safe XML parsing module.

Re-exports defusedxml's safe parsing functions (``fromstring``, ``parse``,
``iterparse``) together with stdlib's ``Element`` and defusedxml's ``ParseError``
so that extractor modules can ``import _defused_xml as ET`` and use ``ET.Element``,
``ET.fromstring``, ``ET.ParseError``, etc. without any XXE risk.
"""

from xml.etree.ElementTree import Element, TreeBuilder

from defusedxml.ElementTree import (  # noqa: F401  # type: ignore[import-untyped]
    DefusedXMLParser,
    ParseError,
    fromstring,
    iterparse,
    parse,
    tostring,
)


class _SubtreeFilter:
    """Filter tree construction callbacks while leaving defusedxml's guards intact."""

    def __init__(self, parser: DefusedXMLParser, excluded: frozenset[str]) -> None:
        """Wrap element and text events on this parser only."""
        events = parser.parser
        self._start = events.StartElementHandler
        self._end = events.EndElementHandler
        self._data = events.CharacterDataHandler
        # Expat reports URI}local before ElementTree adds the opening brace.
        self._ignored = {name.removeprefix("{") for name in excluded}
        self._depth = 0
        self._has_root = False
        events.StartElementHandler = self._begin
        events.EndElementHandler = self._finish
        events.CharacterDataHandler = self._characters

    def _begin(self, tag: str, attributes: list[str]) -> None:
        """Forward the root and enter skipped descendants without building elements."""
        if self._depth or (self._has_root and tag in self._ignored):
            self._depth += 1
        else:
            self._has_root = True
            self._start(tag, attributes)

    def _finish(self, tag: str) -> None:
        """Resume tree construction after the outermost skipped element."""
        if self._depth:
            self._depth -= 1
        else:
            self._end(tag)

    def _characters(self, text: str) -> None:
        """Keep skipped character data out of adjacent text and tails."""
        if not self._depth:
            self._data(text)


def fromstring_without(source: bytes, excluded: frozenset[str]) -> Element:
    """Parse XML while omitting selected descendant trees from the result.

    Args:
        source: XML bytes, including any encoding declaration.
        excluded: Frozen set of ElementTree tag names in Clark notation.

    Returns:
        The root element with the remaining descendants in source order.

    Raises:
        ParseError: If any part of the input is malformed.
        DefusedXmlException: If defusedxml rejects an entity or external reference.

    Example:
        >>> fromstring_without(b"<p>A<b/>B</p>", frozenset({"b"})).text
        'AB'
    """
    parser = DefusedXMLParser(target=TreeBuilder())
    _SubtreeFilter(parser, excluded)
    parser.feed(source)
    root: Element = parser.close()
    return root
