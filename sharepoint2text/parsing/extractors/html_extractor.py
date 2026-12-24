"""
HTML Content Extractor
======================

Extracts text content, metadata, and structure from HTML documents using
Python's standard library html.parser for parsing.

File Format Background
----------------------
HTML (HyperText Markup Language) is the standard markup language for web
documents. This extractor handles:
    - HTML5 documents with modern semantic elements
    - XHTML documents with strict XML syntax
    - Legacy HTML (4.x and earlier) with lenient parsing
    - HTML fragments without full document structure

Encoding Detection
------------------
The extractor detects character encoding in priority order:
    1. BOM (Byte Order Mark): UTF-8, UTF-16 LE/BE
    2. Meta charset tag: <meta charset="...">
    3. Content-Type meta: <meta http-equiv="Content-Type" content="...;charset=...">
    4. Fallback: UTF-8 with error replacement

Element Handling
----------------
REMOVE_TAGS: Elements removed entirely (including content):
    - script: JavaScript code
    - style: CSS stylesheets
    - noscript: No-script fallback content
    - iframe, object, embed, applet: Embedded content

BLOCK_TAGS: Block-level elements that receive newline formatting:
    - Structural: div, section, article, header, footer, nav, aside, main
    - Headings: h1-h6
    - Text blocks: p, blockquote, pre, address
    - Figures: figure, figcaption
    - Lists: ul, ol, li, dl, dt, dd
    - Tables: table, tr
    - Misc: hr, br, form, fieldset

Dependencies
------------
No external dependencies. Uses Python standard library:
    - html.parser: HTML parsing
    - html.entities: HTML entity decoding

Extracted Content
-----------------
The extractor produces:
    - content: Full text with preserved structure (newlines, lists, tables)
    - tables: Nested lists [table[row[cell]]] for each table
    - headings: List of {level, text} for h1-h6 elements
    - links: List of {text, href} for anchor elements
    - metadata: Title, charset, language, description, keywords, author

Table Formatting
----------------
Tables are extracted both as structured data and formatted text:
    - Structured: List of rows, each row a list of cell strings
    - Text: Column-aligned with pipe separators for readability

Known Limitations
-----------------
- JavaScript-generated content is not captured (no JS execution)
- CSS-hidden content is extracted (no CSS interpretation)
- Very deeply nested structures may lose some formatting
- Inline SVG content is not specially handled
- Form field values are not extracted
- Shadow DOM content is not accessible

Usage
-----
    >>> import io
    >>> from sharepoint2text.parsing.extractors.html_extractor import read_html
    >>>
    >>> with open("page.html", "rb") as f:
    ...     for doc in read_html(io.BytesIO(f.read()), path="page.html"):
    ...         print(f"Title: {doc.metadata.title}")
    ...         print(f"Tables: {len(doc.tables)}")
    ...         print(doc.content[:500])

See Also
--------
- HTML Living Standard: https://html.spec.whatwg.org/

Maintenance Notes
-----------------
- Uses html.parser from stdlib for parsing
- Parser is lenient and handles malformed HTML
- Tables are processed separately to preserve structure
- List items are indented with bullet markers for readability
- Multiple consecutive newlines are collapsed to maximum of 2
"""

import io
import logging
import re
from html.parser import HTMLParser
from typing import Any, Dict, Generator, List, Optional, Tuple, cast

from sharepoint2text.parsing.exceptions import ExtractionError, ExtractionFailedError
from sharepoint2text.parsing.extractors._model import source_metadata
from sharepoint2text.parsing.models import (
    Annotation,
    CellValue,
    ContentUnit,
    DocumentMetadata,
    ExtractedDocument,
    JsonValue,
    Table,
)

logger = logging.getLogger(__name__)

# Tags to remove entirely (including their content)
REMOVE_TAGS = {"script", "style", "noscript", "iframe", "object", "embed", "applet"}

# Void/self-closing tags (HTML parser still reports start tags for these).
_VOID_TAGS = frozenset(
    {
        "br",
        "hr",
        "img",
        "input",
        "meta",
        "link",
        "area",
        "base",
        "col",
        "embed",
        "param",
        "source",
        "track",
        "wbr",
    }
)

# Precompiled regexes (hot paths).
_RE_WS = re.compile(r"\s+")
_RE_MULTI_NL = re.compile(r"\n{3,}")
_RE_CHARSET_ATTR_BYTES = re.compile(
    rb'<meta[^>]+charset=["\']?([^"\'\s>]+)', re.IGNORECASE
)
_RE_CHARSET_IN_CONTENT = re.compile(r"charset=([^\s;]+)", re.IGNORECASE)

# Block-level tags that should have newlines around them
BLOCK_TAGS = {
    "p",
    "div",
    "section",
    "article",
    "header",
    "footer",
    "nav",
    "aside",
    "main",
    "h1",
    "h2",
    "h3",
    "h4",
    "h5",
    "h6",
    "blockquote",
    "pre",
    "address",
    "figure",
    "figcaption",
    "form",
    "fieldset",
    "ul",
    "ol",
    "li",
    "dl",
    "dt",
    "dd",
    "table",
    "tr",
    "hr",
    "br",
}


class _HtmlTreeBuilder(HTMLParser):
    """
    Build a simple tree structure from HTML for processing.

    Creates a lightweight DOM-like structure that can be traversed
    for text extraction without external dependencies.

    Each node has:
        - tag: element tag name
        - attrs: dictionary of attributes
        - children: list of child nodes
        - text: text content before children
        - tail: text content after this element (before next sibling)
    """

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        # Root node
        self.root: Dict = {
            "tag": "root",
            "attrs": {},
            "children": [],
            "text": "",
            "tail": "",
        }
        # Stack for building tree
        self.stack: List[Dict] = [self.root]
        # Track if we're inside a tag whose content should be ignored
        self.skip_depth = 0
        # Track the last closed element for tail text
        self.last_closed: Optional[Dict] = None

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        """Record an opening markup element in the extraction tree.

        Args:
            tag: Normalized HTML element name supplied by the parser.
            attrs: Element attributes as name and optional-value pairs.

        Returns:
            None.
        """
        tag = tag.lower()
        attrs_dict = {k: v for k, v in attrs if v is not None}

        node = {"tag": tag, "attrs": attrs_dict, "children": [], "text": "", "tail": ""}

        if self.skip_depth > 0:
            self.skip_depth += 1
            return

        if tag in REMOVE_TAGS:
            self.skip_depth = 1
            return

        # Clear last_closed since we're starting a new element
        self.last_closed = None

        # Add to parent's children
        self.stack[-1]["children"].append(node)
        # Push onto stack (for non-void elements)
        if tag not in _VOID_TAGS:
            self.stack.append(node)
        else:
            # For void elements, they become the "last closed" element
            self.last_closed = node

    def handle_endtag(self, tag: str) -> None:
        """Close the active markup element when its tag matches.

        Args:
            tag: Normalized HTML element name supplied by the parser.

        Returns:
            None.
        """
        tag = tag.lower()

        if self.skip_depth > 0:
            self.skip_depth -= 1
            return

        # Pop from stack if this closes the current element
        if len(self.stack) > 1 and self.stack[-1]["tag"] == tag:
            self.last_closed = self.stack.pop()

    def handle_data(self, data: str) -> None:
        """Attach character data to the active markup node.

        Args:
            data: Text or comment content supplied by the parser.

        Returns:
            None.
        """
        if self.skip_depth > 0:
            return

        if self.last_closed is not None:
            # Text after a closed element goes to its tail
            self.last_closed["tail"] += data
        elif self.stack:
            # Text inside an element goes to its text
            self.stack[-1]["text"] += data

    def handle_comment(self, data: str) -> None:
        """Ignore markup comments during text extraction.

        Args:
            data: Text or comment content supplied by the parser.

        Returns:
            None.
        """
        # Comments are intentionally excluded from the extracted text.
        pass

    def get_tree(self) -> Dict:
        """Return the mutable markup tree assembled by the parser.

        Returns:
            Root node of the parsed markup tree.
        """
        return self.root


class _HtmlTextExtractor:
    """Helper class to extract text from the parsed HTML tree with performance optimizations."""

    def __init__(self, root: Dict):
        self.root = root
        self.tables: list[Table] = []
        self.headings: List[Dict[str, str]] = []
        self.links: List[Dict[str, str]] = []
        self.title = ""
        self.language = ""
        self.charset = ""
        self.description = ""
        self.keywords = ""
        self.author = ""
        # Performance optimization: cache frequently accessed nodes
        self._node_cache: Dict[Tuple[int, str], List[Dict]] = {}
        self._single_node_cache: Dict[Tuple[int, str], Optional[Dict]] = {}

    def _get_node_text(
        self, node: Dict, include_children: bool = True, include_tail: bool = False
    ) -> str:
        """Get all text content from a node and its descendants."""
        parts = []
        if node.get("text"):
            parts.append(node["text"])

        if include_children:
            for child in node.get("children", []):
                parts.append(self._get_node_text(child, True, include_tail=True))

        # Include tail text if requested (text after this element)
        if include_tail and node.get("tail"):
            parts.append(node["tail"])

        return "".join(parts)

    def _find_nodes(self, node: Dict, tag: str) -> List[Dict]:
        """Find all descendant nodes with the given tag, with caching."""
        # Use tuple of node id and tag as cache key
        cache_key = (id(node), tag)
        if cache_key in self._node_cache:
            return self._node_cache[cache_key]

        result = []
        if node.get("tag") == tag:
            result.append(node)
        for child in node.get("children", []):
            result.extend(self._find_nodes(child, tag))

        # Cache result for future calls
        self._node_cache[cache_key] = result
        return result

    def _find_node(self, node: Dict, tag: str) -> Optional[Dict]:
        """Find first descendant node with the given tag, with caching."""
        # Use tuple of node id and tag as cache key
        cache_key = (id(node), tag)
        if cache_key in self._single_node_cache:
            return self._single_node_cache[cache_key]

        if node.get("tag") == tag:
            self._single_node_cache[cache_key] = node
            return node
        for child in node.get("children", []):
            found = self._find_node(child, tag)
            if found:
                self._single_node_cache[cache_key] = found
                return found

        self._single_node_cache[cache_key] = None
        return None

    def _table_text(self, node: Dict) -> str:
        """Read inline content and tails while leaving nested tables independent."""
        parts = [node.get("text") or ""]
        for child in node.get("children", []):
            if child.get("tag") not in {"table", "br"}:
                parts.append(self._table_text(child))
            else:
                parts.append(" ")
            parts.append(child.get("tail") or "")
        return "".join(parts)

    def _table_rows(self, node: Dict) -> Generator[Dict, None, None]:
        """Yield rows owned by this table, including those in row groups."""
        for child in node.get("children", []):
            if child.get("tag") == "tr":
                yield child
            elif child.get("tag") in ("thead", "tbody", "tfoot"):
                yield from self._table_rows(child)

    def _read_table(self, table_node: Dict) -> Table:
        """Read a single HTML or EPUB table independently of its nested tables."""
        caption = next(
            (
                self._table_text(child)
                for child in table_node.get("children", [])
                if child.get("tag") == "caption"
            ),
            "",
        )
        rows = []
        for tr in self._table_rows(table_node):
            row = [
                _RE_WS.sub(" ", self._table_text(child).strip())
                for child in tr.get("children", [])
                if child.get("tag") in ("th", "td")
            ]
            if row:
                rows.append(row)
        return Table(
            rows=cast(list[list[CellValue]], rows),
            caption=_RE_WS.sub(" ", caption.strip()) or None,
        )

    def _extract_table(self, table_node: Dict) -> str:
        """Record one table and return its aligned plain text."""
        table = self._read_table(table_node)
        self.tables.append(table)
        return self._format_table_as_text(cast(list[list[str]], table.rows))

    def _format_table_as_text(self, table_data: List[List[str]]) -> str:
        """Format a table as readable text with aligned columns."""
        if not table_data:
            return ""

        # Calculate column widths
        num_cols = max(len(row) for row in table_data) if table_data else 0
        col_widths = [0] * num_cols

        for row in table_data:
            for i, cell in enumerate(row):
                if i < num_cols:
                    col_widths[i] = max(col_widths[i], len(cell))

        # Build text representation
        lines = []
        for row in table_data:
            # Pad row to full width
            padded_row = row + [""] * (num_cols - len(row))
            formatted_cells = []
            for i, cell in enumerate(padded_row):
                formatted_cells.append(cell.ljust(col_widths[i]))
            lines.append(" | ".join(formatted_cells).rstrip())

        return "\n".join(lines)

    def _extract_headings(self) -> None:
        """Extract all headings with their level, optimized to avoid repeated tree walks."""
        # Collect all headings in a single tree traversal
        all_headings: List[Tuple[Dict, int]] = []
        self._collect_headings_recursive(self.root, all_headings)

        # Process collected headings
        for node, level in all_headings:
            text = self._get_node_text(node).strip()
            text = _RE_WS.sub(" ", text)
            if text:
                self.headings.append({"level": f"h{level}", "text": text})

    def _collect_headings_recursive(self, node: Dict, result: List) -> None:
        """Recursively collect all heading nodes."""
        tag = node.get("tag", "")
        if tag in {"h1", "h2", "h3", "h4", "h5", "h6"}:
            level = int(tag[1])
            result.append((node, level))

        for child in node.get("children", []):
            self._collect_headings_recursive(child, result)

    def _extract_links(self) -> None:
        """Extract all links with their text and href, optimized to avoid repeated tree walks."""
        # Collect all links in a single tree traversal
        all_links: List[Dict] = []
        self._collect_links_recursive(self.root, all_links)

        # Process collected links
        for node in all_links:
            href = node.get("attrs", {}).get("href", "")
            if href:  # Only process if href exists
                text = self._get_node_text(node).strip()
                text = _RE_WS.sub(" ", text)
                if text:  # Only include if text exists
                    self.links.append({"text": text, "href": href})

    def _collect_links_recursive(self, node: Dict, result: List) -> None:
        """Recursively collect all link nodes."""
        if node.get("tag") == "a":
            result.append(node)

        for child in node.get("children", []):
            self._collect_links_recursive(child, result)

    def _extract_metadata(self, path: Optional[str]) -> None:
        """Extract metadata from HTML document, optimized to avoid repeated tree walks."""
        # Extract title
        title_node = self._find_node(self.root, "title")
        if title_node:
            self.title = self._get_node_text(title_node).strip()

        # Extract language from html tag
        html_node = self._find_node(self.root, "html")
        if html_node:
            lang = html_node.get("attrs", {}).get("lang", "")
            if lang:
                self.language = lang

        # Extract from meta tags using optimized collection
        meta_nodes: List[Dict] = []
        self._collect_nodes_by_tag(self.root, "meta", meta_nodes)

        for meta in meta_nodes:
            attrs = meta.get("attrs", {})

            # charset
            if "charset" in attrs:
                self.charset = attrs["charset"]

            # http-equiv content-type
            if attrs.get("http-equiv", "").lower() == "content-type":
                content = attrs.get("content", "")
                match = _RE_CHARSET_IN_CONTENT.search(content)
                if match:
                    self.charset = match.group(1)

            # name-based meta tags
            name = attrs.get("name", "").lower()
            content = attrs.get("content", "")
            if name == "description" and content:
                self.description = content
            elif name == "keywords" and content:
                self.keywords = content
            elif name == "author" and content:
                self.author = content

    def _collect_nodes_by_tag(self, node: Dict, tag: str, result: List) -> None:
        """Recursively collect all nodes with the given tag."""
        if node.get("tag") == tag:
            result.append(node)

        for child in node.get("children", []):
            self._collect_nodes_by_tag(child, tag, result)

    def _process_node(
        self, node: Dict, depth: int = 0, include_tail: bool = False
    ) -> str:
        """Recursively process a node and return its text representation."""
        tag = node.get("tag", "")

        if tag in REMOVE_TAGS:
            return ""

        result_parts = []

        # Handle tables specially
        if tag == "table":
            table_text = "\n\n".join(
                self._extract_table(table) for table in self._find_nodes(node, "table")
            )
            result = "\n" + table_text + "\n"
            # Add tail text
            if include_tail and node.get("tail"):
                result += node["tail"]
            return result

        # Handle list items
        if tag == "li":
            text_parts: list[str] = []
            if node.get("text"):
                text_parts.append(node["text"])
            for child in node.get("children", []):
                text_parts.append(
                    self._process_node(child, depth + 1, include_tail=True)
                )
            text = _RE_WS.sub(" ", "".join(text_parts).strip())
            result = "  " * depth + "- " + text + "\n"
            # Add tail text
            if include_tail and node.get("tail"):
                result += node["tail"]
            return result

        # Handle headings
        if tag in {"h1", "h2", "h3", "h4", "h5", "h6"}:
            text = self._get_node_text(node).strip()
            text = _RE_WS.sub(" ", text)
            result = "\n" + text + "\n"
            # Add tail text
            if include_tail and node.get("tail"):
                result += node["tail"]
            return result

        # Handle line breaks
        if tag == "br":
            result = "\n"
            if include_tail and node.get("tail"):
                result += node["tail"]
            return result

        # Handle horizontal rules
        if tag == "hr":
            result = "\n---\n"
            if include_tail and node.get("tail"):
                result += node["tail"]
            return result

        # Add node's own text
        if node.get("text"):
            result_parts.append(node["text"])

        # Process children (include tail for all children)
        for child in node.get("children", []):
            child_text = self._process_node(child, depth, include_tail=True)
            result_parts.append(child_text)

        result = "".join(result_parts)

        # Add newlines around block elements
        if tag in BLOCK_TAGS:
            result = "\n" + result.strip() + "\n"

        # Add tail text for this node
        if include_tail and node.get("tail"):
            result += node["tail"]

        return result

    def extract(self, path: Optional[str] = None) -> str:
        """Extract and return the full text content.

        Args:
            path: Optional source path used to populate HTML metadata.

        Returns:
            Extracted document text with block-level structure preserved.
        """
        self._extract_metadata(path)
        self._extract_headings()
        self._extract_links()

        # Find the body or use root
        body = self._find_node(self.root, "body")
        if body:
            text = self._process_node(body)
        else:
            text = self._process_node(self.root)

        # Clean up the text
        # Collapse multiple newlines to maximum of 2
        text = _RE_MULTI_NL.sub("\n\n", text)
        # Remove leading/trailing whitespace from lines
        lines = [line.strip() for line in text.split("\n")]
        text = "\n".join(lines)
        # Remove leading/trailing newlines
        text = text.strip()

        return text


def read_html(
    file_like: io.BytesIO, path: str | None = None, *, ignore_images: bool = False
) -> Generator[ExtractedDocument, Any, None]:
    """
    Extract all relevant content from an HTML document.

    Primary entry point for HTML extraction. Detects encoding, parses the
    document with Python's html.parser, removes unwanted elements (scripts,
    styles), and extracts text with preserved structure.

    This function uses a generator pattern for API consistency with other
    extractors, even though HTML files contain exactly one document.

    Args:
        file_like: BytesIO object containing the complete HTML file data.
            The stream position is reset to the beginning before reading.
        path: Optional filesystem path to the source file. If provided,
            populates file metadata (filename, extension, folder) in the
            returned document source metadata.
        ignore_images: If True, skip image extraction (not applicable for this format).

    Yields:
        ExtractedDocument: Single canonical HTML document containing:
            - content: Full extracted text with formatting
            - tables: Structured table data as nested lists
            - headings: List of heading elements with level
            - links: List of anchor elements with href
            - metadata: HtmlMetadata with title, charset, etc.

    Note:
        On parse failure, yields an empty canonical document rather than raising.
        A warning is logged when parsing fails completely.

    Example:
        >>> import io
        >>> with open("report.html", "rb") as f:
        ...     data = io.BytesIO(f.read())
        ...     for doc in read_html(data, path="report.html"):
        ...         print(f"Title: {doc.metadata.title}")
        ...         for heading in doc.properties["html.headings"]:
        ...             print(f"  {heading['level']}: {heading['text']}")
    """
    try:
        file_like.seek(0)

        content = file_like.read()

        # Detect encoding from content if possible, default to utf-8
        encoding = "utf-8"

        # Try to detect encoding from meta tag or BOM
        if content.startswith(b"\xef\xbb\xbf"):
            encoding = "utf-8"
            content = content[3:]
        elif content.startswith(b"\xff\xfe"):
            encoding = "utf-16-le"
        elif content.startswith(b"\xfe\xff"):
            encoding = "utf-16-be"
        else:
            # Try to find charset in meta tag
            # Only scan the head of the document for meta charset.
            charset_match = _RE_CHARSET_ATTR_BYTES.search(content[:8192])
            if charset_match:
                encoding = charset_match.group(1).decode("ascii", errors="ignore")

        try:
            html_text = content.decode(encoding, errors="replace")
        except (UnicodeDecodeError, LookupError) as exc:
            logger.warning(
                "Using UTF-8 for HTML",
                extra={"error_type": type(exc).__name__, "fallback_encoding": "utf-8"},
            )
            html_text = content.decode("utf-8", errors="replace")

        # Parse the HTML
        try:
            parser = _HtmlTreeBuilder()
            parser.feed(html_text)
            root = parser.get_tree()
        except (ValueError, RecursionError) as exc:
            # Last resort: return empty content
            logger.error(
                "Returning empty content after HTML parsing failed",
                extra={"error_type": type(exc).__name__},
            )
            yield ExtractedDocument(
                format="html",
                source=source_metadata(path, encoding=encoding),
                units=[ContentUnit(number=1, kind="document")],
            )
            return

        # Extract text content
        extractor = _HtmlTextExtractor(root)
        text = extractor.extract(path)

        logger.debug(
            "Extracted HTML",
            extra={
                "character_count": len(text),
                "table_count": len(extractor.tables),
                "link_count": len(extractor.links),
            },
        )

        metadata_properties = (
            {"html.charset": extractor.charset} if extractor.charset else {}
        )
        yield ExtractedDocument(
            format="html",
            source=source_metadata(path, encoding=encoding),
            metadata=DocumentMetadata(
                title=extractor.title or None,
                author=extractor.author or None,
                subject=extractor.description or None,
                keywords=[
                    item.strip()
                    for item in re.split(r"[;,]", extractor.keywords)
                    if item.strip()
                ],
                language=extractor.language or None,
                properties=cast(dict[str, JsonValue], metadata_properties),
            ),
            units=[
                ContentUnit(
                    number=1,
                    kind="document",
                    text=text,
                    tables=extractor.tables,
                    annotations=[
                        Annotation(
                            kind="hyperlink",
                            text=link.get("text", ""),
                            target=link.get("href") or None,
                        )
                        for link in extractor.links
                    ],
                )
            ],
            properties={"html.headings": cast(JsonValue, extractor.headings)},
        )
    except ExtractionError:
        raise
    except (OSError, UnicodeDecodeError, LookupError, ValueError) as exc:
        raise ExtractionFailedError("Failed to extract HTML file", cause=exc) from exc
