"""Check SVG text, metadata, routing and malformed input through the public API."""

import io
import zipfile
from pathlib import Path
from unittest import TestCase

import sharepoint2text as sp

tc = TestCase()
SAMPLES = Path(__file__).parents[1] / "resources" / "svg"


def test_svg_chart_in_source_order() -> None:
    """Keep chart labels in source order and document descriptions in metadata."""
    path = SAMPLES / "ridership.svg"
    (document,) = sp.read_file(path)

    tc.assertTrue(sp.is_supported_file(path))
    tc.assertEqual("svg", document.format)
    tc.assertEqual("ridership.svg", document.source.filename)
    tc.assertEqual(".svg", document.source.extension)
    tc.assertEqual("image/svg+xml", document.source.media_type)
    tc.assertEqual("Weekday ridership", document.metadata.title)
    tc.assertEqual(
        "Daily boardings on three tram lines, highest on the riverside route.",
        document.metadata.subject,
    )
    tc.assertEqual("en", document.metadata.language)
    expected = (
        "Tram boardings\nDaily average · May 2026\nRiverside\n8,800\n"
        "Old Town\n6,300\nPark & Ride\n4,200"
    )
    tc.assertEqual(
        [sp.ContentUnit(number=1, kind="document", text=expected)], document.units
    )
    tc.assertEqual(expected, document.full_text)


def test_svg_beyond_the_horizon() -> None:
    """Keep the poster's top caption last in XML order and its metadata separate."""
    (document,) = sp.read_file(SAMPLES / "beyond-the-horizon.svg")

    tc.assertEqual("Beyond the Horizon", document.metadata.title)
    tc.assertEqual(
        "An illustrated night landscape with a turquoise lake, layered mountains, "
        "stars and a warm rising moon. The title and subtitle are live editable text.",
        document.metadata.subject,
    )
    expected = (
        "Beyond the\n"
        "Horizon.\n"
        "Every new beginning starts with curiosity.\n"
        "THE ART OF EXPLORATION"
    )
    tc.assertEqual(
        [sp.ContentUnit(number=1, kind="document", text=expected)], document.units
    )
    tc.assertEqual(expected, document.full_text)


def test_svg_text_path_and_positioned_lines() -> None:
    """Read curved and multiline labels once, omitting unused definitions."""
    data = (SAMPLES / "market.svg").read_bytes()
    (document,) = sp.read_bytes(data, mime_type="Image/SVG+XML; charset=utf-8")

    tc.assertEqual("svg", document.format)
    tc.assertEqual("in_memory.svg", document.source.filename)
    tc.assertEqual("de", document.metadata.language)
    tc.assertEqual(
        "Frühlingsmarkt\nKaffee & Kuchen\nMünchen · Isarauen\n10–18 Uhr",
        document.full_text,
    )


def test_svg_without_labels() -> None:
    """Return one empty document unit for a drawing made entirely of paths."""
    (document,) = sp.read_file(SAMPLES / "compass.svg")

    tc.assertEqual(sp.DocumentMetadata(), document.metadata)
    tc.assertEqual([sp.ContentUnit(number=1, kind="document")], document.units)
    tc.assertEqual("", document.full_text)


def test_svg_inline_content_and_prefixes() -> None:
    """Preserve inline punctuation, nested links, span tails and repeated labels."""
    data = """<s:svg xmlns:s="http://www.w3.org/2000/svg" lang="ja">
      <s:text>  東<s:tspan>京<s:a href="#map">駅</s:a></s:tspan>!   1&#x2192;2 </s:text>
      <s:text><![CDATA[A < B]]></s:text>
      <s:text>A &lt; B</s:text>
    </s:svg>""".encode(
        "utf-16"
    )
    (document,) = sp.read_bytes(
        data, filename="map.SVG", options=sp.ExtractionOptions(include_images=False)
    )

    tc.assertTrue(sp.is_supported_file("map.SVG"))
    tc.assertEqual("map.SVG", document.source.filename)
    tc.assertEqual("ja", document.metadata.language)
    tc.assertEqual("東京駅! 1→2\nA < B\nA < B", document.full_text)


def test_svg_omits_non_content() -> None:
    """Exclude hidden, foreign and non-rendered text while preserving tails."""
    data = b"""<svg xmlns:other="urn:other">
      <title>  </title><desc>  First
        drawing  </desc>
      <metadata><text>draft</text></metadata>
      <script>code()</script><style>text { fill: red }</style>
      <other:text>Foreign</other:text>
      <symbol><text>Template</text></symbol>
      <clipPath><text>Crop</text></clipPath>
      <g display="none"><text>Hidden</text></g>
      <text style="fill: red; visibility: hidden">Invisible</text>
      <text>Start<tspan style="display:none">skip</tspan> end<title>Tip</title>!</text>
      <text/><text>    </text>
    </svg>"""
    (document,) = sp.read_bytes(data, extension=".svg")

    tc.assertIsNone(document.metadata.title)
    tc.assertEqual("First drawing", document.metadata.subject)
    tc.assertEqual("Start end!", document.full_text)


def test_svg_in_archive_keeps_text_when_images_are_disabled() -> None:
    """Treat SVG archive members as text-bearing documents."""
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w") as archive:
        archive.writestr("plots/Q1.SVG", b"<svg><text>Sales</text></svg>")

    (document,) = sp.read_bytes(
        data, filename="charts.zip", options=sp.ExtractionOptions(include_images=False)
    )

    tc.assertEqual("charts.zip!/plots/Q1.SVG", document.source.path)
    tc.assertEqual("Sales", document.full_text)
    tc.assertEqual([], list(document.iter_images()))


def test_invalid_svg_input() -> None:
    """Reject malformed XML, non-SVG roots and custom entities consistently."""
    for data in (
        b"",
        b"   ",
        b"<svg><text>unfinished",
        b"<report><text>Other XML</text></report>",
        b'<svg xmlns="urn:other"><text>Wrong namespace</text></svg>',
        b'<!DOCTYPE svg [<!ENTITY label "secret">]><svg><text>&label;</text></svg>',
    ):
        with tc.subTest(data=data), tc.assertRaises(sp.ExtractionFailedError) as raised:
            list(sp.read_bytes(data, extension="svg"))
        tc.assertEqual("Failed to extract SVG file", str(raised.exception))
        tc.assertIsNotNone(raised.exception.__cause__)


def test_svg_diagram_labels() -> None:
    """Read XHTML line breaks and inline labels without repeating switch fallbacks."""
    data = b"""<svg xmlns="http://www.w3.org/2000/svg">
      <switch>
        <foreignObject width="120" height="80">
          <div xmlns="http://www.w3.org/1999/xhtml">
            <div>Step <b>1</b></div><div>Open<br/>file</div>
            <script>skip()</script>
          </div>
        </foreignObject>
        <text>Step 1 Open file</text>
      </switch>
      <text>Done</text>
    </svg>"""
    (document,) = sp.read_bytes(data, extension="svg")
    tc.assertEqual("Step 1\nOpen\nfile\nDone", document.full_text)


def test_svg_inherits_space_preservation() -> None:
    """Keep author-specified spacing within labels and collapse default spacing."""
    data = b"""<svg xml:space="preserve">
      <g><text>A  <tspan>B</tspan>   C</text></g>
      <text xml:space="default">A  <tspan>B</tspan>   C</text>
    </svg>"""
    (document,) = sp.read_bytes(data, extension="svg")
    tc.assertEqual("A  B   C\nA B C", document.full_text)


def test_svg_inline_space_overrides() -> None:
    """Apply span spacing locally and restore the parent's rules for tail text."""
    data = b"""<svg>
      <text>A  <tspan xml:space="preserve">B   C</tspan>   D</text>
      <text xml:space="preserve">A  <tspan xml:space="default">B   C</tspan>   D</text>
      <text>A   <tspan>   B   </tspan>  C</text>
    </svg>"""
    (document,) = sp.read_bytes(data, extension="svg")
    tc.assertEqual("A B   C D\nA  B C   D\nA B C", document.full_text)
