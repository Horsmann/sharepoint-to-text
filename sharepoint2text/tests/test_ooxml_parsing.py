"""Verify that Office XML filtering preserves content and parser protections."""

import gc
from contextlib import closing
from io import BytesIO
from unittest import TestCase
from weakref import ref
from zipfile import ZipFile

from defusedxml.common import EntitiesForbidden

from sharepoint2text.parsing import _defused_xml as ET
from sharepoint2text.parsing.extractors.ms_modern import docx_extractor as word
from sharepoint2text.parsing.extractors.ms_modern.ooxml_namespaces import (
    A_NS,
    P_NS,
    PKG_RELS_NS,
    R_NS,
    W_NS,
    W_RPR,
    W_TBL,
)
from sharepoint2text.parsing.extractors.ms_modern.pptx_extractor import _PptxContext

tc = TestCase()


def test_word_omits_formatting_but_retains_styles_sections_and_table_text() -> None:
    """Keep structural properties and reuse the table's rendered text in sections."""
    data = BytesIO()
    with ZipFile(data, "w") as archive:
        archive.writestr(
            "word/document.xml",
            f"""<document xmlns="{W_NS}" xmlns:w="{W_NS}"><body>
            <p><fldSimple w:instr="TOC"><r><t>Start</t><tab/><t>1</t></r></fldSimple></p>
            <p><pPr><pStyle w:val="H"/></pPr>
            <r><rPr><b/><color w:val="FFFFFF"/></rPr><t>Start</t></r></p>
            <tbl><tr><tc><tcPr><tcW w:w="20"/></tcPr>
            <p><r><t>Tea &amp; coffee</t></r></p><p><r><t>€5</t></r></p>
            </tc></tr></tbl><sectPr><pgSz w:w="1440" w:h="2880"/></sectPr>
            </body></document>""",
        )
        archive.writestr(
            "word/styles.xml",
            f'<w:styles xmlns:w="{W_NS}"><w:latentStyles/><w:style w:styleId="H">'
            '<w:name w:val="Heading 1"/></w:style></w:styles>',
        )
    with closing(word._DocxContext(data)) as context:
        body = context.document_body
        tc.assertEqual([], list(body.iter(W_RPR)))
        analysis = word._analyze_document_body(context)
        tc.assertEqual("Heading 1", analysis.paragraphs[1].style)
        tc.assertEqual(
            [
                {
                    "page_width_inches": 1.0,
                    "page_height_inches": 2.0,
                    "orientation": None,
                }
            ],
            analysis.sections,
        )
        tc.assertEqual([["Tea & coffee\n€5"]], analysis.tables[0].rows)
        tc.assertEqual(["Tea & coffee €5"], analysis.table_text[body.find(W_TBL)])
        (toc,) = word._tables_of_contents_with_text(context, analysis)
        tc.assertEqual("Start\nTea & coffee €5", toc.entries[0].text)


def _slides() -> BytesIO:
    """Build a deck with one unique slide and a second slide referenced twice."""
    data = BytesIO()
    with ZipFile(data, "w") as archive:
        archive.writestr(
            "ppt/presentation.xml",
            f'<p:presentation xmlns:p="{P_NS}" xmlns:r="{R_NS}"><p:sldIdLst>'
            '<p:sldId r:id="a"/><p:sldId r:id="b"/><p:sldId r:id="b"/>'
            "</p:sldIdLst></p:presentation>",
        )
        archive.writestr(
            "ppt/_rels/presentation.xml.rels",
            f'<Relationships xmlns="{PKG_RELS_NS}">'
            '<Relationship Id="a" Type="slide" Target="slides/slide1.xml"/>'
            '<Relationship Id="b" Type="slide" Target="slides/slide2.xml"/>'
            "</Relationships>",
        )
        for number in (1, 2):
            archive.writestr(
                f"ppt/slides/slide{number}.xml",
                f'<p:sld xmlns:p="{P_NS}" xmlns:d="{A_NS}"><p:spTree><p:sp><p:spPr>'
                '<d:xfrm><d:off x="2" y="7"/></d:xfrm>'
                "<d:custGeom><d:pathLst><d:path/></d:pathLst></d:custGeom></p:spPr>"
                "<p:txBody><d:p><d:r><d:rPr/><d:t>Text</d:t></d:r></d:p></p:txBody>"
                "</p:sp></p:spTree></p:sld>",
            )
    return data


def test_slides_discard_geometry_and_keep_position_and_text() -> None:
    """Match DrawingML by namespace even with an unconventional prefix."""
    with closing(_PptxContext(_slides())) as context:
        root = context.get_slide_root(context.slide_order[0])
        tc.assertEqual([], list(root.iter(f"{{{A_NS}}}custGeom")))
        tc.assertEqual({"x": "2", "y": "7"}, next(root.iter(f"{{{A_NS}}}off")).attrib)
        tc.assertEqual("Text", next(root.iter(f"{{{A_NS}}}t")).text)


def test_slide_trees_are_retained_only_for_repeated_parts() -> None:
    """Release single-use slide XML while reusing identical slide references."""
    with closing(_PptxContext(_slides())) as context:
        first, second, repeated = context.slide_order
        slide = context.get_slide_root(first)
        reference = ref(slide)
        del slide
        gc.collect()
        tc.assertIsNone(reference())
        shared = context.get_slide_root(second)
        tc.assertIsNotNone(shared)
        tc.assertIs(shared, context.get_slide_root(repeated))


def test_filter_keeps_matching_root_and_decodes_utf16() -> None:
    """Keep the root when a descendant with the same qualified name is skipped."""
    data = f'<w:rPr xmlns:w="{W_NS}">π<w:rPr><w:b/></w:rPr>€</w:rPr>'
    root = ET.fromstring_without(data.encode("utf-16"), frozenset({W_RPR}))
    tc.assertEqual(W_RPR, root.tag)
    tc.assertEqual("π€", root.text)
    tc.assertEqual([], list(root))


def test_filter_keeps_foreign_names_and_skips_nested_character_data() -> None:
    """Keep text around skipped elements and preserve unrelated namespaces."""
    data = f'<p xmlns:w="{W_NS}">A<w:rPr>ignore<w:b/>me</w:rPr>B<rPr>C</rPr>D</p>'
    root = ET.fromstring_without(data.encode(), frozenset({W_RPR}))
    tc.assertEqual("AB", root.text)
    (child,) = root
    tc.assertEqual("rPr", child.tag)
    tc.assertEqual("C", child.text)
    tc.assertEqual("D", child.tail)


def test_filter_rejects_malformed_ignored_elements() -> None:
    """Require well-formed XML even in discarded formatting."""
    data = f'<p xmlns:w="{W_NS}"><w:rPr><w:b></w:rPr></p>'
    with tc.assertRaises(ET.ParseError):
        ET.fromstring_without(data.encode(), frozenset({W_RPR}))


def test_filter_rejects_entities_in_ignored_elements() -> None:
    """Keep defusedxml's entity protection active for the whole input."""
    data = f'<!DOCTYPE p [<!ENTITY label "value">]><p xmlns:w="{W_NS}"><w:rPr>&label;</w:rPr></p>'
    with tc.assertRaises(EntitiesForbidden):
        ET.fromstring_without(data.encode(), frozenset({W_RPR}))
