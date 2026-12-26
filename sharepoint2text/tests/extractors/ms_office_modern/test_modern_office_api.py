"""Verify annotation extraction across Word and PowerPoint."""

from unittest import TestCase

from sharepoint2text.parsing.models import ExtractedDocument

tc = TestCase()
tc.maxDiff = None


def test_extract_annotations__api_integration() -> None:
    """Test that extract_annotations flag works via the read_file API."""
    import sharepoint2text

    docx_path = "sharepoint2text/tests/resources/modern_ms/word/sample_with_comment_and_table.docx"
    pptx_path = (
        "sharepoint2text/tests/resources/modern_ms/powerpoint/pptx_formula_image.pptx"
    )

    options = sharepoint2text.ExtractionOptions(extract_annotations=True)

    # DOCX via read_file API
    docx: ExtractedDocument = next(
        sharepoint2text.read_file(docx_path, options=options)
    )
    tc.assertIn("[Comment:", docx.full_text)
    tc.assertIn("Nice!", docx.full_text)
    # Verify consistency
    concatenated = "\n".join(unit.text for unit in docx.units if unit.text).strip()
    tc.assertEqual(docx.full_text, concatenated)

    # PPTX via read_file API
    pptx: ExtractedDocument = next(
        sharepoint2text.read_file(pptx_path, options=options)
    )
    tc.assertIn("[Comment:", pptx.full_text)
    tc.assertIn("Not second?", pptx.full_text)
    # Verify consistency
    concatenated = "\n".join(unit.text for unit in pptx.units if unit.text).strip()
    tc.assertEqual(pptx.full_text, concatenated)
