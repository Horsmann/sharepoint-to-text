"""Share annotation and image checks across OpenDocument tests."""

from unittest import TestCase

from sharepoint2text.parsing.models import (
    Annotation,
    ContentUnit,
    ExtractedDocument,
    ImageAsset,
)

tc = TestCase()
tc.maxDiff = None


def _annotations(owner: ExtractedDocument | ContentUnit, kind: str) -> list[Annotation]:
    """Select annotations of the requested kind from a document or unit."""
    records = (
        list(owner.iter_annotations())
        if isinstance(owner, ExtractedDocument)
        else owner.annotations
    )
    return [annotation for annotation in records if annotation.kind == kind]


def _assert_image(
    image: ImageAsset,
    *,
    number: int,
    unit_number: int,
    media_type: str,
    width: int,
    height: int,
    format_name: str,
) -> None:
    """Check image metadata and the containing unit number."""
    tc.assertEqual(number, image.number)
    tc.assertEqual(unit_number, image.properties[f"{format_name}.unit_number"])
    tc.assertEqual(media_type, image.media_type)
    tc.assertEqual(width, image.width)
    tc.assertEqual(height, image.height)
