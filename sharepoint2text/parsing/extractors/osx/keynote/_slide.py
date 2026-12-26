"""Share slide content between the IWA and APXL readers."""

from dataclasses import dataclass, field


@dataclass
class _Slide:
    """Keep ordered slide content and package paths until images are requested."""

    text: str = ""
    title: str | None = None
    notes: str = ""
    images: list[str] = field(default_factory=list)
    layout_images: list[str] = field(default_factory=list)
