"""OOXML Morph transition specification and `!!` anchor validator.

PowerPoint Morph (`p159:morph`) requires an `mc:AlternateContent` block with a
`<p:fade/>` fallback for older viewers, and matches shapes across consecutive
slides using the `!!` naming convention (e.g., `!!active_nav_pill`,
`!!hero_photo_frame`, `!!footer_pill`).
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Iterable

from pptx.oxml import parse_xml


@dataclass(frozen=True)
class MorphTransitionSpec:
    """Configuration for PowerPoint OOXML Morph transitions."""

    duration_ms: int = 1200
    speed: str = "slow"
    option: str = "byObject"
    fallback_transition: str = "fade"

    def to_ooxml(self) -> str:
        """Render the `mc:AlternateContent` XML fragment for slide injection."""
        return (
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">\n'
            '  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">\n'
            f'    <p:transition spd="{self.speed}" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
            f'p14:dur="{self.duration_ms}">\n'
            f'      <p159:morph option="{self.option}"/>\n'
            "    </p:transition>\n"
            "  </mc:Choice>\n"
            "  <mc:Fallback>\n"
            f'    <p:transition spd="{self.speed}" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">\n'
            f"      <p:{self.fallback_transition}/>\n"
            "    </p:transition>\n"
            "  </mc:Fallback>\n"
            "</mc:AlternateContent>"
        )


def inject_morph_transition(slide, spec: MorphTransitionSpec | None = None) -> None:
    """Insert a `p159:morph` transition element into a python-pptx slide."""
    active_spec = spec or MorphTransitionSpec()
    xml_elem = parse_xml(active_spec.to_ooxml())
    slide.element.insert(-1, xml_elem)


def extract_morph_anchors(slide) -> list[str]:
    """Return all `!!`-prefixed shape names on a slide for Morph pairing checks."""
    return [shape.name for shape in slide.shapes if shape.name.startswith("!!")]


def validate_morph_continuity(slides: Iterable) -> list[tuple[int, set[str]]]:
    """Verify consecutive slides share `!!` morph anchors; returns missing anchors per transition."""
    slide_list = list(slides)
    gaps: list[tuple[int, set[str]]] = []
    for idx in range(1, len(slide_list)):
        prev_anchors = set(extract_morph_anchors(slide_list[idx - 1]))
        curr_anchors = set(extract_morph_anchors(slide_list[idx]))
        missing = prev_anchors - curr_anchors
        if missing:
            gaps.append((idx + 1, missing))
    return gaps
