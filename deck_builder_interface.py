"""Sanitized presentation architecture interface for programmatic 16:9 PowerPoint generation.

Models the obsidian-grid editorial layout engine, floating morph-tracked navigation bar,
inset archival media frames, bento insight cards, and speaker-notes pipeline extracted
from the deck-architect-generator system.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Protocol, Sequence

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from morph_transition_spec import MorphTransitionSpec, inject_morph_transition


@dataclass(frozen=True)
class ThemeTokens:
    """Design tokens for the Obsidian-Gold editorial slide system."""

    bg_obsidian: RGBColor = RGBColor(9, 13, 22)
    grid_hairline: RGBColor = RGBColor(22, 31, 48)
    card_surface: RGBColor = RGBColor(16, 23, 38)
    card_border: RGBColor = RGBColor(35, 48, 74)
    accent_gold: RGBColor = RGBColor(245, 158, 11)
    accent_gold_light: RGBColor = RGBColor(251, 191, 36)
    accent_cyan: RGBColor = RGBColor(6, 182, 212)
    text_primary: RGBColor = RGBColor(248, 250, 252)
    text_secondary: RGBColor = RGBColor(148, 163, 184)
    text_muted: RGBColor = RGBColor(100, 116, 139)


@dataclass(frozen=True)
class NavTabSpec:
    """Horizontal navigation tab coordinates (inches) for the floating navbar."""

    label: str
    left_in: float
    width_in: float


@dataclass(frozen=True)
class BentoCardSpec:
    """Content specification for an insight card on a slide."""

    header: str
    body: str
    accent_rgb: tuple[int, int, int] = (245, 158, 11)


@dataclass(frozen=True)
class SlideBlueprint:
    """Declarative blueprint for a single 16:9 editorial slide."""

    index: int
    kicker: str
    headline: str
    summary: str
    era_footer: str
    page_label: str
    media_path: str | None = None
    media_tag: str = ""
    media_side: str = "right"
    cards: Sequence[BentoCardSpec] = field(default_factory=list)
    speaker_notes: str = ""
    enable_morph: bool = True


class SlideRenderer(Protocol):
    """Protocol for pluggable slide layout renderers."""

    def render(self, prs: Presentation, blueprint: SlideBlueprint) -> None: ...


class ObsidianDeckBuilder:
    """Builds a 13.333\" x 7.5\" widescreen presentation with morph-tracked navigation."""

    SLIDE_WIDTH_IN = 13.333
    SLIDE_HEIGHT_IN = 7.5
    GRID_X_IN = (2.2, 4.4, 6.6, 8.8, 11.0)
    GRID_Y_IN = (1.2, 2.7, 4.2, 5.7)

    def __init__(
        self,
        tabs: Sequence[NavTabSpec],
        tokens: ThemeTokens | None = None,
        morph_spec: MorphTransitionSpec | None = None,
    ) -> None:
        self.tabs = list(tabs)
        self.tokens = tokens or ThemeTokens()
        self.morph_spec = morph_spec or MorphTransitionSpec(duration_ms=1200)

    def create_presentation(self) -> Presentation:
        """Initialize a blank 16:9 widescreen Presentation."""
        prs = Presentation()
        prs.slide_width = Inches(self.SLIDE_WIDTH_IN)
        prs.slide_height = Inches(self.SLIDE_HEIGHT_IN)
        return prs

    def add_background_and_grid(self, slide) -> None:
        """Draw the deep obsidian canvas and 5x4 hairline architectural grid."""
        bg = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, 0, 0, Inches(self.SLIDE_WIDTH_IN), Inches(self.SLIDE_HEIGHT_IN)
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = self.tokens.bg_obsidian
        bg.line.fill.background()

        for x_in in self.GRID_X_IN:
            line = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(x_in), 0, Inches(0.015), Inches(self.SLIDE_HEIGHT_IN)
            )
            line.fill.solid()
            line.fill.fore_color.rgb = self.tokens.grid_hairline
            line.line.fill.background()

        for y_in in self.GRID_Y_IN:
            line = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, 0, Inches(y_in), Inches(self.SLIDE_WIDTH_IN), Inches(0.015)
            )
            line.fill.solid()
            line.fill.fore_color.rgb = self.tokens.grid_hairline
            line.line.fill.background()

    def add_floating_navbar(self, slide, active_index: int, brand_label: str) -> None:
        """Render the top frosted navbar and morph-tracked `!!active_nav_pill`."""
        nav_bg = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.3), Inches(11.733), Inches(0.48)
        )
        nav_bg.fill.solid()
        nav_bg.fill.fore_color.rgb = self.tokens.card_surface
        nav_bg.line.color.rgb = self.tokens.card_border

        brand_box = slide.shapes.add_textbox(Inches(1.0), Inches(0.36), Inches(3.2), Inches(0.35))
        btf = brand_box.text_frame
        btf.margin_left = btf.margin_top = btf.margin_right = btf.margin_bottom = 0
        bp = btf.paragraphs[0]
        bp.text = brand_label
        bp.font.name = "Segoe UI"
        bp.font.size = Pt(8.5)
        bp.font.bold = True
        bp.font.color.rgb = self.tokens.accent_gold_light

        for idx, tab in enumerate(self.tabs):
            if idx == active_index:
                continue
            tbox = slide.shapes.add_textbox(Inches(tab.left_in), Inches(0.36), Inches(tab.width_in), Inches(0.35))
            ttf = tbox.text_frame
            ttf.margin_left = ttf.margin_top = ttf.margin_right = ttf.margin_bottom = 0
            tp = ttf.paragraphs[0]
            tp.alignment = PP_ALIGN.CENTER
            tp.text = tab.label
            tp.font.name = "Segoe UI"
            tp.font.size = Pt(8)
            tp.font.bold = True
            tp.font.color.rgb = self.tokens.text_muted

        active = self.tabs[active_index]
        pill = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(active.left_in - 0.05),
            Inches(0.36),
            Inches(active.width_in + 0.1),
            Inches(0.35),
        )
        pill.name = "!!active_nav_pill"
        pill.fill.solid()
        pill.fill.fore_color.rgb = self.tokens.accent_gold
        pill.line.color.rgb = self.tokens.accent_gold_light
        ptf = pill.text_frame
        ptf.margin_top = ptf.margin_bottom = ptf.margin_left = ptf.margin_right = 0
        pp = ptf.paragraphs[0]
        pp.alignment = PP_ALIGN.CENTER
        pp.text = active.label
        pp.font.name = "Segoe UI"
        pp.font.size = Pt(8)
        pp.font.bold = True
        pp.font.color.rgb = self.tokens.bg_obsidian

    def add_floating_footer(self, slide, era_text: str, page_str: str) -> None:
        """Render the bottom morph-tracked `!!footer_pill`."""
        footer = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.3), Inches(6.88), Inches(4.733), Inches(0.34)
        )
        footer.name = "!!footer_pill"
        footer.fill.solid()
        footer.fill.fore_color.rgb = self.tokens.card_surface
        footer.line.color.rgb = self.tokens.card_border
        ftf = footer.text_frame
        ftf.margin_top = ftf.margin_bottom = ftf.margin_left = ftf.margin_right = 0
        fp = ftf.paragraphs[0]
        fp.alignment = PP_ALIGN.CENTER
        fp.text = f"◆   {era_text}   ───   PAGE {page_str}   ◆"
        fp.font.name = "Segoe UI"
        fp.font.size = Pt(8.5)
        fp.font.bold = True
        fp.font.color.rgb = self.tokens.text_secondary

    def build_slide(self, prs: Presentation, blueprint: SlideBlueprint, brand_label: str) -> None:
        """Assemble a complete slide with grid, navbar, morph transition, and notes."""
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        self.add_background_and_grid(slide)
        if blueprint.enable_morph and blueprint.index > 0:
            inject_morph_transition(slide, self.morph_spec)
        self.add_floating_navbar(slide, blueprint.index, brand_label)
        self.add_floating_footer(slide, blueprint.era_footer, blueprint.page_label)

        if blueprint.speaker_notes:
            slide.notes_slide.notes_text_frame.text = blueprint.speaker_notes
