<p align="center">
  <img src="hero_banner.svg" alt="Deck Architect Generator Banner" width="100%" />
</p>

# Deck Architect Generator

Programmatic **16:9 PowerPoint (`13.333" x 7.5"`) synthesis engine** built on `python-pptx` and raw OOXML XML injection. Designed to replace flat, bullet-heavy slide scripts with an **Obsidian-Gold architectural grid**, alternating **bento insight cards**, **inset archival media frames**, and **native PowerPoint Morph (`p159:morph`) transitions**.

---

## Architecture Walkthrough

<p align="center">
  <a href="explainer_demo.mp4">
    <img src="explainer_preview.gif" alt="4:3 Ligne-Claire Architecture Explainer Preview" width="85%" />
  </a>
</p>

> Click the preview above to watch the full **4:3 (`1280x960` @ 30fps)** Ligne-Claire Ink Story walkthrough ([explainer_demo.mp4](explainer_demo.mp4)).

---

## System Pipeline

<p align="center">
  <img src="architecture_diagram.svg" alt="System Architecture Diagram" width="100%" />
</p>

1. **Schema & Media Ingest (`deck_schema.json`)** — Defines the 16:9 canvas (`13.333" x 7.5"`), 5x4 hairline grid coordinates, 8-tab floating navbar geometry, and color palette tokens (`#090D16` obsidian, `#F59E0B` amber gold, `#06B6D4` cyan).
2. **Obsidian Layout Engine (`deck_builder_interface.py`)** — Renders 9 hairline architectural grid lines (`0.015"` stroke), a persistent floating navbar with `!!active_nav_pill`, alternating left/right `!!hero_photo_frame` containers (`0.08"` inset), and `!!footer_pill`.
3. **OOXML Morph Injector (`morph_transition_spec.py`)** — Inserts `mc:AlternateContent` blocks targeting `p159:morph` (`option="byObject"`, `1200 ms`) with a `<p:fade/>` fallback, and validates `!!`-prefixed shape continuity across consecutive slides.

---

## Rendered Slide & Morph Previews

| Editorial Slide (`03 NOTATION` — Left Media) | Morph Transition (`06 DIGITAL` — Right Media + 2x2 Bento) |
| :---: | :---: |
| <img src="sample_slide_preview.png" alt="Sample Editorial Slide Preview" width="100%" /> | <img src="sample_morph_preview.png" alt="Sample Morph Transition Preview" width="100%" /> |

Notice how `!!active_nav_pill`, `!!hero_photo_frame`, and `!!footer_pill` share identical `!!` shape names across slides, allowing PowerPoint's Morph engine to glide the active tab pill and smoothly cross-reposition the media frame between left and right columns.

---

## Observed Benchmarks (`v1` vs. `v2`)

<p align="center">
  <img src="layout_metrics.svg" alt="Observed Layout Metrics Chart" width="100%" />
</p>

Measured directly from the generated `.pptx` artifacts in [benchmark_summary.json](benchmark_summary.json):

| Artifact | Slides | Canvas | Total Shapes | Morph Anchors (`!!`) | Morph Duration | Speaker Notes |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| `test_morph.pptx` (PoC) | 2 | `13.333" x 7.5"` | 4 (`2.0/slide`) | `1/slide` (`!!hero_card`) | `1500 ms` | 0 words |
| `v1` Timeline Deck | 8 | `13.333" x 7.5"` | 84 (`10.5/slide`) | `2–6/slide` (21 total) | `1200 ms` | 616 words |
| `v2` Obsidian Bento Deck | 8 | `13.333" x 7.5"` | **224 (`28.0/slide`)** | **3/slide locked (100% parity)** | `1200 ms` | 564 words |

---

## Quick Start

```python
from deck_builder_interface import NavTabSpec, ObsidianDeckBuilder, SlideBlueprint
from morph_transition_spec import MorphTransitionSpec, validate_morph_continuity

tabs = [
    NavTabSpec("OVERVIEW", 4.3, 1.05),
    NavTabSpec("01 ORIGINS", 5.4, 1.05),
]
builder = ObsidianDeckBuilder(tabs=tabs, morph_spec=MorphTransitionSpec(duration_ms=1200))
prs = builder.create_presentation()

builder.build_slide(
    prs,
    SlideBlueprint(
        index=0,
        kicker="PROLOGUE",
        headline="The Universal Frequency",
        summary="Programmatic 16:9 deck synthesis.",
        era_footer="40,000-YEAR ARCHIVE",
        page_label="01",
        speaker_notes="Opening narrative script...",
    ),
    brand_label="ANTHROPOLOGY OF SOUND",
)

gaps = validate_morph_continuity(prs.slides)
assert not gaps, f"Missing morph anchors: {gaps}"
```

---

## Repository Contents

- `deck_builder_interface.py` — `ObsidianDeckBuilder`, `ThemeTokens`, `SlideBlueprint`, `NavTabSpec`, `BentoCardSpec`
- `morph_transition_spec.py` — `MorphTransitionSpec`, `inject_morph_transition`, `validate_morph_continuity`
- `deck_schema.json` — Declarative canvas, grid, palette, navbar, and media frame specification
- `benchmark_summary.json` — Observed shape, morph-anchor, and speaker-note metrics
- `requirements.txt` — Python dependencies (`python-pptx`, `Pillow`)
- `sample_slide_preview.png` / `sample_morph_preview.png` — Rendered 16:9 slide previews
- `hero_banner.svg` / `architecture_diagram.svg` / `layout_metrics.svg` — Vector graphics
- `explainer_demo.mp4` / `explainer_preview.gif` — 4:3 Ligne-Claire architecture explainer & preview

## License

MIT License — Copyright (c) 2026 Edward Anish. See [LICENSE](LICENSE).
