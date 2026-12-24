---
name: idrl-deck-craft
description: >-
  End-to-end craftsmanship for IDRL and research-team executive presentations in native editable PPTX.
  Use when creating a technical/research leadership deck from scratch, restyling or unifying an existing PPTX to IDRL VI,
  converting architecture diagrams into native editable PowerPoint shapes, embedding playable MP4 demos into slides,
  auditing a deck for layout/OOXML/data consistency, or writing timed full and condensed speaker scripts.
---

# IDRL Deck Craft

Produce *fact-grounded*, *native-editable*, *audit-clean* presentations for leadership and technical reviews, paired with synchronized review PDFs and timed speaker scripts.

> **NON-NEGOTIABLE GUARDRAILS (Prevent Small Fonts & Missing Logos on Any Model)**
> 1. **ALWAYS author via `scripts/idrl_slide_kit.py` — NEVER build slides from scratch with raw `pptx.Presentation()`.** Start with `open_blank_deck()` and initialize EVERY slide via one of the **13 declarative builders** (`build_cover_slide`, `divider_slide`, `style_slide`, `build_four_layer_arch_slide`, `build_dual_matrix_slide`, `build_impact_bento_slide`, `build_reflection_guardrail_slide`, `build_roadmap_slide`, `build_chart_insight_slide`, `build_dual_chart_slide`, `build_kpi_chart_dashboard_slide`, `build_media_showcase_slide`, `build_timeline_swimlane_slide`, `build_comparison_matrix_slide`, `build_flow_diagram_slide`).
> 2. **EVERY slide — INCLUDING P01 Cover — MUST display the top-left brand logo.** Light slides use `add_brand_logo(s, dark=False)` (`assets/lockup-idrl.png`); dark `#203663` slides (Cover, Dividers, Closing) use `add_brand_logo(s, dark=True)` (`assets/lockup-idrl-reverse.png`). The built-in builders do this automatically and fail loudly if the PNG is missing.
> 3. **NEVER produce microscopic text (`1 px` in kit `size` = `0.75 pt` in PowerPoint!).** Use the `TYPE` constants from `idrl_slide_kit.py` (or pass `size_pt=` in PowerPoint points directly):
>    - Title: `TYPE["title"]` (`36px = 27pt`) | Subtitle: `TYPE["subtitle"]` (`18.5px = 13.9pt`)
>    - Card Heading: `TYPE["card_title"]` (`17.5px = 13.1pt`) | Body / Bullets: **`TYPE["body"]` (`16px = 12pt`)**
>    - Dense Table / Compact Card: **`TYPE["compact"]` (`14.5px = 10.9pt`)** | Footer: `TYPE["footer"]` (`14px = 10.5pt`)
>    - **Rule for tight space**: If text overflows at `≥ 14.5px` (`10.9pt`), **CUT words and move detail to `speakerNotes`** — NEVER shrink body text below `14px` (`10.5pt`)! `text()` enforces a `14px` floor automatically and `audit_deck.py` FAILS decks with `< 10.0pt` runs or `< 10.5pt` median body text.
> 4. **USE NATIVE CHARTS WHENEVER DATA EXISTS — NEVER default to plain text-card walls when ≥3 comparable metrics appear!** Pick from the 8 native editable PowerPoint charts (`bar`/`hbar` with `highlight_index`, `stacked`/`stacked_100`, `line`, `combo` dual-axis, `donut` with center KPI, `radar`, `scatter`/`bubble`, `area`, `waterfall`) and wrap them in the 3 Chart-First builders (`build_chart_insight_slide`, `build_dual_chart_slide`, `build_kpi_chart_dashboard_slide`). Respect data caps (≤3 series for line/radar, ≤8 categories for bar, ≤5 slices for donut).
> 5. **APPLY RESTRAINED EXECUTIVE MOTION (`hybrid` default, via `scripts/idrl_motion.py`)**: All 9 declarative builders automatically apply crisp `fade`/`push` transitions and logical progressive entrance beats (`fade`, `wipe`, `float_up` + native chart builds). NEVER animate top-left Logo, section tag, title, subtitle, or footer; NEVER use tacky bounce/spin/swivel presets; keep `≤ 4` click beats per slide (switch globally via `set_motion_mode("hybrid"|"auto"|"click"|"none")`).
> 6. **ALWAYS pass `scripts/audit_deck.py` before handoff** — it enforces `Logos=N/N` (Cover + every slide), `Charts=N` (unsigned `axId` & font size), `Transitions=X/N`, `<p:sld>` child ordering, zero dangling animation `spid`s, `MinFontPt >= 10.0`, and `MedianBodyPt >= 10.5` by default!

## Self-Contained Assets, References & Scripts

- **Brand & offline icon/diagram assets (offline-portable)**: `assets/brand.json` (1-file team re-theming), `assets/tokens.json`, `assets/lockup-idrl.png`, `assets/lockup-idrl-reverse.png`, `assets/symbol-watermark-13pct.png`, `assets/blank-idrl-16x9.pptx`, `assets/icons/` (186 SVGs incl. 24 uniform 2px aerospace/defense/unmanned/C4ISR equipment icons), `assets/logos/` (25 AI/tech SVGs), `assets/icon-pngs/` (211 pre-baked 128px PNG masks for legacy Office 2016/old WPS compatibility), `assets/icons-index.json` (211 total), and `assets/packs/` (`IDRL-离线图标与流程示意图库.pptx` + `IDRL-离线图标速查器.html`)
- **Visual grammar, IDRL VI palette, AI-to-native diagramming & logo rules**: [references/visual-system.md](references/visual-system.md)
- **Narrative arc, collaboration guardrails, leadership tone & timed scripts**: [references/content-and-narrative.md](references/content-and-narrative.md)
- **PowerPoint OOXML traps, native MP4 embedding & safe deck merging**: [references/ooxml-engineering.md](references/ooxml-engineering.md)
- **Offline deployment profile**: [DEPENDENCIES.md](DEPENDENCIES.md) & [requirements.txt](requirements.txt) (100% open-source, cross-platform Windows / Kylin / Ubuntu, zero proprietary runtimes required)
- **Runnable examples**: [examples/sample_engineering_diagrams.py](examples/sample_engineering_diagrams.py) (6-slide v1.6 showcase: 4 engineering diagram builders + 24 new 2px equipment icons), [examples/sample_charts_showcase.py](examples/sample_charts_showcase.py) (8-slide native charts + executive motion showcase), [examples/sample_showcase_deck.py](examples/sample_showcase_deck.py) (6-slide executive showcase), [examples/sample_impact_slide.py](examples/sample_impact_slide.py), [examples/sample-deck-outline.md](examples/sample-deck-outline.md)
- **Executable scripts** (all relative-path & cross-platform):
  - [scripts/idrl_slide_kit.py](scripts/idrl_slide_kit.py), [scripts/idrl_charts.py](scripts/idrl_charts.py) & [scripts/idrl_motion.py](scripts/idrl_motion.py) — **Pure open-source Python VI, Chart & Motion engine** (`python-pptx` + `Pillow`): 13 declarative slide builders (6 core + 3 Chart-First + 4 Engineering Diagrams), 8 native editable PowerPoint chart families (Light/Dark themes), restrained native transitions (`fade`/`push`/`wipe`/`morph` with Office 2016 fallback) & progressive entrance beats (`hybrid`/`auto`/`click`/`none`), native tables, dual SVG + tinted PNG fallback, mandatory `add_brand_logo`, and `14px` readable font floor
  - [scripts/ingest_pptx.py](scripts/ingest_pptx.py) — One-command legacy PPTX unpacker (Markdown outline, JSON manifest, tables, notes, and dimensioned media/videos)
  - [scripts/sync_notes.py](scripts/sync_notes.py) — Bidirectional Markdown speaker script ↔ PPTX `notesSlides` sync, diff, and export CLI (Python stdlib, zero deps)
  - [scripts/search_icons.py](scripts/search_icons.py) — Lightweight Chinese/English fuzzy icon finder CLI (keeps Agent context lean)
  - [scripts/build_offline_pack.py](scripts/build_offline_pack.py) (pure Python) & [scripts/build_offline_pack.mjs](scripts/build_offline_pack.mjs) — Regenerate offline HTML icon picker and PPTX asset library after adding new SVGs
  - [scripts/embed_video.py](scripts/embed_video.py) — Native click-to-play MP4 video embedding CLI (Python stdlib, zero deps)
  - [scripts/merge_slides.py](scripts/merge_slides.py) — Safe atomic overlay merge + renumbering CLI (Python stdlib, zero deps)
  - [scripts/render_deck.py](scripts/render_deck.py), [scripts/render_deck.mjs](scripts/render_deck.mjs), [scripts/make_contact_sheet.py](scripts/make_contact_sheet.py) & [scripts/export_pdf.py](scripts/export_pdf.py) — 2× PNG rendering, labeled Contact Sheet visual audit, and raster review PDF export (`reportlab` → `Pillow` auto-fallback)
  - [scripts/audit_deck.py](scripts/audit_deck.py) — OOXML, broken-link, font, video, placeholder & stale-term auditor (Python stdlib, zero deps)
  - [scripts/extract_video_poster.py](scripts/extract_video_poster.py) (`ffmpeg` → Windows WPF fallback) & [scripts/count_spoken_chars.py](scripts/count_spoken_chars.py) (zero deps)

## Workflow

Execute these phases in order. Satisfy each phase's completion criterion before advancing.

### Phase 1: Fact, Asset & Scope Grounding

1. Inspect real primary sources (local repositories, `git log` / `git tag` telemetry, docs, or explicit user inputs). When restyling or merging existing colleague `.pptx` decks, run [scripts/ingest_pptx.py](scripts/ingest_pptx.py) first to extract structured outlines, tables, notes, and dimensioned media/videos automatically.
2. Separate verified facts from unavailable data. Report inaccessible repositories or missing measurements transparently and mark pending areas as clean editable placeholders.
3. Preserve the user's untouched source PPTX as a `.build` backup before any edit, and record its baseline placeholder count (`audit_deck.py`) so user-owned placeholders stay intact.
4. When a task involves major structural restructuring, integrating a new external deck, or choosing between competing visual approaches, present a brief plan and confirm scope with the user first.

**Completion criterion**: Every version tag, commit/test count, hardware unit, and deployment status traces to a verified source or explicit placeholder; source backup exists if editing an existing PPTX.

### Phase 2: Narrative & Structural Blueprint

Read [references/content-and-narrative.md](references/content-and-narrative.md) (and [examples/sample-deck-outline.md](examples/sample-deck-outline.md) for a fresh deck).

1. Structure comprehensive reports around the 7-act executive arc:
   `Context & Architecture → Foundations & Proof → Dual-Track Matrix → Track 01 (Ops & R&D Paradigm) → Track 02 (Core Research) → Quantified Impact Ledger → 3-Slide Grounded Closing`.
2. Reserve slide canvas for crisp, scannable conclusions (*breathing room*); place extended context, anecdotes, and transitions in `speakerNotes` and the companion script.
3. **Chinese Closing Etiquette**: NEVER write 「谢谢聆听 / 感谢聆听」 on the final slide or in speaker notes (敬谦错位). Pick an occasion-matched closing line from [references/content-and-narrative.md](references/content-and-narrative.md) (e.g., 领导汇报用 `汇报完毕 · 敬请各位领导批评指正！`, 专家评审用 `敬请各位专家批评指正！`, 技术交流用 `感谢倾听 · 欢迎交流探讨！`).

**Completion criterion**: Every slide has a defined role, archetype, media slot, and verified key takeaway, with consistent terminology across the whole outline.

### Phase 3: Native VI Authoring & Diagramming

Read [references/visual-system.md](references/visual-system.md).

1. Build slides using [scripts/idrl_slide_kit.py](scripts/idrl_slide_kit.py) (preferring its 9 declarative slide builders, `TYPE` readable type scale, `add_brand_logo()`, native `add_vi_table()`, the 8 native editable chart builders in [scripts/idrl_charts.py](scripts/idrl_charts.py), and [scripts/search_icons.py](scripts/search_icons.py) for icon lookup), keeping `Microsoft YaHei` across all text, tables, and charts on the `1280×720` grid. Resolve any `[FONT FLOOR]` or `[OVERFLOW WARN]` preflight alerts by tightening copy into `speakerNotes` rather than shrinking font sizes.
2. Author architecture diagrams, timelines, comparison tables, and KPI cards as **native editable PowerPoint shapes, SVG icons, and tables**. When exploring a complex conceptual visual with an AI image generator first, specify 2K aspect-matched dimensions and convert final diagrams into native editable PPT shapes when editability is required.
3. Keep user-curated screenshots and placeholder slots untouched unless explicitly instructed to replace them. Keep visible slides free of raw GitHub/GitLab URLs.

**Completion criterion**: All new or redesigned slides render on the unified IDRL grid with native editable shapes, consistent `SECTION / NN` headers, `NN / TOTAL` footers, and synchronized `speakerNotes`.

### Phase 4: Media Embedding & Safe Assembly

Read [references/ooxml-engineering.md](references/ooxml-engineering.md).

1. Decode real MP4 poster frames with [scripts/extract_video_poster.py](scripts/extract_video_poster.py) (`ffmpeg` on Linux/Windows, automatic WPF fallback on Windows).
2. When updating an existing deck, merge newly authored overlay slides atomically via [scripts/merge_slides.py](scripts/merge_slides.py) so untouched slides, existing videos, and notes survive intact.
3. Attach click-to-play MP4 videos onto poster `<p:pic>` elements using [scripts/embed_video.py](scripts/embed_video.py).

**Completion criterion**: Target PPTX builds cleanly in place (or to output path) with every intended slide, note, and embedded video preserved.

### Phase 5: Programmatic & Visual Gate

1. Run [scripts/audit_deck.py](scripts/audit_deck.py) with `--expected-slides`, `--expected-videos`, `--require-font "Microsoft YaHei"`, `--expect-placeholders` (when preserving placeholders), and `--forbid` for any retired terms. Keep the default brand-logo gate (`Logos=N/N` including Cover) and readability gates (`--min-font-pt 10.0 --min-median-body-pt 10.5`) enabled.
2. Render 2× PNG previews and export a font-independent raster review PDF via [scripts/render_deck.py](scripts/render_deck.py) (open-source LibreOffice + Poppler) or [scripts/render_deck.mjs](scripts/render_deck.mjs) (`--pdf`, auto-falls back to `render_deck.py` if `@oai/artifact-tool` is absent). Remove superseded older review PDFs.
3. Generate a whole-deck thumbnail grid via [scripts/make_contact_sheet.py](scripts/make_contact_sheet.py) (or `render_deck.py --contact-sheet`) for rapid rhythm inspection, and visually inspect the full-res rendered PNG of **every** created or modified slide via image reading. Fix any clipping, overlap, or awkward wrap before finalizing.

**Completion criterion**: `audit_deck.py` exits `0` (`BadXML=0`, `Logos=N/N`, `MinFontPt>=10.0`, `MedianBodyPt>=10.5`, `BrokenLinks=0`, `LnSpcRisk=0`, `Issues=0`, all videos complete), and visual inspection confirms clean alignment, crisp logos, and zero clipping on every touched slide.

### Phase 6: Synchronized Deliverables & Timed Scripts

1. Sync the companion Markdown outline, full speaker script, and PPT internal `speakerNotes` using [scripts/sync_notes.py](scripts/sync_notes.py) (`--push` / `--diff`) so slide numbers, titles, metrics, and video cues stay 100% aligned.
2. When compressing talk duration (e.g., 25 min) without altering the PPTX, write a 1-to-1 mapped timed script with `★ 详讲 / ⏩ 快翻 / 🎬 边播边讲` cues, cumulative time anchors, and verify exact spoken length with [scripts/count_spoken_chars.py](scripts/count_spoken_chars.py) (~190 chars/min for Chinese).

**Completion criterion**: PPTX, raster review PDF, outline, internal notes, and timed script(s) agree on every figure and page number; spoken character count matches target minutes.

### Phase 7: Optional Delivery & Handoff

1. When delivering files via DingTalk (`dws`), load `dingtalk-chat` / `dingtalk-contact`, run `--dry-run` first, present target + file summary for explicit user confirmation, execute with `--yes`, and verify actual delivery status via `chat +messages-query-send-status`.
2. Return clickable `file://` links to the finalized PPTX, review PDF, key preview PNGs, and scripts.
