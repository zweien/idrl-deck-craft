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

## Self-Contained Assets, References & Scripts

- **Brand & offline icon/diagram assets (offline-portable)**: `assets/brand.json` (1-file team re-theming), `assets/tokens.json`, `assets/lockup-idrl.png`, `assets/lockup-idrl-reverse.png`, `assets/symbol-watermark-13pct.png`, `assets/blank-idrl-16x9.pptx`, `assets/icons/` (162 SVGs), `assets/logos/` (25 AI/tech SVGs), `assets/icon-pngs/` (187 pre-baked 128px PNG masks for legacy Office 2016/old WPS compatibility), `assets/icons-index.json` (187 total), and `assets/packs/` (`IDRL-离线图标与流程示意图库.pptx` + `IDRL-离线图标速查器.html`)
- **Visual grammar, IDRL VI palette, AI-to-native diagramming & logo rules**: [references/visual-system.md](references/visual-system.md)
- **Narrative arc, collaboration guardrails, leadership tone & timed scripts**: [references/content-and-narrative.md](references/content-and-narrative.md)
- **PowerPoint OOXML traps, native MP4 embedding & safe deck merging**: [references/ooxml-engineering.md](references/ooxml-engineering.md)
- **Offline deployment profile**: [DEPENDENCIES.md](DEPENDENCIES.md) & [requirements.txt](requirements.txt) (100% open-source, cross-platform Windows / Kylin / Ubuntu, zero proprietary runtimes required)
- **Runnable examples**: [examples/sample_showcase_deck.py](examples/sample_showcase_deck.py) (6-slide full v1.2 showcase: declarative builders + native charts + native tables), [examples/sample_impact_slide.py](examples/sample_impact_slide.py), [examples/sample-deck-outline.md](examples/sample-deck-outline.md)
- **Executable scripts** (all relative-path & cross-platform):
  - [scripts/idrl_slide_kit.py](scripts/idrl_slide_kit.py) — **Pure open-source Python VI engine** (`python-pptx` + `Pillow`): 6 declarative slide builders, native editable tables & charts, dual SVG + tinted PNG fallback, and preflight overflow warnings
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

**Completion criterion**: Every slide has a defined role, archetype, media slot, and verified key takeaway, with consistent terminology across the whole outline.

### Phase 3: Native VI Authoring & Diagramming

Read [references/visual-system.md](references/visual-system.md).

1. Build slides using [scripts/idrl_slide_kit.py](scripts/idrl_slide_kit.py) (preferring its declarative slide builders, native `add_vi_table()` / `add_vi_bar_chart()` / `add_vi_line_chart()`, and [scripts/search_icons.py](scripts/search_icons.py) for icon lookup), keeping `Microsoft YaHei` across all text, tables, and charts on the `1280×720` grid. Resolve any `[OVERFLOW WARN]` preflight alerts before rendering.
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

1. Run [scripts/audit_deck.py](scripts/audit_deck.py) with `--expected-slides`, `--expected-videos`, `--require-font "Microsoft YaHei"`, `--expect-placeholders` (when preserving placeholders), and `--forbid` for any retired terms.
2. Render 2× PNG previews and export a font-independent raster review PDF via [scripts/render_deck.py](scripts/render_deck.py) (open-source LibreOffice + Poppler) or [scripts/render_deck.mjs](scripts/render_deck.mjs) (`--pdf`, auto-falls back to `render_deck.py` if `@oai/artifact-tool` is absent). Remove superseded older review PDFs.
3. Generate a whole-deck thumbnail grid via [scripts/make_contact_sheet.py](scripts/make_contact_sheet.py) (or `render_deck.py --contact-sheet`) for rapid rhythm inspection, and visually inspect the full-res rendered PNG of **every** created or modified slide via image reading. Fix any clipping, overlap, or awkward wrap before finalizing.

**Completion criterion**: `audit_deck.py` exits `0` (`BadXML=0`, `BrokenLinks=0`, `LnSpcRisk=0`, `Issues=0`, all videos complete), and visual inspection confirms clean alignment and zero clipping on every touched slide.

### Phase 6: Synchronized Deliverables & Timed Scripts

1. Sync the companion Markdown outline, full speaker script, and PPT internal `speakerNotes` using [scripts/sync_notes.py](scripts/sync_notes.py) (`--push` / `--diff`) so slide numbers, titles, metrics, and video cues stay 100% aligned.
2. When compressing talk duration (e.g., 25 min) without altering the PPTX, write a 1-to-1 mapped timed script with `★ 详讲 / ⏩ 快翻 / 🎬 边播边讲` cues, cumulative time anchors, and verify exact spoken length with [scripts/count_spoken_chars.py](scripts/count_spoken_chars.py) (~190 chars/min for Chinese).

**Completion criterion**: PPTX, raster review PDF, outline, internal notes, and timed script(s) agree on every figure and page number; spoken character count matches target minutes.

### Phase 7: Optional Delivery & Handoff

1. When delivering files via DingTalk (`dws`), load `dingtalk-chat` / `dingtalk-contact`, run `--dry-run` first, present target + file summary for explicit user confirmation, execute with `--yes`, and verify actual delivery status via `chat +messages-query-send-status`.
2. Return clickable `file://` links to the finalized PPTX, review PDF, key preview PNGs, and scripts.
