# Visual System, Diagramming & Slide Archetypes (IDRL VI)

Live brand tokens live inside this skill at `assets/tokens.json` (synced from `idrl-vi` v0.2.1). To adapt this skill for another team, swap `assets/tokens.json` and the two lockup PNGs (`assets/lockup-idrl.png`, `assets/lockup-idrl-reverse.png`) while keeping the layout grammar unchanged.

## 1. Color Tokens

| Role | Hex | Usage |
| :--- | :--- | :--- |
| Brand Navy | `#203663` | Dark slides (cover, dividers, closing), hero dark cards, table headers, primary headings |
| Brand Blue | `#236db9` | Primary accent bars, active step cards, primary badges, callout highlights |
| Brand Cyan | `#56c0e5` | Dark-background accents, icons on dark cards, secondary highlights (pair with dark backgrounds) |
| Navy on Dark | `#8fb8dc` | Reverse logo navy segments on dark backgrounds |
| Light Background | `#f5f8fc` | Subtle card fills (`pale`), alternating table rows |
| Surface White | `#ffffff` | Slide canvas on content pages, inner sub-cards |
| Ink / Body | `#182a43` | Slide titles, primary body text |
| Muted Text | `#52637a` | Subtitles, secondary descriptions, footers, captions |
| Border / Rule | `#dce4ef` | Header divider lines, card outlines |
| Dark Card / Rule | `#2a4475` / `#405780` | Elevated sub-cards and borders on `#203663` dark panels |
| Semantic Status | Success `#16734a` (`#e4f2eb`), Warning `#8a5200` (`#f6eee2`), Danger `#b5343b` (`#f8e8e9`) | Status pills, guardrail tiers (L1/L2/L3), verification badges |

**Brand identity rules**: Light backgrounds use colored lockup (`assets/lockup-idrl.png`); dark `#203663` backgrounds use reverse lockup (`assets/lockup-idrl-reverse.png`). Keep original logo proportions and use the exact official team name (`IDRL · 智能设计与鲁棒学习`).

## 2. Typography & Breathing Room (Conference-Room Readable v1.3)

- **Font**: `Microsoft YaHei` (`微软雅黑`) across all text, tables, and charts for zero-install Windows/Office fidelity.
- **Canvas**: 16:9 (`1280 × 720` px = `13.333 × 7.5` in). **CRITICAL UNIT RULE**: `1 px` in `idrl_slide_kit.py` `size=` equals **`0.75 pt`** in PowerPoint (`Pt(size * 0.75)`). Never pass small raw numbers like `11` or `12` thinking they are `11–12pt` — they shrink to `8.25–9pt`! Always use `TYPE["..."]` or pass `size_pt=` directly.
- **Safe Margins**: Left/Right `64px` (`x = 64..1216`, usable width `1152px`); Top chrome `y = 26..186`; Content zone `y = 192..634` (`442px`); Takeaway line `y = 640`; Page footer `y = 678`.
- **Mandatory Dual-Unit Type Scale (`TYPE` in `scripts/idrl_slide_kit.py`)**:

| Role | `TYPE` Key | Kit `size` (px) | PowerPoint Actual `pt` | Notes |
| :--- | :--- | :---: | :---: | :--- |
| Cover / Divider Title | `TYPE["cover_title"]` | `46 px` | **`34.5 pt`** | Bold, `#ffffff` on `#203663` |
| Slide Title | `TYPE["title"]` | `36 px` | **`27.0 pt`** | Bold, `#182a43` (light) / `#ffffff` (dark) |
| Subtitle (1-line conclusion) | `TYPE["subtitle"]` | `18.5–19 px` | **`13.9–14.25 pt`** | Regular, `#52637a` / `#c7d6ea` |
| Top-Right Section Tag | `TYPE["section"]` | `16 px` | **`12.0 pt`** | Bold, right-aligned (`SECTION / NN`) |
| Hero KPI Metric | `TYPE["kpi"]` | `22.5–28 px` | **`16.9–21.0 pt`** | Bold, `auto_fit=True` |
| Card Heading | `TYPE["card_title"]` | `17.5–19 px` | **`13.1–14.25 pt`** | Bold |
| **Body / Bullets (Default)** | `TYPE["body"]` | **`16 px`** | **`12.0 pt`** | Comfortable reading in meeting rooms |
| **Compact Card / Table Cells** | `TYPE["compact"]` | **`14.5–15 px`** | **`10.9–11.25 pt`** | Minimum for dense tables & 4-row cards |
| Badges / Pills / Chart Ticks | `TYPE["badge"]` | `13.5–14 px` | **`10.1–10.5 pt`** | Never below `10.0 pt`! |
| Takeaway Line (`foot`) | `TYPE["takeaway"]` | `15.5 px` | **`11.6 pt`** | Bottom synthesis line |
| Footer / Page Stamp (`NN / T`) | `TYPE["footer"]` | `14 px` | **`10.5 pt`** | Bottom metadata |

- **Anti-Tiny-Text Rule**: `idrl_slide_kit.text()` floors normal text at `14.0px` (`10.5pt`) automatically and `audit_deck.py` fails decks with `< 10.0pt` runs or `< 10.5pt` median body font. When content feels tight, **cut words to ≤2 crisp lines per bullet and move details into `speakerNotes`** — NEVER shrink text!

## 3. Consistent Slide Chrome & Mandatory Brand Logo

Implemented directly in `scripts/idrl_slide_kit.py` (`style_slide`, `divider_slide`, `add_brand_logo`):
- **Top-left Brand Logo (MANDATORY on Cover P01 AND every slide!)**: `x=64, y=26, w=152, h=46`, tagged as `IDRL_BRAND_LOGO`. Light slides MUST call `add_brand_logo(s, dark=False)` (`assets/lockup-idrl.png`); dark `#203663` slides MUST call `add_brand_logo(s, dark=True)` (`assets/lockup-idrl-reverse.png`). Never omit on custom slides — `audit_deck.py` fails if any slide lacks a header logo.
- Top-right section tag: `x=860, y=44, w=356, h=28` (`OPENING`, `CONTEXT`, `ARCHITECTURE`, `FOUNDATION`, `OVERVIEW`, `MANAGEMENT`, `PARADIGM`, `RESEARCH`, `IMPACT`, `REFLECTION`, `OUTLOOK`, `CLOSING`)
- Horizontal rule: `x=64, y=90, w=1152, h=1`
- Title: `x=64, y=102, w=1152, h=50` | Subtitle: `x=64, y=154, w=1152, h=30`
- Bottom takeaway: `x=64, y=640, w=1152, h=26` | Footer: `y=678`, page stamp `NN / TOTAL` at `x=1120, w=96`

**Minimal Copy-Paste Skeleton for Any Custom Slide (Never Drop Logo or Shrink Fonts)**:
```python
from idrl_slide_kit import C, TYPE, open_blank_deck, add_blank_slide, style_slide, panel, text, foot, save_deck
prs = open_blank_deck()
s = add_blank_slide(prs)
style_slide(s, slide_num=2, total=10, section="CONTEXT", title="标题结论一句话", sub="副标题补充关键量化事实")
panel(s, 64, 198, 1152, 428, C["pale"], C["rule"], 12)
text(s, "卡片标题", 90, 220, 1100, 30, size=TYPE["card_title"], color=C["navy"], bold=True)
text(s, "• 第一条精炼要点（不超过两行）\n• 第二条精炼要点（详细论证放入 speakerNotes）", 90, 260, 1100, 340, size=TYPE["body"], color=C["ink"])
foot(s, "核心结论：字号清晰、留白充足、每页自动携带品牌 Logo。")
save_deck(prs, "out.pptx")
```

## 4. Proven Slide Archetypes (13 Declarative Builders in `idrl_slide_kit.py`)

**Engineering & Research Diagram Builders (v1.6 — Zero Manual Coordinate Math)**:
- **`build_media_showcase_slide()`**: Left 3 method/architecture tiers + Right dark `#203663` exact `16:9` media stage (`594×334px`, auto-compatible with `embed_video.py` click-to-play MP4).
- **`build_timeline_swimlane_slide()`**: Multi-project native Gantt swimlane with period grid (`periods`), multi-color phase bars (`segments`), cyan diamond milestones, and bottom legend.
- **`build_comparison_matrix_slide()`**: Technical option / architecture selection matrix (`3–5` options × `4–6` criteria) with green `✓` / amber `▲` / red `✕` semantic badges, elevated recommended column, and bottom dark verdict bar.
- **`build_flow_diagram_slide()`**: Multi-stage (`3–5`) native editable node-and-arrow engineering pipeline (1–3 stacked icon nodes per stage, dark core stage option, native right-arrow chevrons, and optional dashed closed-loop feedback bar).

**Chart-First Executive Builders (Prefer whenever ≥3 metrics/trends/benchmarks exist)**:
- **`build_chart_insight_slide()`**: Left 62% framed native chart (any of the 8 types, Light or Dark) + Right 38% dark hero KPI conclusion + 2–3 insight cards.
- **`build_dual_chart_slide()`**: Side-by-side dual native charts (independently Light/Dark) with bottom analytical caption bars.
- **`build_kpi_chart_dashboard_slide()`**: Top 4 KPI cards + Bottom Left main chart (61%) + Right secondary dark/light chart (39%).

**Data-to-Chart Selection Matrix (Mandatory — Never Turn Numeric Comparisons Into Plain Text Cards)**:

| Data Pattern | Native Chart (`spec["type"]`) | Best For | Density Cap |
| :--- | :--- | :--- | :--- |
| Ranking / spotlight top item | `bar` / `hbar` (`highlight_index`) | Project commits, error comparison, Top-N counts | ≤ 8 bars |
| Composition / share shift | `stacked` / `stacked_100` | Budget mix, AI vs human code share, compute split | ≤ 4 stacks × 6 cats |
| Scale + rate / dual metric | `combo` (dual-axis bar + line) | Releases vs defect drop, tools vs cycle compression | ≤ 8 periods, ≤ 3 series |
| Single KPI / proportion | `donut` (`center_metric`) | `97.6%` accuracy, pass rate, source breakdown | ≤ 5 slices |
| Multi-dimensional benchmark | `radar` (filled translucent) | LLM comparison (`DeepSeek/GLM/Qwen`), multi-metric eval | 5–6 axes, ≤ 3 series |
| Trade-off / ROI quadrant | `scatter` / `bubble` | Pareto frontier (accuracy vs latency), ROI portfolio | ≤ 4 groups |
| Cumulative growth trend | `area` / `stacked_area` | Cumulative skills/algorithms, saved hours curve | ≤ 3 series |
| Step-by-step bridge reduction | `waterfall` (Office 2016–365 safe) | Cycle compression (`120天 → 6天`), cost/time breakdown | ≤ 7 steps |

**Structural & Narrative Builders**:

1. **Dark Cover / Section Divider (`dividerSlide`)**: `#203663` background, oversized numeral (`01`, `02`), pre-baked 13% alpha watermark (`assets/symbol-watermark-13pct.png`), and bottom 2-card "Old Approach → New Paradigm" contrast bar.
2. **4-Layer Native Architecture Stack**: Horizontal progression (`1.0 → 2.0 → 3.0`) over 4 stacked full-width containers with centered pill headers, 24×24 outline SVG icon tiles, vertical arrows, and `#203663` emphasis on the core orchestration tier.
3. **Dual-Pillar Overview Matrix**: Symmetric 2-column split (`w=564` each) — Left light panel (Track 01) vs Right dark `#203663` panel (Track 02), 4 icon rows + 1 bottom capability bar per column.
4. **Stack + Hardware Inventory + Screenshot Split**: Left model/module stack with logos; right top compact hardware card (e.g., actual compute units); right bottom framed screenshot or dashed placeholder slot (`screenshotSlot`).
5. **Engineering Telemetry Dashboard**: Top 5 KPI cards over a 2-column lower zone (left multi-project swimlane timeline + right monthly bar pulse and dark quality-benchmark card).
6. **Research System + Playable Video Hero**: Left 3-tier stacked cards (Architecture / Human Gate / Core Engine); right dark `#203663` showcase card with cyan play pill, real decoded 16:9 video poster frame, and 1-line demo caption.
7. **Quantified Impact Bento (`examples/sample-impact-slide.mjs`)**: Top 4 hero KPI cards (`kpiCard`, 3 light + 1 dark highlight) over bottom-left 5-row Before/After table and bottom-right dark research highlights card.
8. **Content Placeholder Slide**: Left 3 numbered `【待补充】` cards (`痛点 → 方法 → 成效`) + right dashed `16:9` `screenshotSlot`.
9. **3-Slide Grounded Closing**:
   - *Reflection*: Left 2×2 bottleneck cards (Pain + Concrete Fix) + right dark Guardrail card (Human/Program split + L1/L2/L3).
   - *Next Priorities*: Left 4-row operational table + right dark 4-card research deepening stack.
   - *Roadmap (Dark `#203663` bg)*: 3 horizon cards (1–2m / 3–6m / 6–12m, middle highlighted in `#236db9`), 3 icon-anchored commitments, warm closing line.

## 5. Restrained Executive Motion & Transitions (`scripts/idrl_motion.py`)

- **Default Pacing (`DEFAULT_MOTION_MODE = "hybrid"`)**:
  - `hybrid`: Standard/cover/dashboard/closing slides unfold via subtle auto micro-stagger (`0.11–0.16s` per beat, total `≤ 0.9s`, zero extra mouse clicks); complex analytical pages (4-layer architecture, Chart-Insight, Dual-Chart, Waterfall, Dual-Matrix, Reflection/Guardrails) advance cleanly across **2–3 logical click beats** so presenters reveal conclusions right on cue.
  - Switch globally via `set_motion_mode("hybrid" | "auto" | "click" | "none")` or per slide via `motion=...`.
- **Allowed Transitions**: `fade` (450ms, default content), `push` (550ms left, section dividers), `wipe`, and `morph` (wrapped in `<mc:AlternateContent>` with `<mc:Fallback><p:fade/></mc:Fallback>` so Office 2016 / old WPS never error; tag matched objects with `set_morph_tag(shape, "hero")`).
- **Allowed Entrances**: `fade`, `wipe` (up/left), `float_up` (fade + 2.5% upward glide), plus native chart build hints (`category` for bars/waterfalls, `series` for combo/line/radar).
- **Non-Negotiable Restraint**: NEVER animate top-left Logo, section tag, rule, title, subtitle, or footer; NEVER use bounce/swivel/spin/pinwheel presets; keep `≤ 5` click beats per slide; always keep `<p:transition>` before `<p:timing>` and merge cleanly with `<p:video>`.

## 6. AI Concept Diagrams vs Native Editable Shapes

- **Direct native-editable default**: Author architecture stacks, flowcharts, comparison tables, and KPI dashboards directly with PowerPoint native shapes and vector SVG icons via `idrl-slide-kit.mjs` so text stays crisp at any zoom and remains editable in PowerPoint.
- **When using AI image generation (`image-generator` / Nano Banana)**:
  - Use it for organic conceptual illustrations or initial visual exploration when requested.
  - Request **2K resolution** and explicitly match the target container aspect ratio (e.g., `21:9` or `16:9` widescreen to fill the slide cleanly without awkward letterbox margins), matching the `#203663` / `#236db9` / `#56c0e5` IDRL palette.
  - **Converting an AI diagram to native editable PPT**: Decompose the raster layout into structural tiers/cards on the `1280×720` grid, rebuild every box, arrow, badge, and label with `panel()` / `badge()` / `iconTile()` / `text()`, and visually compare the rendered PNG against the original concept to preserve hierarchy while making 100% of text editable.

## 6. Offline Icon Library, Equipment Silhouettes & Third-Party Logos

- **Bundled offline vector catalog (`assets/icons-index.json`, 211 SVGs across 9 categories)**:
  - **空天与无人装备 (`aerospace`, 30)**: `jet-fighter`, `stealth-bomber`, `bomber`, `light-fighter`, `air-force`, `drone`, `quadcopter`, `helicopter`, `plane`, `missile`, `missile-launcher`, `missile-pod`, `missile-swarm`, `submarine-missile`, `torpedo`, `rocket`, `satellite`, `satellite-dish`, `orbital`, `orbital-rays`, + **10 new uniform 2px tech-line**: `hypersonic-vehicle`, `flying-wing-uav`, `awacs-aircraft`, `transport-aircraft`, `space-station`, `lunar-lander`, `constellation-net`, `reentry-capsule`, `wind-tunnel`, `jet-engine`.
  - **海陆装备与感知指挥 (`defense`, 34)**: `carrier`, `battleship`, `warship`, `ship`, `submarine`, `mini-submarine`, `tank`, `battle-tank`, `turret`, `laser-turret`, `cannon`, `artillery-shell`, `battle-mech`, `robot`, `radar-sweep`, `radar-dish`, `radar`, `antenna`, `crosshair`, `target`, + **14 new uniform 2px tech-line**: `armored-vehicle`, `mlrs-truck`, `sam-battery`, `uav-swarm`, `usv-boat`, `uuv-glider`, `ugv-rover`, `command-center`, `ew-jammer`, `sonar-array`, `eo-pod`, `phased-array`, `mobile-radar`, `anti-drone`.
  - **前沿 AI、算力与智能硬件 (`tech-ai`, 20)**: `ml-model`, `quantum-circuit`, `neural-topology`, `cluster-star`, `ring-sync`, `decision-tree`, `circuit-board`, `microchip`, `memory-stick`, `hard-drive`, `edge-cluster`, `edge-node`, `supercomputer`, `iot-platform`, `ar-view`, `ar-spatial`, `vision-sense`, `biometric`, `binary-code`, `api-gateway`.
  - **物理场、数学与三维几何 (`tech-physics`, 20)**: `atom-quantum`, `orbit-mech`, `wave-sine`, `wave-pulse`, `waveform`, `aerodynamics`, `thermal-heat`, `temperature`, `fluid-waves`, `electromagnet`, `optics-prism`, `telescope`, `cad-sphere`, `axis-3d`, `rotate-3d`, `bezier-curve`, `math-fn`, `math-integral`, `matrix-fem`, `sigma-uq`.
  - **通信导航、能源与工程测试 (`tech-infra`, 20)**: `signal-5g`, `broadcast`, `radio-tower`, `wifi-mesh`, `gps-nav`, `guidance-nav`, `locate-fixed`, `global-net`, `chart-radar`, `chart-scatter`, `chart-area`, `dashboard-ops`, `solar-wing`, `battery-power`, `nuclear-env`, `genetic-dna`, `webhook-event`, `bug-repair`, `test-suite`, `microservices`.
  - **架构协议、科研仿真与管理办公 (`architecture` 24 / `research` 18 / `office` 20)**: uniform 2px Lucide outline SVGs (`bot`, `brain-circuit`, `cpu`, `database`, `plug`, `shield-check`, `lock`, `qr-code`, `atom`, `waypoints`, `receipt`, `wallet`, etc.).
  - **大模型与工程生态 Logo (`logos`, 25)**: `deepseek`, `zhipu`, `qwen`, `newapi`, `opencode`, `hermes`, `pi`, `github`, `gitlab`, `docker`, `python`, `linux`, `ubuntu`, `nvidia`, `pytorch`, `postgresql`, `sqlite`, `redis`, `fastapi`, `vue`, `react`, `tauri`, `wechat`, `kubernetes`, `ollama`.
- **Programmatic usage**: Call `loadIcon('<id>', C.navy | C.blue | C.cyan)` or `loadLogo('<id>', C.navy)` from `scripts/idrl-slide-kit.mjs`, and place inside `iconTile()` (`26–36px`, `radius 6–8px`).
- **Human offline packs (`assets/packs/`)**:
  - `IDRL-离线图标与流程示意图库.pptx` (14 slides): 7 icon/logo sticker sheets (right-click SVG → "Convert to Shape" in PowerPoint to recolor) + 6 native editable process/architecture/guardrail/topology diagram sheets.
  - `IDRL-离线图标速查器.html` (~191 KB single file): zero-network Chinese search across all 187 SVGs, 6 IDRL color swatches, SVG copy/download, and 512×512 transparent PNG export.
  - Adding new SVGs: drop into `assets/icons/` or `assets/logos/`, register in `assets/icons-index.json`, and run `node scripts/build_offline_pack.mjs` to rebuild both packs.
- **Adding new third-party logos**: Prefer official clean SVG or transparent PNG assets (`@lobehub/icons`, Simple Icons); normalize `width="1em"` to explicit `width="64" height="64"` and place inside uniform neutral tiles using `fit: 'contain'`.
