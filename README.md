# idrl-deck-craft

面向科研团队与技术汇报的 **原生可编辑 PPTX 制作与审校 Agent Skill**（IDRL VI 规范 · 100% 离线可用 · 零私有运行时依赖 · 兼容 Windows / 银河麒麟 / Ubuntu Linux）。

可直接安装至 `~/.agents/skills/idrl-deck-craft`，或接入 [airgap-skill-marketplace](https://github.com/zweien/airgap-skill-marketplace) 同步至物理隔离科研内网，在 **Antigravity / DeepSeek Harness (DSH) / ZCode / OpenCode / Claude Code / Codex** 等 Agent 中开箱复用。

---

## 核心能力

- **全流程 7 阶段方法论**（`SKILL.md`）：事实核验摸底 → 7 幕面向领导的叙事骨架 → 原生 VI 绘制 → 视频嵌入与无损增量合并 → 程序+视觉双门禁验收 → 讲稿与备注同步 → 可选交付。
- **纯开源跨平台绘图、原生图表与克制动效引擎（v1.5 完整版）**（`scripts/idrl_slide_kit.py` + `scripts/idrl_charts.py` + `scripts/idrl_motion.py`）：基于 `python-pptx` + `Pillow`，内置**会议室高可读语义字号体系（`TYPE`）与 `14px (10.5pt)` 最小字号硬兜底**、**全页强制品牌 Logo 助手（`add_brand_logo`）**、**8 类 100% 原生可编辑 PowerPoint 图表**（浅底与深蓝双主题）、**克制汇报级原生动效系统**（`fade`/`push`/`wipe`/`morph` 含老版 Office 自动降级 + `hybrid`/`auto`/`click`/`none` 四档节奏 + 原生图表分步演绎，与点击播放 MP4 视频 100% 共存）、**9 类声明式页型**，以及 **187 枚 SVG + 128px 着色 PNG 双兼容图标**。
- **旧 PPT 一键拆解翻新与备注双向同步**：`ingest_pptx.py` 一键提取任意旧 PPT 的大纲 Markdown、JSON 清单、表格、备注与带分辨率标注的媒体/视频；`sync_notes.py` 以 Markdown 讲稿为唯一权威源，一键双向比对/写回 PPT 演讲者备注；`search_icons.py` 轻量中英文检索离线图标，节省 Agent 上下文；`make_contact_sheet.py` 一键生成全套带页号视觉验收拼图总览板。
- **自动化回归测试与 CI**：内置 `tests/test_skill_suite.py`（`unittest` 零额外依赖）与 `.github/workflows/ci.yml`，每次提交自动验证 6 页全功能示例、OOXML 体检、旧稿拆解、备注同步、增量合并与离线包构建。
- **187 枚离线矢量图标与常用生态 Logo**（`assets/icons/` & `assets/logos/`）：
  - 空天与无人装备（20）：战斗机、隐身轰炸机、无人机、导弹/发射车/蜂群、火箭、卫星星座等；
  - 海陆装备与感知指挥（20）：航母、驱逐舰、潜艇/UUV、坦克、防空/激光炮塔、雷达、瞄准等；
  - 前沿 AI / 算力硬件 / 量子 / AR（20）、物理场 / 数学 / 三维几何（20）、通信导航 / 能源 / 测试（20）；
  - 架构安全（24）、科研仿真（18）、管理办公（20）、大模型与工程生态 Logo（25）。
- **两份开箱即用的离线人工素材包**（`assets/packs/`）：
  - `IDRL-离线图标与流程示意图库.pptx`（14 页）：7 页图标/Logo 贴纸库（PowerPoint 右键「转换为形状」即可自由改色）+ 6 页 10 套全原生可编辑流程/架构/双网隔离/门控红线/多智能体拓扑模板；
  - `IDRL-离线图标速查器.html`（~191 KB 单文件零联网）：浏览器双击打开，支持中英文检索、6 种 IDRL 配色切换、复制 SVG、导出 SVG 与 512×512 透明 PNG。
- **全套可复用 CLI 工具**（`scripts/`）：
  - `audit_deck.py`：零依赖 OOXML 体检（XML 完整性、内部断链、微软雅黑字体一致性、**封面与全页品牌 Logo 存在性硬门禁**、**最小字号 ≥10.0pt 与正文中位字号 ≥10.5pt 可读性门禁**、**原生图表数量与 `<c:axId>` / 字号体检**、**`<p:sld>` 动效标签合法排序 / 悬空 `spid` / 禁用花哨动效 / 单页单击拍数上限体检**、MP4 四项视频契约与 `ZIP_STORED`、单行 `lnSpc` 风险、占位框数量守恒、正文与备注旧词清零）；
  - `embed_video.py` & `extract_video_poster.py`：跨平台抽真实视频封面帧（`ffmpeg` / Windows WPF）与原生可播放 MP4 嵌入；
  - `merge_slides.py`：原子化增量合并既有 PPTX（保护用户既有截图、视频与备注，自动重排全套页码与章节标）；
  - `render_deck.py` / `render_deck.mjs` & `export_pdf.py`：支持 LibreOffice + Poppler（或 `@oai/artifact-tool`）渲染 PNG 预览，以及 `reportlab` / `Pillow` 自动降级导出审阅 PDF；
  - `count_spoken_chars.py`：跨平台讲稿口播字数统计与目标时长偏差校验。

---

## 目录结构

```text
idrl-deck-craft/
├── SKILL.md                          # Agent Skill 主指令（7 阶段流水线与门禁）
├── DEPENDENCIES.md                   # 隔离内网跨平台离线部署指南
├── requirements.txt                  # 纯开源 Python 依赖（python-pptx / Pillow / reportlab）
├── assets/
│   ├── tokens.json                   # IDRL VI 色彩与设计令牌（替换即可适配其他团队）
│   ├── blank-idrl-16x9.pptx          # 19 KB 最小 16:9 空白主题母版
│   ├── lockup-idrl.png               # 浅底正色 Logo
│   ├── lockup-idrl-reverse.png       # 深底反白 Logo
│   ├── symbol-watermark-13pct.png    # 13% 预烘焙透明水印
│   ├── icons-index.json              # 187 枚离线图标与 Logo 中文检索索引
│   ├── icons/                        # 162 枚离线矢量 SVG 图标
│   ├── logos/                        # 25 枚模型与研发工具矢量 SVG Logo
│   └── packs/
│       ├── IDRL-离线图标与流程示意图库.pptx
│       └── IDRL-离线图标速查器.html
├── references/
│   ├── visual-system.md              # IDRL VI 视觉、页型、AI 生图转原生与 Logo 规范
│   ├── content-and-narrative.md      # 7 幕叙事、人机协作边界、活人感语气与定时讲稿
│   └── ooxml-engineering.md          # PowerPoint OOXML 排坑、视频内嵌与双门禁验收
├── scripts/
│   ├── idrl_slide_kit.py             # 纯开源 Python VI 绘制套件（内网推荐）
│   ├── idrl-slide-kit.mjs            # Node VI 绘制套件（可选 @oai/artifact-tool 快速路径）
│   ├── audit_deck.py                 # OOXML / 字体 / 断链 / 视频 / 口径体检 CLI
│   ├── embed_video.py                # 原生 MP4 嵌入 CLI
│   ├── merge_slides.py               # 安全增量合并与页码统一 CLI
│   ├── render_deck.py                # 开源 LibreOffice + Poppler 渲染器
│   ├── render_deck.mjs               # 自动降级渲染入口
│   ├── export_pdf.py                 # 审阅 PDF 导出（reportlab -> Pillow 自动降级）
│   ├── extract_video_poster.py       # 跨平台视频封面帧提取（ffmpeg -> Windows WPF）
│   ├── extract_video_poster.ps1      # Windows 原生 WPF 抽帧脚本
│   ├── count_spoken_chars.py         # 跨平台讲稿字数与时长核算（零依赖）
│   ├── count_spoken_chars.ps1        # PowerShell 版讲稿核算脚本
│   └── build_offline_pack.mjs        # 一键重建离线 PPTX 素材库与 HTML 速查器
└── examples/
    ├── sample_impact_slide.py        # 纯开源 Python 单页可运行示例
    ├── sample-impact-slide.mjs       # Node 单页可运行示例
    └── sample-deck-outline.md        # 脱敏 7 幕汇报骨架参考
```

---

## 快速开始

### 1. 作为 Agent Skill 安装

```bash
git clone https://github.com/zweien/idrl-deck-craft.git ~/.agents/skills/idrl-deck-craft
```

### 2. 安装开源 Python 依赖（内网通过 `pypiserver` 离线安装）

```bash
pip install -r ~/.agents/skills/idrl-deck-craft/requirements.txt
```

更多内网离线组件（LibreOffice、Poppler、FFmpeg、Linux 微软雅黑字体）说明见 [DEPENDENCIES.md](./DEPENDENCIES.md)。

### 3. 运行 6 页全功能验收示例、体检与自动化测试

```bash
# 运行完整回归测试套件
python -m unittest discover -s tests -v

# 生成 6 页全功能验收稿（含声明式页型、原生柱状/折线图与原生表格）
python examples/sample_showcase_deck.py ./showcase.pptx
python scripts/audit_deck.py ./showcase.pptx --expected-slides 6 --require-font "Microsoft YaHei"

# 轻量检索离线图标 / 拆解旧 PPT / 同步演讲者备注
python scripts/search_icons.py --query "导弹 卫星 量子" --limit 6
python scripts/ingest_pptx.py ./old-deck.pptx --out-dir ./ingested
python scripts/sync_notes.py ./showcase.pptx --script ./script.md --diff
```

### 4. 其他团队换肤复用

只需修改 `assets/brand.json`（团队名、默认页脚、Logo 文件名）与 `assets/tokens.json`（品牌色值），即可直接复用整套 187 枚双兼容离线图标、声明式页型引擎与全套验收工具链。

---

## 许可与致谢

- 本仓库脚本、模板与文档采用 **MIT License**（见 [LICENSE](./LICENSE)）。
- 打包的离线矢量图标均来自开源社区，详细来源与各自许可标注于 `assets/icons-index.json`：
  - **Lucide Icons** (ISC) · **Tabler Icons** (MIT) · **IBM Carbon Icons** (Apache-2.0) · **Material Design Icons** (Apache-2.0) · **Simple Icons** (CC0-1.0) · **Game-Icons.net** (CC-BY-3.0, icons by Lorc, Delapouite, Skoll & contributors)。
  - 第三方产品/模型 Logo 归各自版权方所有，仅作技术方案示意用途。
