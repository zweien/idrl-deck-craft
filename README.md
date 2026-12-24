<div align="center">

<img src="assets/lockup-idrl.png" alt="IDRL Deck Craft" width="180" />

<h1>idrl-deck-craft</h1>

<p><strong>AI-Native Agent Skill for Executive, Native-Editable PowerPoint Engineering</strong></p>
<p>让大模型告别“字小如蚁、Logo 丢失、纯字贴图、一打开就报错” —— 纯开源、100% 离线可移植的原生 PPTX 生成与双门禁审校技能</p>

<p>
  <a href="https://github.com/zweien/idrl-deck-craft/actions/workflows/ci.yml"><img src="https://github.com/zweien/idrl-deck-craft/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
  <a href="https://github.com/zweien/idrl-deck-craft/releases"><img src="https://img.shields.io/github/v/release/zweien/idrl-deck-craft?color=236db9&label=release" alt="Release" /></a>
  <img src="https://img.shields.io/badge/python-3.10%2B-203663?logo=python&logoColor=white" alt="Python 3.10+" />
  <img src="https://img.shields.io/badge/offline_icons-211_SVGs_%2B_PNG_masks-56c0e5" alt="211 Offline Icons" />
  <img src="https://img.shields.io/badge/declarative_builders-13_archetypes-16734a" alt="13 Declarative Builders" />
  <img src="https://img.shields.io/badge/native_charts-8_families-236db9" alt="8 Native Charts" />
  <img src="https://img.shields.io/badge/license-MIT-52637a" alt="MIT License" />
</p>

<p>
  <a href="#-实测成稿画廊">✨ 实测画廊</a> •
  <a href="#-为什么-ai-native-需要工程护栏">🧠 AI-Native 护栏</a> •
  <a href="#-30-秒接入你的-agent">🚀 30 秒接入</a> •
  <a href="#-8-类原生可编辑图表--克制动效">📊 图表与动效</a> •
  <a href="#-架构与双门禁流水线">🏗️ 流水线架构</a> •
  <a href="#-一分钟换肤与内网离线部署">🏢 换肤与内网</a>
</p>

<br />

<img src="docs/images/hero-showcase-grid.webp" alt="idrl-deck-craft v1.5 8-Slide Native Charts & Executive Motion Showcase" width="100%" />

<sub>👆 以上 8 页全部由 <code>examples/sample_charts_showcase.py</code> 纯代码一键生成，含 10 张 100% 原生 Excel 可编辑图表与克制动效，零人工微调。</sub>

</div>

---

## 🧠 为什么 AI-Native 需要工程护栏？

大多数通用 LLM 直接写 `python-pptx` 做汇报时，几乎必然踩中 **6 个真实坑**（尤其是在内网使用 Flash / 中小参数模型时更明显）。`idrl-deck-craft` 不是一份泛泛的 Prompt 技巧，而是一套 **把审美、OOXML 协议与视觉门禁写进代码和单测的 AI-Native Agent Skill**：

| 普通 Prompt / 裸写 `python-pptx` 的痛点 | `idrl-deck-craft` 的 AI-Native 工程解法 |
| :--- | :--- |
| **字普遍偏小**（模型怕溢出把正文压到 8pt） | 内置会议室高可读语义字号表 `TYPE` + **`14px (10.5pt)` 代码级硬下限** + `audit_deck.py` 最小字号与正文中位字号拦截 |
| **封面与内页 Logo 莫名丢失** | 强制 `add_brand_logo(dark=True/False)` 缺失即抛错 + `audit_deck.py` **`Logos=N/N` 全页硬门禁** |
| **满屏纯文字卡片墙 / 贴静态图表截图** | `SKILL.md` 强制《数据→图表选型表》+ **8 类 100% 原生可编辑 PowerPoint 图表**（双击改 Excel 数据）+ 3 个图表主导页型 |
| **PPT 一打开弹窗「发现内容问题需要修复」** | 自动修复 `python-pptx` 负数 `<c:axId>`、严格保证 `<p:sld>` 与 `hlinkClick` 标签顺序、瀑布图采用全版本兼容原生堆积底座 |
| **动效要么静态死板、要么花哨乱飞/点烂鼠标** | 内置 `idrl_motion.py`：**`hybrid` 默认节奏**（常规页自动微交错 + 复杂页 2–3 拍单击逐显）、禁用弹跳旋转、`morph` 自动降级 `fade`、与 MP4 视频共存 |
| **中文礼仪踩雷（尾页写出「谢谢聆听」）** | 内置 5 类场合中文结束语规范 + `audit_deck.py` 自动扫描正文与备注，直接拦截「谢谢聆听 / 感谢聆听」 |

---

## ✨ 实测成稿画廊

> 每一张图均为 `python-pptx` 纯开源引擎在离线环境下直接生成的真实渲染帧，**100% 原生形状、矢量图标与可编辑图表**。

<table>
  <tr>
    <td width="50%" align="center">
      <img src="docs/images/slide-combo-insight.webp" alt="双轴柱线组合图 + 左图右结论" width="100%" /><br />
      <b>柱线双轴组合 × 左图右结论</b><br />
      <sub><code>build_chart_insight_slide()</code> + OOXML 原生双 <code>plotArea</code> 组合图</sub>
    </td>
    <td width="50%" align="center">
      <img src="docs/images/slide-dark-donut-radar.webp" alt="深底中心 KPI 环形图 × 多模型填充雷达图" width="100%" /><br />
      <b>浅/深双主题自适应 · 中心 KPI 环 × 填充雷达</b><br />
      <sub><code>build_dual_chart_slide(left_dark=True)</code> · 内网模型 6 维实测</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" align="center">
      <img src="docs/images/slide-hbar-stacked.webp" alt="焦点高亮水平条形图 × 100% 堆积占比图" width="100%" /><br />
      <b>焦点高亮排名条 × 100% 堆积结构演变</b><br />
      <sub><code>highlight_index=[0, 1]</code> 锁定核心项 + 自动百分比归一化</sub>
    </td>
    <td width="50%" align="center">
      <img src="docs/images/slide-pareto-bubble.webp" alt="帕累托前沿散点图 × ROI 三变量气泡图" width="100%" /><br />
      <b>科研帕累托前沿 × ROI 三变量气泡四象限</b><br />
      <sub>原生 <code>XY_SCATTER</code> + <code>BUBBLE</code>，一图讲透精度-耗时权衡与立项优先级</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" align="center">
      <img src="docs/images/slide-waterfall.webp" alt="全版本兼容原生瀑布桥图" width="100%" /><br />
      <b>全版本兼容原生瀑布桥图（120 天 → 6 天）</b><br />
      <sub>透明底座原生堆积柱实现，Office 2016–365 与老版 WPS 零白框</sub>
    </td>
    <td width="50%" align="center">
      <img src="docs/images/slide-dashboard.webp" alt="领导驾驶舱 4 KPI + 面积图 + 深底环形图" width="100%" /><br />
      <b>领导驾驶舱 · 4 KPI × 面积趋势 × 深底构成环</b><br />
      <sub><code>build_kpi_chart_dashboard_slide()</code> 一键生成季度/年度大盘</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" align="center">
      <img src="docs/images/slide-gantt-swimlane.webp" alt="多项目研发效能甘特泳道图" width="100%" /><br />
      <b>多项目研发效能甘特泳道 × 菱形里程碑</b><br />
      <sub><code>build_timeline_swimlane_slide()</code> · 原生可拖动阶段条与擦除动效</sub>
    </td>
    <td width="50%" align="center">
      <img src="docs/images/slide-comparison-matrix.webp" alt="技术路线选型对比矩阵" width="100%" /><br />
      <b>技术方案选型对比矩阵 × 推荐列高亮</b><br />
      <sub><code>build_comparison_matrix_slide()</code> · 绿/黄/红语义徽章 + 底部裁决条</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" align="center">
      <img src="docs/images/slide-flow-diagram.webp" alt="多域装备智能协同原生流程图" width="100%" /><br />
      <b>多阶段原生可编辑节点流程图 + 闭环反馈</b><br />
      <sub><code>build_flow_diagram_slide()</code> · 告别模糊 Mermaid 截图，100% 原生可改</sub>
    </td>
    <td width="50%" align="center">
      <img src="docs/images/slide-equipment-icons.webp" alt="24 枚新增统一 2px 常见装备矢量图标" width="100%" /><br />
      <b>新增 24 枚统一 2px 常见装备矢量图标（总计 211 枚）</b><br />
      <sub>高超/飞翼/预警机/空间站/蜂群/USV/UUV/相控阵 · 全配 128px 老版兼容 PNG 掩码</sub>
    </td>
  </tr>
  <tr>
    <td width="50%" align="center">
      <img src="docs/images/slide-4layer-arch.webp" alt="四层原生可编辑总体架构图" width="100%" /><br />
      <b>四层原生可编辑总体架构图</b><br />
      <sub><code>build_four_layer_arch_slide()</code> + 211 枚 SVG/PNG 双兼容离线图标</sub>
    </td>
    <td width="50%" align="center">
      <img src="docs/images/slide-cover.webp" alt="深蓝科技风封面页" width="100%" /><br />
      <b>深蓝品牌封面（强制反白 Logo + 13% 透明水印）</b><br />
      <sub><code>build_cover_slide()</code> + 开页三卡片微交错浮入动效</sub>
    </td>
  </tr>
</table>

---

## 🚀 30 秒接入你的 Agent

兼容所有遵循 Agent Skill 标准的编程与办公智能体：**Antigravity · DeepSeek Harness (DSH) · OpenCode · Claude Code · Codex · ZCode**，也可直接接入 [airgap-skill-marketplace](https://github.com/zweien/airgap-skill-marketplace) 同步至物理隔离科研内网。

### 1. 安装 Skill 与开源依赖

```bash
# 1) 克隆至通用 Agent Skill 根目录
git clone https://github.com/zweien/idrl-deck-craft.git ~/.agents/skills/idrl-deck-craft

# 2) 安装纯开源 Python 依赖（python-pptx / Pillow / reportlab，无私有运行时）
pip install -r ~/.agents/skills/idrl-deck-craft/requirements.txt
```

### 2. 直接用自然语言驱使 Agent 干活（Prompt 示例）

```text
用 idrl-deck-craft 帮我基于当前目录的 Git 提交记录和实验数据，生成一份 15 页面向领导的汇报 PPT：
- 进度与提效对比用双轴柱线组合图和瀑布桥图；
- 多个模型实测对比用填充雷达图；
- 动效使用 hybrid 模式，同时输出配套的 25 分钟讲稿与审阅 PDF，并跑完 audit_deck 体检。
```

```text
把同事发来的 ./旧版汇报.pptx 用 idrl-deck-craft 拆解提取素材，统一翻新为 IDRL VI 风格，
保留原视频演示并嵌入为点击可播 MP4，最后生成缩略图总览板给我验收。
```

### 3. 极简声明式 Python API（Agent 与人工都能 15 行出精品页）

```python
from idrl_slide_kit import (
    open_blank_deck, build_chart_insight_slide, save_deck, set_motion_mode
)

set_motion_mode("hybrid")  # hybrid | auto | click | none
prs = open_blank_deck()

build_chart_insight_slide(
    prs, slide_num=2, total=8,
    title="交付频次提升与周期压缩同步验证",
    sub="左轴月度发版数（柱），右轴平均交付周期（天，折线），双击同表改数",
    chart_badge="双轴柱线组合图 · 规模 × 周期",
    chart={
        "type": "combo",
        "categories": ["Q1", "Q2", "Q3", "Q4"],
        "bar_series": {"月度发布": [7, 18, 31, 38]},
        "line_series": {"交付周期(天)": [36, 15, 6, 4]},
    },
    hero_badge="双轴核心结论", hero_metric="5.4× 提频 · -89% 周期",
    hero_desc="伴随 Skill Hub 与自动化测试落地，小团队交付周期压至 4 天。",
    insights=[("zap", "协议统一见拐点", "MCP + CLI 工具链打通后转为标准模块复用。")],
    takeaway="选型原则：规模增长与效率改善并存时，优先使用双轴柱线组合图。",
)
save_deck(prs, "executive-report.pptx")
```

---

## 📊 8 类原生可编辑图表 & 克制动效

| 能力维度 | 内置清单 |
| :--- | :--- |
| **8 类原生 `<c:chart>` 图表** | `bar/hbar`（焦点高亮） · `stacked/stacked_100`（自动归一化） · `line` · `combo`（真双轴柱线） · `donut`（中心 KPI） · `radar`（半透明填充） · `scatter/bubble`（帕累托 / ROI 四象限） · `area` · `waterfall`（全版本兼容瀑布桥）；全部支持 **浅底 / 深蓝双主题** |
| **13 类声明式高阶页型** | **科研工程图解（v1.6）**：`build_media_showcase_slide`（16:9 视频演示） · `build_timeline_swimlane_slide`（甘特泳道） · `build_comparison_matrix_slide`（选型矩阵） · `build_flow_diagram_slide`（节点流程图）<br>**图表主导**：`build_chart_insight_slide` · `build_dual_chart_slide` · `build_kpi_chart_dashboard_slide`<br>**叙事架构**：`build_cover_slide` · `build_four_layer_arch_slide` · `build_dual_matrix_slide` · `build_impact_bento_slide` · `build_reflection_guardrail_slide` · `build_roadmap_slide` |
| **克制动效系统（`idrl_motion.py`）** | **切换**：`fade` / `push` / `wipe` / `morph`（`<mc:AlternateContent>` 老版 Office 自动降级 `fade`）<br>**入场**：`fade` / `wipe` / `float_up` + 原生图表分步（`category` / `series`），与 `embed_video.py` 内嵌 MP4 视频 100% 共存 |
| **211 枚双兼容离线图标** | 覆盖空天装备（30，含高超/飞翼/预警机/空间站/风洞/航发）、海陆与无人指挥（34，含蜂群/USV/UUV/UGV/相控阵/指控中心/电子对抗）、前沿 AI/量子/AR（20）、物理场/数学/3D（20）、通信能源测试（20）、架构安全/科研/办公（62）、大模型与工程生态 Logo（25）；全部同步写入 **SVG 矢量 + 128px 着色 PNG 掩码**，无需 `cairosvg` |
| **2 份开箱离线人工包** | `assets/packs/IDRL-离线图标与流程示意图库.pptx`（14 页图标与 10 套原生流程模板）+ `IDRL-离线图标速查器.html`（~191 KB 零联网浏览器检索改色导出 PNG/SVG） |

---

## 🏗️ 架构与双门禁流水线

```mermaid
flowchart LR
    A["1. 事实摸底<br/>git log / 旧稿 ingest_pptx"] --> B["2. 七幕叙事<br/>数据→图表选型 + 礼仪规范"]
    B --> C["3. 声明式原生绘制<br/>idrl_slide_kit + idrl_charts + idrl_motion"]
    C --> D["4. 媒体与安全拼装<br/>embed_video (MP4共存) + merge_slides"]
    D --> E["5. 程序硬门禁<br/>audit_deck (Logo/字号/图表/动效/礼仪)"]
    E --> F["6. 视觉复核 & 同步<br/>make_contact_sheet + sync_notes + PDF"]
```

### 一键体验验证 & 自动化回归测试

```bash
# 运行全部 8 项自动化回归测试（含缺 Logo/小字号/过度分拍/“谢谢聆听”拦截与视频+动效共存测试）
python -m unittest discover -s tests -v

# 生成 8 页原生图表 + 动效全功能验收稿（支持 --motion hybrid|auto|click|none）
python examples/sample_charts_showcase.py ./charts-motion.pptx --motion hybrid

# 运行全维度硬门禁体检
python scripts/audit_deck.py ./charts-motion.pptx \
  --expected-slides 8 --require-font "Microsoft YaHei" --min-charts 10

# 轻量检索离线图标 / 拆解旧 PPT / 双向同步讲稿与备注 / 生成视觉验收拼图
python scripts/search_icons.py --query "导弹 卫星 量子" --limit 6
python scripts/ingest_pptx.py ./old-deck.pptx --out-dir ./ingested
python scripts/sync_notes.py ./charts-motion.pptx --script ./script.md --diff
python scripts/make_contact_sheet.py --slides-dir ./previews --output ./contact-sheet.png --cols 4
```

<details>
<summary><b>📂 展开查看完整项目目录结构与 15 个可复用 CLI 清单</b></summary>

```text
idrl-deck-craft/
├── SKILL.md                          # Agent Skill 主指令（置顶防呆护栏 + 7 阶段流水线）
├── DEPENDENCIES.md                   # Windows / 银河麒麟 / Ubuntu 物理隔离内网部署指南
├── requirements.txt                  # 纯开源 Python 依赖（python-pptx / Pillow / reportlab）
├── .github/workflows/ci.yml          # GitHub Actions 自动化全链路回归验证
├── assets/
│   ├── brand.json                    # 一文件换肤配置（团队名、页脚、字体、Logo/水印）
│   ├── tokens.json                   # IDRL VI 色板与设计令牌
│   ├── blank-idrl-16x9.pptx          # 19 KB 最小 16:9 空白主题母版
│   ├── lockup-idrl.png / reverse.png # 浅底正色 / 深底反白官方 Logo
│   ├── symbol-watermark-13pct.png    # 13% 预烘焙透明水印
│   ├── icons-index.json              # 187 枚离线图标与 Logo 中文索引
│   ├── icons/ (162) & logos/ (25)    # 离线矢量 SVG 素材库
│   ├── icon-pngs/ (187)              # 老版 Office 2016 / WPS 兼容 128px PNG 掩码
│   └── packs/                        # 14 页离线 PPTX 素材库 + 191 KB 离线 HTML 速查器
├── references/
│   ├── visual-system.md              # 双单位字号表、9 类页型、8 类图表选型表与动效规范
│   ├── content-and-narrative.md      # 7 幕叙事、活人感语气、分场合结束语与定时讲稿
│   └── ooxml-engineering.md          # PowerPoint OOXML 排坑、MP4 内嵌与双门禁验收
├── scripts/
│   ├── idrl_slide_kit.py             # 主引擎：9 类声明式页型 + TYPE 字号下限 + 强制 Logo
│   ├── idrl_charts.py                # 8 类 100% 原生可编辑 PowerPoint 图表引擎（浅/深双主题）
│   ├── idrl_motion.py                # 克制动效引擎（fade/push/wipe/morph + hybrid/auto/click）
│   ├── audit_deck.py                 # 零依赖硬门禁体检 CLI（OOXML/Logo/字号/图表/动效/礼仪/视频）
│   ├── ingest_pptx.py                # 零依赖旧 PPT 一键拆解 CLI（大纲 + JSON + 表格 + 媒体）
│   ├── sync_notes.py                 # 零依赖 Markdown 讲稿 ↔ PPT 备注双向同步与漂移比对
│   ├── search_icons.py               # 零依赖中英文离线图标模糊速搜 CLI
│   ├── embed_video.py                # 零依赖原生 MP4 嵌入 CLI（与入场动效安全共存）
│   ├── merge_slides.py               # 零依赖原子化增量合并与页码重排 CLI
│   ├── render_deck.py / .mjs         # 跨平台 2× PNG 渲染（LibreOffice + Poppler）
│   ├── make_contact_sheet.py         # 整套幻灯片带页号视觉验收拼图总览板
│   ├── export_pdf.py                 # 无字体依赖审阅 PDF 导出（reportlab → Pillow 自动降级）
│   ├── extract_video_poster.py       # 跨平台视频封面抽帧（ffmpeg → Windows WPF）
│   ├── count_spoken_chars.py         # 跨平台中文口播字数与目标时长核算 CLI
│   └── build_offline_pack.py         # 纯 Python 一键重建离线 HTML 速查器与 PPTX 素材库
├── examples/
│   ├── sample_charts_showcase.py     # 8 页全原生图表 + 动效实测示例
│   ├── sample_showcase_deck.py       # 6 页综合汇报能力实测示例
│   ├── sample_impact_slide.py        # 单页成效 Bento 示例
│   └── sample-deck-outline.md        # 脱敏 7 幕汇报骨架参考
└── tests/
    └── test_skill_suite.py           # 8 项端到端自动化回归测试（unittest 零额外依赖）
```

</details>

---

## 🏢 一分钟换肤与内网离线部署

- **1 分钟换肤给任意科研/工程团队**：只需替换 `assets/brand.json`（团队名、默认页脚、Logo 文件名）、`assets/tokens.json`（品牌主色）与两张 Logo PNG，即可零代码改动复用整套 9 类页型、8 类原生图表、克制动效引擎与 187 枚离线图标。
- **100% 物理隔离内网友好**：零公网请求、零私有运行时依赖、零 `cairosvg`/C 编译依赖，兼容 **Windows / 银河麒麟（Kylin）/ Ubuntu Linux** 与 **PowerPoint 2016–365 / WPS / LibreOffice**；完整离线依赖清单见 [DEPENDENCIES.md](./DEPENDENCIES.md)。

---

## 📄 License & Credits

- 本仓库脚本、模板与文档基于 **MIT License** 开源（见 [LICENSE](./LICENSE)）。
- 离线矢量图标均精选自开源社区，完整来源与各自许可详见 `assets/icons-index.json`：
  - **Lucide Icons** (ISC) · **Tabler Icons** (MIT) · **IBM Carbon Icons** (Apache-2.0) · **Material Design Icons** (Apache-2.0) · **Simple Icons** (CC0-1.0) · **Game-Icons.net** (CC-BY-3.0, Lorc / Delapouite / Skoll 等作者)。
  - 第三方大模型与工程生态 Logo 归各自版权方所有，仅作技术架构示意用途。
