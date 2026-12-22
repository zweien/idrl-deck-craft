"""Pure open-source Python runnable example (python-pptx + Pillow, ZERO proprietary runtimes).

Run on Windows, Kylin (银河麒麟), or Ubuntu Linux:
    python examples/sample_impact_slide.py out.pptx
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from idrl_slide_kit import (
    C,
    add_blank_slide,
    badge,
    foot,
    icon_tile,
    kpi_card,
    load_icon,
    open_blank_deck,
    panel,
    rect,
    save_deck,
    style_slide,
    text,
)


def main() -> None:
    out_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("sample-impact-python.pptx")
    prs = open_blank_deck()
    s = add_blank_slide(prs)

    style_slide(
        s,
        slide_num=1,
        total=1,
        section="IMPACT",
        title="赋能成效全景：研发提速、管理减负与科研突破",
        sub="纯开源 python-pptx 离线生成示例 —— 100% 脱离私有运行时，兼容 Windows 与银河麒麟内网",
        notes="示例讲稿：本页由纯开源 python-pptx 离线套件生成，展示四维量化成效与管理/科研双栏对比。",
        footer_left="IDRL · 智能设计与鲁棒学习  |  纯开源离线示例",
    )

    cards = [
        ("研发交付提速", "2–6 月 → 3–8 天", "小团队快速交付生产版\n高频微迭代 + 自动化测试兜底", False, C["blue"], C["blue"], C["white"], load_icon("zap", C["blue"])),
        ("重复搬运压缩", "7 合 1 · 11 群收口", "一源多用自动出稿防漏改\n消息收口待办与扫码直连建单", False, C["success"], C["success"], C["white"], load_icon("check-circle", C["success"])),
        ("内网资产增量", "187 图标 · 624 算法", "离线素材与技能持续沉淀\n形成团队换届不断档资产", False, C["cyan"], C["navy"], C["white"], load_icon("layers", C["blue"])),
        ("核心科研成效", "97.6% · 100% · 转化", "多星在轨值班 · 基准求解全优\n核心软件实现公开挂牌转化", True, C["cyan"], C["cyan"], C["navy"], load_icon("target", C["cyan"])),
    ]
    for i, (tag, metric, sub, dark, bar, tbg, tfg, svg) in enumerate(cards):
        kpi_card(s, x=64 + i * 292, y=190, tag=tag, metric=metric, sub=sub, dark=dark, bar=bar, tag_bg=tbg, tag_fg=tfg, icon_svg=svg)

    panel(s, 64, 318, 708, 316, C["pale"], C["rule"], 12)
    rect(s, 64, 318, 708, 4, C["blue"])
    badge(s, 80, 328, 260, 24, "管理、办公与研发 · 前后对比", C["navy"], C["white"], 13.5)
    panel(s, 78, 358, 680, 30, C["navy"], "none", 6)
    text(s, "赋能方面", 88, 358, 120, 30, size=14.2, color=C["white"], bold=True, vertical_alignment="middle")
    text(s, "过去人工模式", 214, 358, 214, 30, size=14.2, color=C["white"], bold=True, vertical_alignment="middle")
    text(s, "Agent 赋能后实效", 434, 358, 318, 30, size=14.2, color=C["white"], bold=True, vertical_alignment="middle")

    rows = [
        ("01 研发迭代", "外购周期 2–6 月、难二次定制", "3–8 活跃日上线，配套自动化测试护城河"),
        ("02 财务报销", "手核限额、内网手工重敲录入", "AI 原图读票硬规则核对 + 扫码直连零重录"),
        ("03 办会文档", "手改 7 份文档、逐份找 PDF 贴图", "一源联动 7 类 Word + 专利证明一句话直出"),
        ("04 通知排班", "人工盯多群易漏看、催办靠手问", "多群自动分诊派办 + 每日体检，消息找人"),
        ("05 人力释放", "骨干与兼职行政被填表对账挤压", "机械搬运转交工具链，人聚焦把关与科研"),
    ]
    for i, (dim, before, after) in enumerate(rows):
        y = 392 + i * 47
        panel(s, 78, y, 680, 43, C["white"] if i % 2 == 0 else "#f4f7fb", C["rule"], 6)
        text(s, dim, 88, y, 120, 43, size=14.2, color=C["navy"], bold=True, vertical_alignment="middle")
        text(s, before, 214, y, 214, 43, size=14.0, color=C["muted"], vertical_alignment="middle")
        text(s, after, 434, y, 318, 43, size=14.0, color=C["ink"], bold=True, vertical_alignment="middle")

    panel(s, 788, 318, 428, 316, C["navy"], "none", 12)
    rect(s, 788, 318, 428, 4, C["cyan"])
    icon_tile(s, load_icon("jet-fighter", C["cyan"]), 804, 327, 26, C["darkCard"], C["darkRule"], 6)
    badge(s, 838, 328, 200, 24, "核心科研 · 智能化跃升", C["cyan"], C["navy"], 13.5)

    sci_rows = [
        ("概念设计与物理场", "自然语言直驱三维建模与确定性气动求解，沉淀教材图谱与部件库", C["cyan"]),
        ("智能布局与转化", "大模型人机共创多学科三维布局，核心软件实现公开挂牌转化", "#8eb2df"),
        ("算法生态与在轨实战", "统一算法库 + MCP 编排 + 门控复现平台，支撑多星在轨值班", "#67d5a8"),
        ("物理 AI 与规划求解", "多智能体闭环求解偏微分方程基准全优，同步拓展任务规划闭环", "#f0c36d"),
    ]
    for i, (h, d, bar) in enumerate(sci_rows):
        y = 359 + i * 67
        panel(s, 804, y, 396, 60, C["darkCard"], C["darkRule"], 8)
        rect(s, 804, y, 4, 60, bar)
        text(s, h, 818, y + 4, 374, 22, size=15.0, color=C["white"], bold=True)
        text(s, d, 818, y + 26, 374, 32, size=14.0, color=C["cool"], line_spacing=1.14)

    foot(s, "整体收益：纯开源离线引擎生成，100% 脱离私有运行时，内网跨平台即刻复现。")
    save_deck(prs, out_path)
    print(f"Generated open-source Python sample deck: {out_path} ({len(prs.slides)} slide)")


if __name__ == "__main__":
    main()
