"""8-slide Native Editable PowerPoint Chart Showcase demonstrating ALL v1.4 visualization capabilities.

Exercises EVERY chart family (100% native <c:chart>, double-click to edit Excel data in PowerPoint/WPS):
- P01: Dark Cover (build_cover_slide)
- P02: build_chart_insight_slide  — Dual-Axis Column + Line Combo Chart (Releases vs Cycle Time)
- P03: build_dual_chart_slide     — Left: Highlighted Horizontal Bar | Right: 100% Stacked Bar
- P04: build_dual_chart_slide     — Left: Dark-Theme Center-KPI Donut | Right: Multi-Series Filled Radar
- P05: build_dual_chart_slide     — Left: XY Scatter Pareto Frontier | Right: Bubble Chart ROI Quadrant
- P06: build_chart_insight_slide  — Cross-Version Native Waterfall Bridge (120 天 -> 6 天)
- P07: build_kpi_chart_dashboard_slide — Top 4 KPIs + Bottom Left Area Trend + Right Dark Donut
- P08: Dark Closing Roadmap (build_roadmap_slide)

Run:
    python examples/sample_charts_showcase.py ./idrl-v1.5-charts-motion-showcase.pptx [--motion hybrid|auto|click|none]
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from idrl_slide_kit import (
    C,
    build_chart_insight_slide,
    build_cover_slide,
    build_dual_chart_slide,
    build_kpi_chart_dashboard_slide,
    build_roadmap_slide,
    open_blank_deck,
    save_deck,
    set_motion_mode,
)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the 8-slide v1.5 native charts + executive motion showcase.")
    parser.add_argument("output", nargs="?", default="idrl-v1.5-charts-motion-showcase.pptx", help="Output .pptx path")
    parser.add_argument("--motion", default="hybrid", choices=("hybrid", "auto", "click", "none"), help="Motion pacing mode")
    args = parser.parse_args()

    set_motion_mode(args.motion)
    out_path = Path(args.output)
    total = 8
    footer = f"IDRL · 智能设计与鲁棒学习  |  v1.5 原生图表与动效验收示例 ({args.motion})"
    prs = open_blank_deck()

    # P01: Cover
    build_cover_slide(
        prs,
        title="idrl-deck-craft v1.5 图表与动效套件",
        subtitle="8 类原生可编辑 PowerPoint 图表 · 克制汇报级切换与分拍入场动效 · 3 个图表主导声明式页型",
        badge_text=f"IDRL VI · v1.5 动效 ({args.motion})",
        cards=[
            ("8 类全场景原生图", "覆盖焦点柱条、堆积占比、双轴柱线、中心 KPI 环、填充雷达、散点气泡、面积与兼容瀑布图。", "bar-chart"),
            ("克制原生动效体系", "支持 fade/push/morph 切换与 hybrid/auto/click 分拍入场，不晃眼、不累手、与 MP4 视频共存。", "sparkles"),
            ("双击改数全版兼容", "全图表内嵌 Excel 数据、自动修复负数 axId、强制微软雅黑 ≥10.5pt，兼容 Office 2016–365 与 WPS。", "shield-check"),
        ],
        total=total,
        notes="第一页：v1.4 原生图表表现力升级封面，全面验证 8 类原生图表、浅/深双配色与 3 个图表主导页型。",
        footer_left=footer,
    )

    # P02: Dual-Axis Combo Chart (Chart-First Insight Slide)
    build_chart_insight_slide(
        prs,
        slide_num=2,
        total=total,
        section="COMBO CHART",
        title="柱线双轴组合：交付频次提升与交付周期压缩同步验证",
        sub="左轴展示月度迭代发布数（柱），右轴展示平均需求交付周期（天，折线），双击同表改数",
        chart_badge="双轴柱线组合图 · 规模 × 周期",
        chart={
            "type": "combo",
            "categories": ["Q1-1", "Q1-2", "Q2-1", "Q2-2", "Q3-1", "Q3-2", "Q4"],
            "bar_series": {"月度发布版本": [4, 7, 12, 18, 25, 31, 38]},
            "line_series": {"平均交付周期(天)": [48, 36, 24, 15, 9, 6, 4]},
            "bar_format": "0",
            "line_format": "0",
        },
        chart_caption="图表特点：OOXML 原生双 plotArea 组合，左蓝柱看产出密度、右青线看周期压缩。",
        hero_badge="双轴核心结论",
        hero_metric="9.5× 提频 · -91% 周期",
        hero_desc="伴随 Skill Hub 与自动化测试落地，小团队月发布从 4 次跃升至 38 次，周期压至 4 天。",
        insights=[
            ("zap", "拐点出现在 Q2 协议统一", "MCP 与 CLI 工具链贯通后，需求实现转为标准模块复用。"),
            ("shield-check", "高频发版未牺牲质量", "核心应用配套单测与接口门禁，回归缺陷率保持低位可控。"),
            ("sliders", "后续汇报直接改数复用", "PowerPoint 或 WPS 中双击图表即可替换真实月度台账。"),
        ],
        takeaway="选型建议：只要同时呈现“规模增长 + 效率/质量改善”两套量纲，优先使用双轴柱线组合图。",
        notes="第二页展示 v1.4 新增的 OOXML 真双轴柱线组合图，左轴柱、右轴线共享同一份内嵌 Excel 数据。",
        footer_left=footer,
    )

    # P03: Highlighted Horizontal Bar + 100% Stacked Composition (Dual Chart Slide)
    build_dual_chart_slide(
        prs,
        slide_num=3,
        total=total,
        section="RANK & SHARE",
        title="排名聚焦与结构演变：一眼锁重点、看清占比迁移",
        sub="左图采用焦点高亮水平条形图突出榜首项目；右图采用 100% 堆积柱状图呈现工作方式演变",
        left_badge="焦点水平条形图 · 应用活跃提交 Top 6",
        left_chart={
            "type": "hbar",
            "categories": ["智能行政助手", "双网报销系统", "团队协同门户", "文档模板引擎", "经费预算管理", "劳务费填报"],
            "series": {"年度提交": [614, 528, 462, 385, 294, 218]},
            "highlight_index": [0, 1],
            "value_format": "#,##0",
        },
        left_caption="重点高亮：前两项核心应用贡献近半迭代密度，视觉一眼聚焦",
        right_badge="100% 堆积图 · 研发与办会自动化占比",
        right_chart={
            "type": "stacked_100",
            "categories": ["2025 Q2", "2025 Q4", "2026 Q2", "2026 Q4"],
            "series": {
                "Agent 自动生成/执行": [12, 28, 52, 68],
                "人机协同复核": [23, 34, 31, 24],
                "纯人工重复操作": [65, 38, 17, 8],
            },
        },
        right_caption="结构跃迁：纯人工重复搬运占比从 65% 压降至 8%，骨干聚焦把关",
        takeaway="选型建议：排名类用水平条形图 + highlight_index 聚焦；结构演变用 100% 堆积柱状图。",
        notes="第三页展示焦点高亮水平条形图与 100% 堆积柱状图，通过浅灰蓝弱化背景项、品牌蓝锁定核心项。",
        footer_left=footer,
    )

    # P04: Dark-Theme Center-KPI Donut + Multi-Series Filled Radar (Dual Chart Slide)
    build_dual_chart_slide(
        prs,
        slide_num=4,
        total=total,
        section="EVALUATION",
        title="深浅双主题联动：高置信指标环形图 × 多模型雷达评测",
        sub="左图演示深蓝主题中心 KPI 环形图；右图演示半透明填充雷达图对比内网三款主力模型",
        left_badge="深底中心 KPI 环形图 · 在轨任务分布",
        left_dark=True,
        left_chart={
            "type": "donut",
            "categories": ["精确告警命中", "常规巡检通过", "人工复核边界"],
            "values": [64.2, 33.4, 2.4],
            "center_metric": "97.6%",
            "center_label": "在轨监测准确率",
            "hole_size": 64,
        },
        left_caption="深蓝主题自适应：浅色刻度 + 高亮青/绿扇区，圆心直接突出核心指标",
        right_badge="填充雷达图 · 内网主力模型 6 维实测",
        right_chart={
            "type": "radar",
            "categories": ["代码工程", "工具调用", "中文写作", "长上下文", "推理速度", "显存效率"],
            "series": {
                "DeepSeek-V4.1": [96, 92, 84, 94, 80, 76],
                "GLM-5.3": [80, 88, 96, 82, 86, 82],
                "Qwen4-35B": [84, 78, 82, 76, 97, 96],
            },
            "min_value": 60,
            "max_value": 100,
        },
        right_caption="互补路由策略：按任务特征在三模型间智能分流，兼顾速度与复杂编码",
        takeaway="选型建议：单核心占比指标用中心 KPI 环形图；多方案/多模型 5–6 维能力对比用填充雷达图。",
        notes="第四页展示深蓝主题图表与半透明填充雷达图，演示科研评测与模型选型场景的原生图表表达。",
        footer_left=footer,
    )

    # P05: XY Scatter Pareto Frontier + Bubble ROI Quadrant (Dual Chart Slide)
    build_dual_chart_slide(
        prs,
        slide_num=5,
        total=total,
        section="PARETO & ROI",
        title="科研权衡与立项决策：帕累托散点图 × 效能气泡四象限",
        sub="左图呈现多求解器精度与耗时权衡；右图用三变量气泡图直观表达“投入 × 提效 × 受益规模”",
        left_badge="散点帕累托前沿 · 求解精度 vs 计算耗时",
        left_chart={
            "type": "scatter",
            "with_lines": True,
            "x_title": "单次求解耗时 (秒，越低越优)",
            "y_title": "基准求解精度 (%)",
            "series": {
                "Physics AI Agent (帕累托前沿)": [(1.2, 94.5), (2.8, 97.8), (5.5, 99.2), (9.0, 99.6)],
                "传统数值迭代基线": [(4.5, 86.0), (11.0, 91.5), (18.5, 95.8), (26.0, 98.1)],
            },
        },
        left_caption="科研突破：在同等 97%+ 精度区间，Physics AI 求解提速约 4–6 倍",
        right_badge="三变量气泡图 · 团队应用 ROI 分布",
        right_chart={
            "type": "bubble",
            "x_title": "开发投入 (活跃人日)",
            "y_title": "月度节省工时 (小时)",
            "series": {
                "高频办公应用": [(4, 68, 45), (6, 85, 60), (8, 96, 52)],
                "核心科研工具": [(12, 110, 32), (16, 135, 28)],
                "试点探索项": [(3, 28, 15), (9, 42, 20)],
            },
        },
        right_caption="立项优先级：左上角“低投入高回报大气泡”最先落地，快速建立团队信心",
        takeaway="选型建议：精度-速度权衡与帕累托前沿用 XY 散点图；三变量立项/ROI 矩阵用气泡图。",
        notes="第五页展示科研汇报最看重的帕累托前沿散点图，以及领导立项决策最直观的三变量气泡图。",
        footer_left=footer,
    )

    # P06: Cross-Version Compatible Native Waterfall Bridge (Chart-First Insight Slide)
    build_chart_insight_slide(
        prs,
        slide_num=6,
        total=total,
        section="WATERFALL",
        title="兼容版原生瀑布桥图：拆解研发周期从 120 天压缩至 6 天",
        sub="基于原生堆积柱透明底座构建，100% 兼容 Office 2016–365 与 WPS，避免新版瀑布图白框",
        chart_badge="周期压缩瀑布桥图 · 单位：自然日",
        chart={
            "type": "waterfall",
            "y_title": "耗时 (天)",
            "value_format": "0",
            "steps": [
                ("传统外购基线", 120, "total"),
                ("去沟通等待", -48, "delta"),
                ("Agent 速构", -36, "delta"),
                ("Skill 复用", -20, "delta"),
                ("自动测试验收", -10, "delta"),
                ("当前敏捷交付", 6, "total"),
            ],
        },
        chart_caption="说明：深蓝柱为起止基线，绿色浮柱为各环节净压缩天数，双击 Excel 即可微调各步数值。",
        hero_badge="压缩拆解核心",
        hero_metric="120 天 → 6 天",
        hero_desc="周期压缩 95%，其中“消除外部沟通等待”与“Agent 编码提速”贡献了 74% 的总降幅。",
        insights=[
            ("clock", "最大红利来自消灭等待", "自研闭环直接消掉 48 天外包对接、需求扯皮与排期排队耗时。"),
            ("blocks", "能力复用呈复利效应", "Skill Hub 与通用组件沉淀后再压 20 天，越往后新应用越快。"),
            ("check-circle", "跨版本绝对不翻车", "不依赖 Office 2019+ 私有瀑布扩展，内网老版 Office/WPS 同样 crisp 渲染。"),
        ],
        takeaway="选型建议：解释“从 A 降到 B”或“预算增减拆解”时，瀑布桥图是最有说服力的叙事工具。",
        notes="第六页展示全版本兼容的原生瀑布桥图，把“为什么能从 2–6 个月压到 3–8 天”逐项定量拆透。",
        footer_left=footer,
    )

    # P07: Executive KPI + Dual Chart Dashboard Cockpit (Area + Dark Bar/Donut)
    build_kpi_chart_dashboard_slide(
        prs,
        slide_num=7,
        total=total,
        section="DASHBOARD",
        title="领导驾驶舱页型：4 维 KPI 顶栏 × 累计趋势面积图 × 深底构成环",
        sub="使用 build_kpi_chart_dashboard_slide() 一键生成，适合季度/年度总览与科研大盘汇报",
        kpis=[
            {"tag": "累计沉淀 Skill", "metric": "42 个", "sub": "覆盖公文/科研/开发\n内网 Skill Hub 共享", "bar": C["blue"], "icon": "blocks"},
            {"tag": "统一算法与接口", "metric": "624 · 892", "sub": "624 核心算法沉淀\n892 MCP 标准化封装", "bar": C["success"], "icon": "cpu"},
            {"tag": "月度节省工时", "metric": "380+ h", "sub": "释放骨干重复填表\n聚焦核心机理创新", "bar": C["cyan"], "tag_bg": C["navy"], "icon": "clock"},
            {"tag": "测试与审计通过", "metric": "100%", "sub": "CI 全自动防回归\nLogo 与字号双门禁", "dark": True, "icon": "shield-check"},
        ],
        left_badge="趋势面积图 · 全年累计节省工时与资产增长",
        left_dark=False,
        left_chart={
            "type": "area",
            "categories": ["1月", "3月", "5月", "7月", "9月", "11月", "12月"],
            "series": {
                "累计节省工时(h)": [45, 120, 260, 480, 790, 1180, 1560],
                "复用调用次数(百次)": [18, 52, 130, 240, 410, 620, 840],
            },
            "value_format": "#,##0",
        },
        right_badge="深底环形图 · 算力任务类型占比",
        right_dark=True,
        right_chart={
            "type": "donut",
            "categories": ["科研求解", "代码生成", "办公抽填", "运维体检"],
            "values": [44, 28, 19, 9],
            "center_metric": "8 节点",
            "center_label": "内网算力满载",
            "hole_size": 60,
        },
        takeaway="驾驶舱页型将宏观指标、增长趋势与当前结构浓缩在一页，最适合放在汇报高潮或总结前。",
        notes="第七页演示 build_kpi_chart_dashboard_slide() 驾驶舱页型，结合面积图与深底环形图一页展示全局态势。",
        footer_left=footer,
    )

    # P08: Closing Roadmap
    build_roadmap_slide(
        prs,
        slide_num=8,
        total=total,
        title="原生图表即标准配置：让数据自己替团队说话",
        sub="所有图表函数已内置于 idrl_slide_kit.py，并配套数据选型表与自动体检门禁",
        horizons=[
            {"badge": "已内置 · 8 类图表", "title": "全场景覆盖", "bullets": "• 焦点柱条 / 100% 堆积 / 双轴柱线\n• 中心 KPI 环 / 填充雷达 / 散点气泡\n• 趋势面积 / 全版本兼容瀑布桥图"},
            {"badge": "已内置 · 3 类页型", "title": "图表主导一键成稿", "bullets": "• build_chart_insight_slide 左图右论\n• build_dual_chart_slide 双图联动\n• build_kpi_chart_dashboard_slide 大盘"},
            {"badge": "已内置 · 双重防呆", "title": "内网模型稳健输出", "bullets": "• SKILL.md 强制数据→图表选型表\n• audit_deck 检 Charts/axId/字号\n• 浅底/深蓝主题与微软雅黑自动对齐"},
        ],
        commitments_title="v1.4 原生图表三条工程保证",
        commitments=[
            ("bar-chart", "01 100% 原生双击改数", "拒绝静态截图贴图，每张图表均自带内嵌 Excel 表格"),
            ("shield-check", "02 严苛跨平台零白框", "自动修正负数 axId、瀑布图用堆积底座实现，兼容老版 Office/WPS"),
            ("eye", "03 视觉与程序双门禁", "6 项+单测自动回归 + 全页渲染逐图肉眼复查，开箱即精品"),
        ],
        closing_line="idrl-deck-craft v1.5 已就绪 —— 用原生图表与克制动效把汇报讲透！",
        notes="第八页收尾：总结 v1.5 原生图表与克制动效体系的工程保证。",
        footer_left=footer,
    )

    save_deck(prs, out_path)
    print(f"Generated 8-slide v1.5 charts+motion showcase ({args.motion}): {out_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
