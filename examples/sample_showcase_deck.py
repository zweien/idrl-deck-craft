"""6-slide Executive Showcase Deck demonstrating EVERY v1.2 capability in pure open-source Python.

Exercises:
- P01: build_cover_slide() with tinted SVG+PNG dual-compatible icons
- P02: build_four_layer_arch_slide() (declarative 4-layer native architecture)
- P03: Native editable PowerPoint charts (add_vi_bar_chart + add_vi_line_chart) + native add_vi_table()
- P04: build_dual_matrix_slide() (declarative Track 01 vs Track 02 matrix)
- P05: build_impact_bento_slide() (declarative 4 KPIs + native comparison table + dark right panel)
- P06: build_roadmap_slide() (declarative dark 3-horizon closing roadmap)

Run:
    python examples/sample_showcase_deck.py ./showcase-6slides.pptx
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from idrl_slide_kit import (
    C,
    add_blank_slide,
    add_vi_bar_chart,
    add_vi_line_chart,
    add_vi_table,
    badge,
    build_cover_slide,
    build_dual_matrix_slide,
    build_four_layer_arch_slide,
    build_impact_bento_slide,
    build_roadmap_slide,
    foot,
    open_blank_deck,
    panel,
    rect,
    save_deck,
    style_slide,
)


def main() -> None:
    out_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("idrl-v1.3-showcase.pptx")
    total = 6
    footer = "IDRL · 智能设计与鲁棒学习  |  v1.3 纯开源高可读验收示例"
    prs = open_blank_deck()

    # P01: Cover
    build_cover_slide(
        prs,
        title="idrl-deck-craft v1.3 能力验收示例",
        subtitle="纯开源 python-pptx 驱动 · 会议室高可读字号体系 · 全页强制品牌 Logo · 187 枚双兼容离线图标",
        badge_text="IDRL VI · v1.3 端到端验收稿",
        cards=[
            ("声明式高阶布局", "覆盖封面、四层架构、双栏矩阵、成效 Bento、反思红线与路线图，告别手算坐标。", "layers"),
            ("原生可编辑表与图", "内置 IDRL 色板柱状图、折线图与原生 PowerPoint 表格，双击即可修改底层数据联动刷新。", "bar-chart"),
            ("全内网双兼容离线", "每枚图标同步写入原生 SVG 与着色 128px PNG 兜底，兼容 Office 2016–365、WPS 与银河麒麟。", "shield-check"),
        ],
        total=total,
        notes="这是 idrl-deck-craft v1.2 的 6 页全功能验收示例，用于验证声明式页型、原生可编辑图表与双兼容离线图标。",
        footer_left=footer,
    )

    # P02: Declarative 4-Layer Architecture
    build_four_layer_arch_slide(
        prs,
        slide_num=2,
        total=total,
        title="四层总体架构：从离线素材到双门禁成稿",
        sub="使用 build_four_layer_arch_slide() 声明式一键生成，所有节点与图标 100% 原生可编辑",
        evolution_steps=["1.0 资产离线化 · 187 图标与品牌配置", "2.0 布局声明化 · 6 类页型 + 原生表图", "3.0 验收自动化 · 体检 + 拼图 + CI"],
        layers=[
            {"pill": "交付与复核层 · 人机协同闭环", "cards": [("原生 PPTX 成稿", "100% 微软雅黑与可编辑矢量", "file-check"), ("讲稿与备注同步", "sync_notes.py 单源防漂移", "message-square"), ("拼图总览与 PDF", "contact-sheet 一眼扫全套", "eye")]},
            {"pill": "核心构建引擎 · 纯开源 Python", "dark": True, "cards": [("声明式页型模板", "填入结构化字典零手算坐标", "blocks"), ("原生表格与图表", "add_vi_table + 原生柱/折线图", "bar-chart"), ("旧稿拆解与合并", "ingest_pptx + merge_slides", "git-merge")]},
            {"pill": "离线素材与视觉规范底座", "cards": [("brand.json 换肤配置", "一文件切换团队名与色板", "sliders"), ("187 枚双兼容图标", "SVG 矢量 + 128px 着色 PNG", "jet-fighter"), ("跨平台视频嵌入", "ffmpeg/WPF 抽帧 + 原生 MP4", "activity")]},
            {"pill": "质量与跨平台运行底盘", "cards": [("OOXML 零缺陷体检", "断链/字体/视频/lnSpc 全检", "shield-check"), ("全平台兼容", "Windows / 银河麒麟 / Ubuntu", "cpu"), ("GitHub Actions CI", "unittest 全链路自动防回归", "test-suite")]},
        ],
        takeaway="架构特点：纯开源 python-pptx + Pillow 单主引擎，彻底脱离私有运行时。",
        notes="第二页展示 v1.2 的四层能力栈，全部由声明式函数一键生成。",
        footer_left=footer,
    )

    # P03: Native Editable Charts + Native Table Showcase
    s3 = add_blank_slide(prs)
    style_slide(
        s3,
        slide_num=3,
        total=total,
        section="DATA & CHARTS",
        title="原生可编辑数据图表与工程对比表实测",
        sub="左柱状图与右折线图均为真正 PowerPoint 原生图表（双击改 Excel 数据）；下方为原生表格组件",
        notes="第三页专门验证原生 PowerPoint 柱状图、折线图与原生表格的 IDRL VI 自动配色与中文字体渲染。",
        footer_left=footer,
    )
    panel(s3, 64, 194, 566, 232, C["pale"], C["rule"], 12)
    rect(s3, 64, 194, 566, 4, C["blue"])
    badge(s3, 80, 206, 224, 24, "原生柱状图 · 月度交付脉冲", C["navy"], C["white"], 13.5)
    add_vi_bar_chart(
        s3,
        x=78,
        y=236,
        w=538,
        h=182,
        categories=["3月", "4月", "5月", "8月", "11月", "12月*"],
        series={"代码提交": [502, 604, 614, 225, 328, 204]},
        show_values=True,
    )

    panel(s3, 650, 194, 566, 232, C["pale"], C["rule"], 12)
    rect(s3, 650, 194, 566, 4, C["cyan"])
    badge(s3, 666, 206, 240, 24, "原生折线图 · 多方案收敛对比", C["blue"], C["white"], 13.5)
    add_vi_line_chart(
        s3,
        x=664,
        y=236,
        w=538,
        h=182,
        categories=["Iter 1", "Iter 2", "Iter 3", "Iter 4", "Iter 5"],
        series={"Physics AI Agent": [12.4, 3.1, 0.45, 0.08, 0.01], "基线方法": [14.0, 9.8, 6.2, 4.5, 3.8]},
    )

    panel(s3, 64, 438, 1152, 194, C["pale"], C["rule"], 12)
    rect(s3, 64, 438, 1152, 4, C["navy"])
    badge(s3, 80, 449, 268, 24, "原生可编辑表格 · v1.3 工具矩阵", C["navy"], C["white"], 13.5)
    add_vi_table(
        s3,
        x=80,
        y=480,
        w=1120,
        h=142,
        headers=["脚本模块", "核心职责", "第三方依赖", "跨平台支持"],
        rows=[
            ["idrl_slide_kit.py", "声明式页型 + TYPE 高可读字号 + 强制 Logo + 原生表图", "python-pptx + Pillow", "Windows / 银河麒麟 / Linux"],
            ["audit_deck.py", "OOXML 断链 / 字体 / 全页 Logo / 最小字号硬门禁体检", "零依赖（Python 标准库）", "全平台"],
            ["ingest_pptx.py", "任意旧 PPT 一键拆解为大纲 Markdown + JSON + 媒体清单", "零依赖（Python 标准库）", "全平台"],
            ["sync_notes.py", "Markdown 讲稿 ↔ PPT 演讲者备注双向同步与漂移检查", "零依赖（Python 标准库）", "全平台"],
        ],
        col_widths=[1.45, 3.35, 1.45, 1.55],
        font_size=14.2,
        bold_first_col=True,
    )
    foot(s3, "说明：上方两张图表与下方表格均采用 PowerPoint 原生对象，无需外部图片重绘即可直接改数。")

    # P04: Declarative Dual Matrix
    build_dual_matrix_slide(
        prs,
        slide_num=4,
        total=total,
        title="双轮并进：智能赋能“管理办公”与“核心科研”",
        sub="使用 build_dual_matrix_slide() 声明式一键生成左右对称双栏能力矩阵",
        left_badge="板块 01 · 管理办公",
        left_heading="敏捷自研减负 · 沉淀团队工程能力",
        left_items=[
            ("wallet", "经费与财资闭环", "科研预算 · 双网二维码报销 · 劳务三端联动"),
            ("layout-grid", "协同门户与值守", "团队工位门户 · 值班排班 · 消息主动找人"),
            ("message-square", "通知中枢与公文", "上级群收口钉钉 · 模板自动抽填双技能"),
            ("git-branch", "研发范式跃迁", "天级原型 · 日级微发版 · 自动化测试兜底"),
        ],
        left_footer="形成能力：管理应用矩阵 + 服务端硬护栏，把骨干精力抢回来",
        right_badge="板块 02 · 核心科研",
        right_heading="驱动专业求解器 · 闭环求解与实战转化",
        right_items=[
            ("jet-fighter", "飞行器概念设计", "自然语言直驱三维建模、物理场与 AR 联动"),
            ("grid-3x3", "卫星智能布局", "多学科三维布局人机共创，核心软件公开转化"),
            ("satellite", "UQMR 综合生态", "统一算法库 + MCP 智能体 + 多星在轨监测"),
            ("atom", "物理 AI 与规划", "多智能体偏微分方程闭环求解与任务规划"),
        ],
        right_footer="形成能力：LLM 理解编排 × 专业软件确定性求解，可信可复现",
        takeaway="验证要点：左右双栏自动对齐，所有图标同步内嵌矢量 SVG 与着色 PNG 兜底。",
        notes="第四页展示声明式双板块总览矩阵。",
        footer_left=footer,
    )

    # P05: Declarative Impact Bento (using native editable table inside!)
    build_impact_bento_slide(
        prs,
        slide_num=5,
        total=total,
        title="赋能成效全景：研发提速、管理减负与科研突破",
        sub="使用 build_impact_bento_slide() 一键生成，左下自动嵌入原生可编辑对照表",
        kpis=[
            {"tag": "研发交付提速", "metric": "2–6 月 → 3–8 天", "sub": "小团队高频微迭代\n自动化测试兜底质量", "bar": C["blue"], "icon": "zap"},
            {"tag": "重复搬运压缩", "metric": "7 合 1 · 11 群收口", "sub": "一源联动防漏改\n内网扫码零二次重录", "bar": C["success"], "icon": "check-circle"},
            {"tag": "离线资产沉淀", "metric": "187 图标 · 624 算法", "sub": "9 大类全离线矢量库\n跨平台开箱即用", "bar": C["cyan"], "tag_bg": C["navy"], "icon": "layers"},
            {"tag": "核心科研成效", "metric": "97.6% · 100% · 转化", "sub": "多星值班 · 求解全优\n布局软件公开挂牌转化", "dark": True, "icon": "target"},
        ],
        table_badge="管理、办公与研发 · 原生对照表",
        table_headers=["赋能方面", "过去人工模式", "Agent 赋能后实效"],
        table_rows=[
            ["01 研发迭代", "外购周期 2–6 月难定制", "3–8 活跃日上线，测试护城河兜底"],
            ["02 财务报销", "手核限额、内网手工重录", "AI 读票硬规则 + 二维码扫码 10 步建单"],
            ["03 办会文档", "手改 7 份文档易版本打架", "一源联动 7 类 Word，指纹防漏改"],
            ["04 通知排班", "人工盯多群易漏看失联", "自动采集分诊派办 + 每日两次体检"],
            ["05 人力释放", "骨干被重复填表对账挤压", "搬运转交工具链，人聚焦把关与科研"],
        ],
        right_badge="核心科研 · 智能化跃升",
        right_cards=[
            ("飞行器概念设计", "自然语言直驱三维建模与气动求解，沉淀教材图谱与部件库"),
            ("卫星智能布局", "大模型人机共创多学科三维布局，V1.0 公开挂牌转化"),
            ("UQMR 生态与在轨", "624 算法 + 892 MCP；风云 5 星在轨监测准确率 97.6%"),
            ("物理 AI 与智能规划", "11 类 PDE 基准全最优、100% 求解成功，拓展规划闭环"),
        ],
        takeaway="说明：本页左下已升级为真正 PowerPoint 原生表格，人工改字增行更顺手。",
        notes="第五页验证声明式成效 Bento 页与原生对照表。",
        footer_left=footer,
    )

    # P06: Declarative Dark Roadmap Closing
    build_roadmap_slide(
        prs,
        slide_num=6,
        total=total,
        title="接下来的演进节奏：让好工具成为团队长久资产",
        sub="使用 build_roadmap_slide() 一键生成深蓝收尾页，语气克制真诚、节奏清晰落地",
        horizons=[
            {"badge": "v1.1 · 工程打牢", "title": "纯开源与零隐患", "bullets": "• Python 单主引擎全能力对齐\n• 187 枚老版兼容 PNG 兜底\n• 讲稿备注同步与速搜 CLI"},
            {"badge": "v1.3 · 实战护栏", "title": "高可读与全页防丢标", "bullets": "• 会议室高可读 TYPE 字号与下限\n• 全页强制品牌 Logo（含封面）\n• 最小字号与 Logo 硬门禁体检"},
            {"badge": "v2.0 · 持续进化", "title": "多团队复用与深化", "bullets": "• 定制 2px 科技线性装备集\n• brand.json 跨课题一键换肤\n• 随内网 Skill Hub 全组共享"},
        ],
        commitments_title="持续打磨的三条工程底线",
        commitments=[
            ("scale", "01 事实第一、绝不编造", "所有数字与截图均溯源真实仓库与实测，缺项显式占位"),
            ("shield-check", "02 离线可靠、全平台一致", "不绑私有运行时，Windows 与银河麒麟同口径稳定复现"),
            ("target", "03 程序+视觉双门禁", "CI 自动回归 + 拼图总览 + 单页精查，交付即精品"),
        ],
        closing_line="idrl-deck-craft v1.3 已全面就绪 —— 欢迎投入日常科研与汇报实战！",
        notes="第六页展示声明式深蓝路线图收尾页。",
        footer_left=footer,
    )

    save_deck(prs, out_path)
    print(f"Generated 6-slide v1.3 showcase deck: {out_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
