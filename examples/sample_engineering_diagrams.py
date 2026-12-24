"""6-slide v1.6 Scientific & Engineering Diagram Archetypes + 24 New 2px Equipment Icons Showcase.

Exercises:
- P01: Dark Cover (build_cover_slide)
- P02: build_media_showcase_slide()     — Research System + 16:9 Playable Video/Screenshot Stage
- P03: build_timeline_swimlane_slide()  — Multi-Project Gantt Swimlane with Diamond Milestones
- P04: build_comparison_matrix_slide()  — Technical Architecture Option Selection Matrix
- P05: build_flow_diagram_slide()       — Native Editable 4-Stage Pipeline + Feedback Loop
- P06: 24 New Uniform 2px Equipment Icons Gallery (Aerospace, Space, Unmanned & C4ISR)

Run:
    python examples/sample_engineering_diagrams.py ./idrl-v1.6-engineering-showcase.pptx
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))

from idrl_slide_kit import (
    C,
    add_blank_slide,
    build_comparison_matrix_slide,
    build_cover_slide,
    build_flow_diagram_slide,
    build_media_showcase_slide,
    build_timeline_swimlane_slide,
    foot,
    icon_tile,
    load_icon,
    open_blank_deck,
    panel,
    save_deck,
    set_motion_mode,
    style_slide,
    text,
)

NEW_24_EQUIP = [
    ("hypersonic-vehicle", "高超声速飞行器"),
    ("flying-wing-uav", "飞翼隐身无人机"),
    ("awacs-aircraft", "空中预警机"),
    ("transport-aircraft", "大型运输机"),
    ("space-station", "空间站组合体"),
    ("lunar-lander", "深空着陆器"),
    ("constellation-net", "低轨卫星星座"),
    ("reentry-capsule", "返回舱/减速伞"),
    ("wind-tunnel", "风洞气动试验"),
    ("jet-engine", "航空涡扇航发"),
    ("armored-vehicle", "轮式装甲车"),
    ("mlrs-truck", "远程火箭炮车"),
    ("sam-battery", "防空导弹阵地"),
    ("uav-swarm", "无人机蜂群"),
    ("usv-boat", "无人水面艇"),
    ("uuv-glider", "水下潜航器"),
    ("ugv-rover", "地面无人车"),
    ("command-center", "指控态势中心"),
    ("ew-jammer", "电子对抗干扰"),
    ("sonar-array", "声呐探测阵列"),
    ("eo-pod", "光电稳瞄吊舱"),
    ("phased-array", "相控阵雷达"),
    ("mobile-radar", "车载机动雷达"),
    ("anti-drone", "反无人机穹顶"),
]


def main() -> None:
    parser = argparse.ArgumentParser(description="Build 6-slide v1.6 engineering diagram & equipment icons showcase.")
    parser.add_argument("output", nargs="?", default="idrl-v1.6-engineering-showcase.pptx", help="Output .pptx path")
    parser.add_argument("--motion", default="hybrid", choices=("hybrid", "auto", "click", "none"), help="Motion pacing")
    args = parser.parse_args()

    set_motion_mode(args.motion)
    out_path = Path(args.output)
    total = 6
    footer = f"IDRL · 智能设计与鲁棒学习  |  v1.6 科研工程图解与装备图标库 ({args.motion})"
    prs = open_blank_deck()

    # P01: Cover
    build_cover_slide(
        prs,
        title="idrl-deck-craft v1.6 工程图解套件",
        subtitle="新增 4 类科研工程高频声明式页型（演示/甘特/选型/流程）· 新增 24 枚统一 2px 常见装备图标（总数 211 枚）",
        badge_text="IDRL VI · v1.6 科研工程验收稿",
        cards=[
            ("4 类工程图解页型", "一键生成科研视频演示页、多项目甘特泳道、方案选型对比矩阵与多阶段原生节点流程图。", "workflow"),
            ("211 枚离线矢量库", "新增 24 枚统一 2px 科技线性装备图标：高超/飞翼/预警机/空间站/蜂群/USV/UUV/相控阵等。", "hypersonic-vehicle"),
            ("全原生可编辑动效", "100% 原生形状 + 自动兼容 embed_video.py MP4 嵌入 + hybrid 克制动效，零手算像素坐标。", "shield-check"),
        ],
        total=total,
        notes="第一页：介绍 v1.6 新增的 4 类科研工程图解页型与 24 枚统一 2px 常见装备图标。",
        footer_left=footer,
    )

    # P02: Research System + 16:9 Playable Video/Screenshot Showcase
    build_media_showcase_slide(
        prs,
        slide_num=2,
        total=total,
        section="MEDIA STAGE",
        title="科研系统演示标准页：左 3 层机理卡片 × 右 16:9 可播视频框",
        sub="使用 build_media_showcase_slide() 一键生成，右侧 16:9 画面框天然匹配 embed_video.py 点击播 MP4",
        tiers=[
            {
                "badge": "01 构型与建模",
                "icon": "hypersonic-vehicle",
                "title": "自然语言驱动参数化三维建模",
                "desc": "融合航空航天教材图谱与部件参数库，一句话生成高超声速/飞翼构型并导出标准网格。",
                "accent": "blue",
            },
            {
                "badge": "02 确定性求解",
                "icon": "wind-tunnel",
                "title": "LLM 编排 × 专业气动物理求解器",
                "desc": "大模型仅负责工况配置与边界检查，真实升阻比与热流分布全部由确定性求解器闭环算出。",
                "accent": "navy",
            },
            {
                "badge": "03 实战与验证",
                "icon": "jet-engine",
                "title": "风洞对标与 AR 沉浸式评审联动",
                "desc": "支持多工况流场切片对比与 AR 三维透视，将方案初选周期从周级压缩至小时级。",
                "accent": "success",
            },
        ],
        media_badge="实机演示 · 点击播放 MP4",
        media_meta="16:9 原生槽位 (594×334px)",
        media_icon="hypersonic-vehicle",
        media_caption="演示要点：传入真实截图或首帧后运行 embed_video.py，放映时点击原位播 MP4。",
        takeaway="适用场景：核心科研软件、算法平台、仿真工作台与实机测试成果展示（汇报最高频页型）。",
        notes="第二页演示 build_media_showcase_slide()，左侧清晰交代方法闭环，右侧留足标准 16:9 深蓝演示舞台。",
        footer_left=footer,
    )

    # P03: Multi-Project Gantt Swimlane
    build_timeline_swimlane_slide(
        prs,
        slide_num=3,
        total=total,
        section="TIMELINE",
        title="多项目研发效能甘特泳道：一页看清并行推进与关键里程碑",
        sub="使用 build_timeline_swimlane_slide() 一键生成，支持季度/月度网格、多色阶段条与菱形里程碑",
        periods=["1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月"],
        lanes=[
            {
                "name": "飞行器智能设计",
                "sub": "气动求解 · AR 联动",
                "icon": "flying-wing-uav",
                "segments": [
                    {"start": 0.0, "end": 3.5, "label": "三维建模内核", "color": "blue"},
                    {"start": 3.8, "end": 8.0, "label": "物理场求解集成", "color": "navy"},
                    {"start": 8.2, "end": 11.5, "label": "工程试点", "color": "success"},
                ],
                "milestones": [{"at": 8.0, "label": "V1.0"}],
            },
            {
                "name": "卫星智能布局",
                "sub": "多学科共创 · 挂牌转化",
                "icon": "space-station",
                "segments": [
                    {"start": 0.5, "end": 5.0, "label": "多学科布局引擎", "color": "blue"},
                    {"start": 5.2, "end": 9.2, "label": "测试定型", "color": "navy"},
                    {"start": 9.5, "end": 12.0, "label": "挂牌转化", "color": "success"},
                ],
                "milestones": [{"at": 9.5, "label": "转化"}],
            },
            {
                "name": "UQMR 综合生态",
                "sub": "624 算法 · 892 MCP",
                "icon": "constellation-net",
                "segments": [
                    {"start": 1.0, "end": 6.0, "label": "算法统一封装与 MCP", "color": "blue"},
                    {"start": 6.2, "end": 11.8, "label": "多星在轨值班与复现门控", "color": "navy"},
                ],
                "milestones": [{"at": 6.0, "label": "在轨"}],
            },
            {
                "name": "无人集群协同规划",
                "sub": "空海协同 · 任务编排",
                "icon": "uav-swarm",
                "segments": [
                    {"start": 3.0, "end": 7.5, "label": "蜂群仿真闭环", "color": "blue"},
                    {"start": 7.8, "end": 11.5, "label": "异构联调", "color": "navy"},
                ],
                "milestones": [{"at": 11.5, "label": "演练"}],
            },
            {
                "name": "内网 Skill Hub 底座",
                "sub": "双网同步 · 门禁闭环",
                "icon": "command-center",
                "segments": [
                    {"start": 0.0, "end": 2.5, "label": "架构搭建", "color": "blue"},
                    {"start": 2.8, "end": 12.0, "label": "全组复用与高频微迭代（持续演进）", "color": "success"},
                ],
                "milestones": [{"at": 2.8, "label": "上线"}],
            },
        ],
        takeaway="适用场景：年度/季度研发排期、多课题并行进度汇总、工程交付里程碑汇报（全原生可拖动改期）。",
        notes="第三页演示 build_timeline_swimlane_slide()，甘特进度条支持在 hybrid 模式下从左向右统一擦除展开。",
        footer_left=footer,
    )

    # P04: Technical Architecture Comparison Matrix
    build_comparison_matrix_slide(
        prs,
        slide_num=4,
        total=total,
        section="SELECTION",
        title="技术路线选型对比矩阵：语义色标 + 推荐方案高亮列",
        sub="使用 build_comparison_matrix_slide() 一键生成，清晰展示各方案取舍，支撑开题与架构决策",
        options=[
            {"name": "传统纯人工研发", "tag": "历史基线", "recommended": False},
            {"name": "纯大模型端到端", "tag": "激进尝试", "recommended": False},
            {"name": "Agent 编排 + 确定性求解", "tag": "★ 推荐方案", "recommended": True},
        ],
        criteria=[
            {
                "name": "物理精度与可复现性",
                "values": [("ok", "求解器严格可控"), ("no", "易出现数值幻觉"), ("ok", "100% 确定性求解可复现")],
            },
            {
                "name": "方案迭代与交付周期",
                "values": [("no", "手写脚本 2–6 个月"), ("ok", "分钟级输出草稿"), ("ok", "3–8 天交付生产级闭环")],
            },
            {
                "name": "物理隔离内网部署",
                "values": [("ok", "本地软件完全离线"), ("warn", "依赖超大算力集群"), ("ok", "8×DGX Spark 轻量流畅运行")],
            },
            {
                "name": "安全审计与红线护栏",
                "values": [("warn", "依赖人工逐项核查"), ("no", "黑盒输出难溯源"), ("ok", "服务端代码硬护栏 + 全留痕")],
            },
            {
                "name": "团队知识资产沉淀",
                "values": [("no", "经验留在个人电脑"), ("warn", "零散提示词难复用"), ("ok", "沉淀为 Skill Hub 标准资产")],
            },
        ],
        verdict="「Agent 理解编排 × 专业软件确定性求解」兼顾敏捷速度与工程可信度，是最适配隔离内网科研的务实路线。",
        takeaway="适用场景：开题评审、架构选型、算法/工具对比与管理决策汇报，单击高亮揭示推荐列。",
        notes="第四页演示 build_comparison_matrix_slide()，通过绿/黄/红语义徽章与推荐列高亮，让结论一眼清晰。",
        footer_left=footer,
    )

    # P05: Native Editable Multi-Stage Node Flow Diagram
    build_flow_diagram_slide(
        prs,
        slide_num=5,
        total=total,
        section="PIPELINE",
        title="多域装备智能协同原生流程图：告别模糊不可编辑截图",
        sub="使用 build_flow_diagram_slide() 自动排布多阶段节点、箭头连接与底部闭环反馈线",
        stages=[
            {
                "badge": "01 多域感知",
                "title": "异构态势接入",
                "nodes": [
                    {"icon": "constellation-net", "title": "天基星座链路", "desc": "低轨遥感与在轨状态回传"},
                    {"icon": "awacs-aircraft", "title": "空中预警探测", "desc": "广域空中目标实时跟踪"},
                    {"icon": "phased-array", "title": "地面相控阵", "desc": "高精度雷达与光电协同"},
                ],
            },
            {
                "badge": "02 理解编排",
                "title": "Agent 意图拆解",
                "nodes": [
                    {"icon": "command-center", "title": "态势融合理解", "desc": "多源异构情报结构化对齐"},
                    {"icon": "brain-circuit", "title": "任务约束解析", "desc": "自动抽取时效与安全红线"},
                    {"icon": "plug", "title": "MCP 工具路由", "desc": "按工况匹配专业求解接口"},
                ],
            },
            {
                "badge": "03 核心求解",
                "title": "确定性仿真闭环",
                "dark": True,
                "nodes": [
                    {"icon": "wind-tunnel", "title": "物理场高精度算", "desc": "气动/热流/轨道确定求解"},
                    {"icon": "route", "title": "多目标任务规划", "desc": "异构编队航路与载荷分配"},
                    {"icon": "shield-check", "title": "规则与人工门控", "desc": "L1/L2/L3 分级审批兜底"},
                ],
            },
            {
                "badge": "04 协同执行",
                "title": "多域无人落地",
                "nodes": [
                    {"icon": "uav-swarm", "title": "无人机蜂群", "desc": "自主编队与动态协同侦察"},
                    {"icon": "usv-boat", "title": "海面/水下无人", "desc": "USV 与 UUV 联合巡航"},
                    {"icon": "sam-battery", "title": "防护拦截联动", "desc": "低空反无与防空闭环响应"},
                ],
            },
        ],
        feedback_label="实测轨迹误差、人工复核修正与在轨遥测数据自动回流知识库与内网 Skill Hub，驱动模型持续迭代。",
        takeaway="适用场景：技术路线图、系统数据流、多智能体编排链路与双网隔离流转图（节点箭头 100% 原生可改）。",
        notes="第五页演示 build_flow_diagram_slide()，结合新增的 2px 装备图标构建出全原生可编辑的多域协同流程图。",
        footer_left=footer,
    )

    # P06: 24 New Uniform 2px Equipment Icons Gallery
    s6 = add_blank_slide(prs)
    style_slide(
        s6,
        slide_num=6,
        total=total,
        section="EQUIPMENT ICONS",
        title="新增 24 枚统一 2px 常见装备矢量图标（离线总库达 211 枚）",
        sub="统一 2px 科技工程线风，全量配齐 128px 老版 Office/WPS 兼容 PNG 掩码与中英文速搜索引",
        notes="第六页集中展示 v1.6 新增的 24 枚常见空天、海陆、无人集群与雷达指挥装备矢量图标。",
        footer_left=footer,
    )
    cols, rows = 6, 4
    cw, ch = 182, 98
    gx, gy = 12, 12
    for idx, (ic_id, zh_name) in enumerate(NEW_24_EQUIP):
        r, c = divmod(idx, cols)
        x = 64 + c * (cw + gx)
        y = 198 + r * (ch + gy)
        is_aero = idx < 10
        accent = C["blue"] if is_aero else C["navy"]
        panel(s6, x, y, cw, ch, C["pale"] if is_aero else C["white"], C["rule"], 10)
        icon_tile(s6, load_icon(ic_id, accent), x + (cw - 44) / 2.0, y + 10, 44, C["white"] if is_aero else C["pale"], C["rule"], 8)
        text(s6, zh_name, x + 6, y + 60, cw - 12, 28, size=14.2, color=C["ink"], bold=True, align="center", vertical_alignment="middle", auto_fit=True, warn_overflow=False)
    foot(s6, "调用方式：load_icon('<id>', C['blue'] | C['navy'] | C['cyan'])，或用 search_icons.py 按中文关键词速搜。")

    save_deck(prs, out_path)
    print(f"Generated 6-slide v1.6 engineering & equipment showcase ({args.motion}): {out_path} ({len(prs.slides)} slides)")


if __name__ == "__main__":
    main()
