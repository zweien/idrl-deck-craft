"""Pure open-source Python rebuilder for the offline HTML Icon Picker and Icon/Diagram PPTX Asset Library.

Works 100% offline on Windows, Kylin (银河麒麟), and Ubuntu Linux with ZERO Node / @oai/artifact-tool dependency.
Run whenever new SVGs are added to assets/icons/ or assets/logos/ and registered in assets/icons-index.json.

Usage:
    python scripts/build_offline_pack.py [--out-dir ./assets/packs]
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from idrl_slide_kit import (
    ASSETS_DIR,
    C,
    add_blank_slide,
    add_svg,
    badge,
    build_cover_slide,
    build_four_layer_arch_slide,
    build_reflection_guardrail_slide,
    build_roadmap_slide,
    foot,
    load_icon,
    load_icon_catalog,
    load_logo,
    open_blank_deck,
    panel,
    rect,
    save_deck,
    style_slide,
    text,
)

FOOTER = "IDRL · 智能设计与鲁棒学习  |  离线图标与流程示意图素材库（纯开源 Python 构建）"


def _build_icon_sheet(prs, slide_num: int, total: int, section: str, title: str, sub: str, items: list[dict], dark_ids: list[str]) -> None:
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, footer_left=FOOTER)

    panel(s, 64, 196, 816, 434, C["pale"], C["rule"], 12)
    badge(s, 80, 208, 184, 22, "浅底深蓝版（直接复制）", C["navy"], C["white"], 11)
    text(s, "PowerPoint 右键图标 →「转换为形状」即可自由改色", 280, 208, 584, 22, size=11.2, color=C["muted"], align="right", vertical_alignment="middle")

    for idx, item in enumerate(items[:20]):
        col, row = idx % 5, idx // 5
        x, y = 80 + col * 158, 240 + row * 94
        panel(s, x, y, 150, 86, C["white"], C["rule"], 8)
        add_svg(s, load_icon(item["id"], C["navy"]), x + 57, y + 10, 36, 36)
        text(s, item["name"], x + 6, y + 50, 138, 18, size=11.2, color=C["ink"], bold=True, align="center", warn_overflow=False)
        text(s, item["id"], x + 6, y + 67, 138, 14, size=9.0, color=C["muted"], align="center", warn_overflow=False)

    panel(s, 896, 196, 320, 434, C["navy"], "none", 12)
    rect(s, 896, 196, 320, 4, C["cyan"])
    badge(s, 912, 208, 174, 22, "深底青蓝版（常用精选）", C["cyan"], C["navy"], 11)
    by_id = {it["id"]: it for it in items}
    for idx, iid in enumerate(dark_ids[:8]):
        item = by_id.get(iid, items[idx])
        col, row = idx % 2, idx // 2
        x, y = 912 + col * 148, 240 + row * 94
        panel(s, x, y, 140, 86, C["darkCard"], C["darkRule"], 8)
        add_svg(s, load_icon(item["id"], C["cyan"]), x + 52, y + 10, 36, 36)
        text(s, item["name"], x + 6, y + 50, 128, 18, size=11.2, color=C["white"], bold=True, align="center", warn_overflow=False)
        text(s, item["id"], x + 6, y + 67, 128, 14, size=9.0, color=C["cool"], align="center", warn_overflow=False)

    foot(s, '离线调用提示：脚本中可直接调用 load_icon("<英文ID>", C["navy"] / C["cyan"])，或打开《IDRL-离线图标速查器.html》换色导出。')


def build_offline_html(out_html: Path) -> None:
    catalog = load_icon_catalog()
    embedded = []
    for it in catalog["items"]:
        svg_text = (ASSETS_DIR / it["file"]).read_text(encoding="utf-8")
        embedded.append({**it, "svg": svg_text})

    # Reuse the clean single-file HTML template structure with live catalog payload
    data_json = json.dumps({"categories": catalog["categories"], "items": embedded}, ensure_ascii=False)
    html = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>IDRL 离线图标与 Logo 速查器（{len(embedded)} 枚矢量断网可用）</title>
<style>
  :root {{ --navy:#203663; --blue:#236db9; --cyan:#56c0e5; --bg:#f5f8fc; --ink:#182a43; --muted:#52637a; --rule:#dce4ef; }}
  * {{ box-sizing: border-box; }}
  body {{ margin:0; font-family: "Microsoft YaHei", "PingFang SC", system-ui, sans-serif; background:var(--bg); color:var(--ink); }}
  header {{ background:var(--navy); color:#fff; padding:18px 28px; display:flex; flex-wrap:wrap; align-items:center; justify-content:space-between; gap:14px; }}
  header h1 {{ margin:0; font-size:20px; }}
  header p {{ margin:4px 0 0; font-size:12.5px; color:#c7d6ea; }}
  .toolbar {{ position:sticky; top:0; z-index:10; background:#fff; border-bottom:1px solid var(--rule); padding:12px 28px; display:flex; flex-wrap:wrap; align-items:center; gap:12px; }}
  .search {{ flex:1; min-width:240px; padding:9px 14px; border:1px solid #b9c7da; border-radius:8px; font-size:14px; outline:none; }}
  .cats {{ display:flex; flex-wrap:wrap; gap:6px; }}
  .cat-btn {{ border:1px solid var(--rule); background:var(--bg); color:var(--ink); padding:6px 12px; border-radius:999px; font-size:12.5px; cursor:pointer; }}
  .cat-btn.active {{ background:var(--navy); color:#fff; border-color:var(--navy); font-weight:700; }}
  .swatches {{ display:flex; align-items:center; gap:7px; padding-left:8px; border-left:1px solid var(--rule); }}
  .swatch {{ width:24px; height:24px; border-radius:50%; border:2px solid #cbd5e1; cursor:pointer; }}
  .swatch.active {{ transform:scale(1.16); border-color:#182a43; box-shadow:0 0 0 2px #fff inset; }}
  main {{ padding:20px 28px 40px; }}
  .meta {{ font-size:12.5px; color:var(--muted); margin-bottom:14px; display:flex; justify-content:space-between; flex-wrap:wrap; gap:8px; }}
  .grid {{ display:grid; grid-template-columns:repeat(auto-fill, minmax(168px, 1fr)); gap:12px; }}
  .card {{ background:#fff; border:1px solid var(--rule); border-radius:10px; padding:14px 10px 10px; display:flex; flex-direction:column; align-items:center; gap:6px; }}
  .preview {{ width:72px; height:72px; border-radius:10px; display:flex; align-items:center; justify-content:center; background:var(--bg); }}
  .preview.dark {{ background:var(--navy); }}
  .preview svg {{ width:44px; height:44px; }}
  .name {{ font-size:13px; font-weight:700; text-align:center; }}
  .id {{ font-size:10.5px; color:var(--muted); font-family:Consolas, monospace; }}
  .actions {{ display:flex; gap:5px; width:100%; margin-top:4px; }}
  .btn {{ flex:1; border:1px solid var(--rule); background:var(--bg); color:var(--navy); font-size:11px; padding:5px 4px; border-radius:6px; cursor:pointer; font-weight:600; }}
  .btn:hover {{ background:var(--blue); color:#fff; border-color:var(--blue); }}
  .toast {{ position:fixed; bottom:20px; right:20px; background:var(--navy); color:#fff; padding:10px 16px; border-radius:8px; font-size:13px; opacity:0; pointer-events:none; transition:opacity .2s; }}
  .toast.show {{ opacity:1; }}
</style>
</head>
<body>
<header>
  <div>
    <h1>IDRL 离线图标与生态 Logo 速查器</h1>
    <p>100% 单文件零联网 · 共 {len(embedded)} 枚矢量图标与生态 Logo · 导出 SVG/PNG 直接拖入 PowerPoint</p>
  </div>
  <div style="font-size:12px;color:#8fb8dc">PowerPoint 技巧：拖入 SVG 后右键「转换为形状」即可自由改色</div>
</header>
<div class="toolbar">
  <input id="q" class="search" type="search" placeholder="输入中英文检索：如 战斗机、量子、芯片、气动、风洞、AR、5G、雷达、太阳翼、deepseek..." />
  <div id="cats" class="cats"></div>
  <div class="swatches">
    <span style="font-size:12px;color:var(--muted)">配色</span>
    <button class="swatch active" data-color="#203663" data-dark="0" style="background:#203663"></button>
    <button class="swatch" data-color="#236db9" data-dark="0" style="background:#236db9"></button>
    <button class="swatch" data-color="#56c0e5" data-dark="1" style="background:#56c0e5"></button>
    <button class="swatch" data-color="#16734a" data-dark="0" style="background:#16734a"></button>
    <button class="swatch" data-color="#b5343b" data-dark="0" style="background:#b5343b"></button>
    <button class="swatch" data-color="#ffffff" data-dark="1" style="background:#ffffff"></button>
  </div>
</div>
<main><div class="meta"><span id="count"></span><span>纯开源 Python 离线构建</span></div><div id="grid" class="grid"></div></main>
<div id="toast" class="toast"></div>
<script>
const DATA = {data_json};
let activeCat='all', activeColor='#203663', darkPreview=false, toastTimer;
const toastEl=document.getElementById('toast');
const showToast=m=>{{toastEl.textContent=m;toastEl.classList.add('show');clearTimeout(toastTimer);toastTimer=setTimeout(()=>toastEl.classList.remove('show'),1800);}};
const colorize=(s,c)=>s.includes('currentColor')?s.replaceAll('currentColor',c):s;
const dl=(b,f)=>{{const u=URL.createObjectURL(b);const a=document.createElement('a');a.href=u;a.download=f;a.click();setTimeout(()=>URL.revokeObjectURL(u),1000);}};
function dlPng(it){{const s=colorize(it.svg,activeColor).replace(/width="64"/,'width="512"').replace(/height="64"/,'height="512"');const u=URL.createObjectURL(new Blob([s],{{type:'image/svg+xml;charset=utf-8'}}));const i=new Image();i.onload=()=>{{const c=document.createElement('canvas');c.width=512;c.height=512;c.getContext('2d').drawImage(i,0,0,512,512);c.toBlob(b=>{{dl(b,it.id+'.png');showToast('已导出 512px PNG: '+it.id+'.png');URL.revokeObjectURL(u);}},'image/png');}};i.src=u;}}
function renderCats(){{const w=document.getElementById('cats');w.innerHTML='';[{{id:'all',label:'全部 ('+DATA.items.length+')'}},...DATA.categories.map(c=>({{id:c.id,label:c.label+' ('+DATA.items.filter(x=>x.category===c.id).length+')'}}))].forEach(c=>{{const b=document.createElement('button');b.className='cat-btn'+(c.id===activeCat?' active':'');b.textContent=c.label;b.onclick=()=>{{activeCat=c.id;renderCats();renderGrid();}};w.appendChild(b);}});}}
function renderGrid(){{const kw=document.getElementById('q').value.trim().toLowerCase();const f=DATA.items.filter(it=>(activeCat==='all'||it.category===activeCat)&&(!kw||(it.name+' '+it.id+' '+it.keywords).toLowerCase().includes(kw)));document.getElementById('count').textContent='当前显示 '+f.length+' / '+DATA.items.length+' 枚离线图标';const g=document.getElementById('grid');g.innerHTML='';f.forEach(it=>{{const d=document.createElement('div');d.className='card';const p=document.createElement('div');p.className='preview'+(darkPreview?' dark':'');p.innerHTML=colorize(it.svg,activeColor);const n=document.createElement('div');n.className='name';n.textContent=it.name;const id=document.createElement('div');id.className='id';id.textContent=it.id;const a=document.createElement('div');a.className='actions';const b1=document.createElement('button');b1.className='btn';b1.textContent='SVG';b1.onclick=()=>{{dl(new Blob([colorize(it.svg,activeColor)],{{type:'image/svg+xml;charset=utf-8'}}),it.id+'.svg');showToast('已下载 '+it.id+'.svg');}};const b2=document.createElement('button');b2.className='btn';b2.textContent='PNG';b2.onclick=()=>dlPng(it);const b3=document.createElement('button');b3.className='btn';b3.textContent='复制';b3.onclick=()=>navigator.clipboard.writeText(colorize(it.svg,activeColor)).then(()=>showToast('已复制 '+it.name));a.append(b1,b2,b3);d.append(p,n,id,a);g.appendChild(d);}});}}
document.getElementById('q').addEventListener('input',renderGrid);
document.querySelectorAll('.swatch').forEach(sw=>{{sw.onclick=()=>{{document.querySelectorAll('.swatch').forEach(x=>x.classList.remove('active'));sw.classList.add('active');activeColor=sw.dataset.color;darkPreview=sw.dataset.dark==='1';renderGrid();}};}});
renderCats();renderGrid();
</script>
</body>
</html>"""
    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(html, encoding="utf-8")
    print(f"Generated offline HTML icon picker (Python): {out_html} ({round(out_html.stat().st_size / 1024)} KB)")


def build_offline_pptx(out_pptx: Path) -> None:
    catalog = load_icon_catalog()
    by_cat = lambda cat: [x for x in catalog["items"] if x["category"] == cat]
    total = 11
    prs = open_blank_deck()

    build_cover_slide(
        prs,
        title="离线图标与流程示意图素材库",
        subtitle=f"{catalog['count']} 枚离线矢量图标与常用生态 Logo（含老版 Office PNG 兼容兜底） + 声明式原生模板",
        badge_text="IDRL VI · 纯开源 Python 离线构建",
        cards=[
            ("01 矢量+老版双兼容图标", "内嵌原生 SVG 矢量与 128px 着色 PNG 兜底，Office 2016–365 与 WPS 均可清晰显示与改色。", "jet-fighter"),
            ("02 原生可编辑架构与治理模板", "提供四层架构、人机门控红线与三阶段路线图等原生组件，整块复制即可双击改字。", "workflow"),
            ("03 配套断网 HTML 速查器", "单文件零联网浏览器打开，按中文秒搜全部 187 枚图标并导出任意品牌色 SVG / PNG。", "search"),
        ],
        total=total,
        section="ASSET LIBRARY",
        footer_left=FOOTER,
    )

    _build_icon_sheet(prs, 2, total, "EQUIPMENT", "空天与无人装备图标库（20 枚）", "覆盖战斗机、隐身轰炸机、无人机、导弹/发射车/蜂群、运载火箭与卫星星座", by_cat("aerospace"), ["jet-fighter", "stealth-bomber", "drone", "missile-launcher", "missile-swarm", "rocket", "satellite", "orbital"])
    _build_icon_sheet(prs, 3, total, "EQUIPMENT", "海陆装备与感知指挥图标库（20 枚）", "覆盖航母、驱逐舰、潜艇/UUV、坦克、防空/激光炮塔、具身机器人与雷达瞄准", by_cat("defense"), ["carrier", "battleship", "submarine", "battle-tank", "laser-turret", "robot", "radar-sweep", "crosshair"])
    _build_icon_sheet(prs, 4, total, "FRONTIER TECH", "前沿 AI、算力硬件与量子/AR 图标库（20 枚）", "覆盖机器学习模型、量子电路、神经网络、边缘/超算集群、加速芯片与 AR 空间感知", by_cat("tech-ai"), ["ml-model", "quantum-circuit", "neural-topology", "microchip", "edge-cluster", "supercomputer", "ar-view", "vision-sense"])
    _build_icon_sheet(prs, 5, total, "FRONTIER TECH", "物理场、数学方程与三维几何图标库（20 枚）", "覆盖气动风洞、热控流体、光计算棱镜、三维构型、翼型曲线、PDE 方程与统计量化", by_cat("tech-physics"), ["aerodynamics", "thermal-heat", "fluid-waves", "optics-prism", "cad-sphere", "bezier-curve", "math-fn", "sigma-uq"])
    _build_icon_sheet(prs, 6, total, "FRONTIER TECH", "通信导航、能源监测与工程测试图标库（20 枚）", "覆盖 5G 数链、GNSS 定位、多维雷达图、监控大屏、太阳翼储能与自动化测试", by_cat("tech-infra"), ["signal-5g", "gps-nav", "chart-radar", "dashboard-ops", "solar-wing", "genetic-dna", "webhook-event", "test-suite"])

    # P07: Architecture + Research (42)
    s7 = add_blank_slide(prs)
    style_slide(s7, slide_num=7, total=total, section="TECH & SCI", title="架构协议、双网安全与科研仿真图标库（42 枚）", sub="统一 2px 极简线性风格（蓝色：架构安全 24 枚 · 深蓝：科研仿真 18 枚）", footer_left=FOOTER)
    for idx, item in enumerate(by_cat("architecture") + by_cat("research")):
        col, row = idx % 7, idx // 7
        x, y = 64 + col * 166, 198 + row * 73
        is_arch = item["category"] == "architecture"
        panel(s7, x, y, 156, 65, C["pale"] if is_arch else C["white"], C["rule"], 8)
        add_svg(s7, load_icon(item["id"], C["blue"] if is_arch else C["navy"]), x + 12, y + 18, 28, 28)
        text(s7, item["name"], x + 46, y + 12, 104, 22, size=10.6, color=C["ink"], bold=True, warn_overflow=False)
        text(s7, item["id"], x + 46, y + 36, 104, 16, size=8.8, color=C["muted"], warn_overflow=False)
    foot(s7, "说明：所有图标均带原生矢量 SVG 与 128px 着色 PNG 双重兼容。")

    # P08: Office + Logos
    s8 = add_blank_slide(prs)
    style_slide(s8, slide_num=8, total=total, section="OFFICE & LOGO", title="管理办公图标（20 枚）与常用模型/工程生态 Logo（25 枚）", sub="左侧覆盖公文报销审批协同；右侧内置开源模型、Agent 框架与工程栈透明矢量 Logo", footer_left=FOOTER)
    panel(s8, 64, 196, 520, 434, C["pale"], C["rule"], 12)
    badge(s8, 80, 208, 170, 22, "管理与办公协同（20 枚）", C["navy"], C["white"], 11)
    for idx, item in enumerate(by_cat("office")[:20]):
        col, row = idx % 4, idx // 4
        x, y = 80 + col * 124, 238 + row * 77
        panel(s8, x, y, 116, 70, C["white"], C["rule"], 8)
        add_svg(s8, load_icon(item["id"], C["blue"]), x + 45, y + 8, 26, 26)
        text(s8, item["name"], x + 4, y + 37, 108, 16, size=10.2, color=C["ink"], bold=True, align="center", warn_overflow=False)
        text(s8, item["id"], x + 4, y + 53, 108, 13, size=8.2, color=C["muted"], align="center", warn_overflow=False)

    panel(s8, 600, 196, 616, 434, C["pale"], C["rule"], 12)
    badge(s8, 616, 208, 268, 22, "大模型、Agent 与工程生态 Logo（25 枚）", C["blue"], C["white"], 11)
    for idx, item in enumerate(by_cat("logos")[:25]):
        col, row = idx % 5, idx // 5
        x, y = 616 + col * 118, 238 + row * 77
        panel(s8, x, y, 110, 70, C["white"], C["rule"], 8)
        add_svg(s8, load_logo(item["id"], C["navy"]), x + 41, y + 8, 28, 28)
        text(s8, item["name"], x + 4, y + 39, 102, 16, size=10.0, color=C["ink"], bold=True, align="center", warn_overflow=False)
        text(s8, item["id"].removeprefix("logo-"), x + 4, y + 54, 102, 13, size=8.2, color=C["muted"], align="center", warn_overflow=False)
    foot(s8, "提示：新增图标/Logo 后执行 `python scripts/build_offline_pack.py` 即可在纯内网离线重建全套素材。")

    # P09-P11: Declarative Architecture, Governance & Roadmap templates
    build_four_layer_arch_slide(
        prs, slide_num=9, total=total, section="ARCH TEMPLATE",
        title="原生架构模板：四层标准技术架构栈",
        sub="通过 build_four_layer_arch_slide() 一键声明生成，全元素可在 PowerPoint 中直接编辑",
        evolution_steps=["1.0 基础在线 · 数据集中标准化", "2.0 智能增强 · 模型与工具敏捷补齐", "3.0 协议串联 · Agent 协同与资产复用"],
        layers=[
            {"pill": "应用赋能层 · 业务与科研场景", "cards": [("核心科研赋能", "概念设计 · 布局优化 · 求解规划", "jet-fighter"), ("日常管理赋能", "预算 · 报销 · 门户 · 考评", "wallet"), ("办公协同赋能", "模板自动填报 · 办会 · 督办", "file-text")]},
            {"pill": "Agent 能力中枢 · 协议串联层", "dark": True, "cards": [("离线 Agent 工具链", "多框架运行时统一接入", "terminal"), ("内网技能与资产库", "标准化 Skill 一键复用", "blocks"), ("MCP 统一协议总线", "分级授权 + 服务端硬拦截", "plug")]},
            {"pill": "模型、数据与知识底座", "cards": [("自主模型与算力网关", "多模型调度 · 配额观测", "cpu"), ("结构化协同数据中心", "唯一权威源台账 + MCP", "database"), ("非结构化知识库", "Agentic RAG 原文溯源", "book-open")]},
            {"pill": "基础设施与安全边界底盘", "cards": [("隔离内网自治域", "统一认证 + 协同网盘", "lock"), ("单向合规交换通道", "审批脱敏 · 二维码摆渡", "arrow-right-left"), ("外网协作与预研域", "移动审批 · 开源增量同步", "cloud")]},
        ],
        takeaway="用法：整页可直接复制到报告中修改文字，或用 build_four_layer_arch_slide() 按 JSON 自动生成。",
        footer_left=FOOTER,
    )

    build_reflection_guardrail_slide(
        prs, slide_num=10, total=total, section="GOVERNANCE",
        title="原生治理模板：四类瓶颈反思与分级安全底线",
        sub="通过 build_reflection_guardrail_slide() 一键声明生成，适用冷静反思与安全红线页",
        bottlenecks=[
            {"num": "01 · 系统收敛", "icon": "layout-grid", "title": "多点开花 vs 底座收口", "pain": "痛点：敏捷自研系统增多后易出现局部功能重叠", "fix": "解法：统一底座认证与协议总线，新需求优先 Skill 化"},
            {"num": "02 · 数据归口", "icon": "database", "title": "多源台账 vs 唯一权威源", "pain": "痛点：人员、项目、成果横跨多套系统易口径打架", "fix": "解法：定死每类台账唯一主源（SSOT），下游按接口引用"},
            {"num": "03 · 持续运维", "icon": "refresh-cw", "title": "工具快迭代 vs 兼职运维", "pain": "痛点：开源月级迭代与骨干轮岗易导致工具停摆", "fix": "解法：固定季度升级窗口 + 自动化测试 + A/B 角双责"},
            {"num": "04 · 全员推广", "icon": "users", "title": "极客顺手 vs 全员零门槛", "pain": "痛点：非代码背景人员不愿触碰命令行终端黑框", "fix": "解法：底层坚持 CLI/MCP 化，前台藏进钉钉与网页交互"},
        ],
        guardrail_badge="工程与安全底线 · 分级授权",
        guardrail_title="不把红线交给提示词",
        principle_title="人机与程序分工原则",
        principle_body="确定性计算、财务核对与物理求解归程序/求解器；\n模型只做理解编排，查不到标“待确认”绝不猜数。",
        tiers=[
            ("L1 只读查询", "按人员原系统权限默认放开，支持跨台账统计与原文溯源问答", C["cyan"]),
            ("L2 草稿生成", "表单、证明、报告与设计方案留痕生成，强制交由人工复核", "#8eb2df"),
            ("L3 受控写入", "审批通过、经费作废、权限变更等高危动作由服务端永久硬拦截", "#ef8b8b"),
        ],
        takeaway="用法：整页可直接复用为项目总结反思与安全架构护栏页。",
        footer_left=FOOTER,
    )

    build_roadmap_slide(
        prs, slide_num=11, total=total, section="CLOSING",
        title="原生收尾模板：三阶段推进节奏与核心锚点",
        sub="通过 build_roadmap_slide() 一键声明生成，自带深蓝收尾视觉与三步自然节奏",
        horizons=[
            {"badge": "近 1–2 个月 · 先理顺", "title": "让信息找得到、不打架", "bullets": "• 定清人员、项目、成果唯一主账本\n• 补齐高频模板与制度问答口径\n• 跑顺跨网摆渡与分级授权红线"},
            {"badge": "第 3–6 个月 · 再用顺", "title": "在日常里真省下时间", "bullets": "• 高频办公与财务闭环全面跑进日常\n• 底层 CLI/MCP 同源，前台藏进网页\n• 更多专业求解器接入统一工具链"},
            {"badge": "第 6–12 个月 · 往深走", "title": "加速科研智能范式转移", "bullets": "• 彻底压减反复交材料的事务内耗\n• 盘活夜间算力跑批量仿真并沉淀经验\n• 形成团队换届不断档的长久资产"},
        ],
        commitments_title="推进落地的三件实在事",
        commitments=[
            ("scale", "01 找得到、少重交", "一次维护、按需出稿、核准不出错，把精力还给科研"),
            ("zap", "02 真帮上科研的忙", "从构型布局到在轨监测与方程求解，务实推动范式跃迁"),
            ("target", "03 做成留得住的资产", "把数据、脚本与 Skill 留在内网，新人上手快、越用越顺手"),
        ],
        closing_line="方向已跑通，步子稳扎稳打 —— 欢迎各位领导和老师多提宝贵建议！",
        footer_left=FOOTER,
    )

    save_deck(prs, out_pptx)
    print(f"Generated pure-Python offline asset PPTX: {out_pptx} ({len(prs.slides)} slides)")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out-dir", type=Path, default=ASSETS_DIR / "packs", help="Output directory")
    parser.add_argument("--html-only", action="store_true", help="Only rebuild offline HTML icon picker")
    args = parser.parse_args()

    build_offline_html(args.out_dir / "IDRL-离线图标速查器.html")
    if not args.html_only:
        build_offline_pptx(args.out_dir / "IDRL-离线图标与流程示意图库-Python版.pptx")


if __name__ == "__main__":
    main()
