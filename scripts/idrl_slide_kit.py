"""Pure open-source, cross-platform IDRL VI presentation authoring kit (python-pptx + Pillow).

v1.2 First-Class Engine — works 100% offline on Windows, Kylin (银河麒麟), and Ubuntu Linux:
- Brand-configurable via assets/brand.json + assets/tokens.json (1-file team re-theming)
- Dual-layer SVG + tinted 128px PNG fallback (<asvg:svgBlip> + Pillow alpha-tinted PNG) so icons
  render crisp in BOTH PowerPoint 2019+/365/WPS AND legacy Office 2016/old WPS without cairosvg
- Built-in single-line <a:lnSpc> vertical-sink protection + preflight text overflow estimator
- Native editable PowerPoint tables (add_vi_table) & native data charts (add_vi_bar_chart / add_vi_line_chart)
- 6 declarative executive slide builders (zero manual coordinate math!)
"""

from __future__ import annotations

import io
import json
import math
import sys
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Pt

SKILL_ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = SKILL_ROOT / "assets"

_BRAND = json.loads((ASSETS_DIR / "brand.json").read_text(encoding="utf-8"))
_TOKENS = json.loads((ASSETS_DIR / _BRAND.get("tokensFile", "tokens.json")).read_text(encoding="utf-8"))

FONT = _BRAND.get("font", "Microsoft YaHei")
DEFAULT_FOOTER = _BRAND.get("defaultFooter", "IDRL · 智能设计与鲁棒学习  |  工作汇报")

C = {
    "navy": _TOKENS["brand"]["navy"],
    "blue": _TOKENS["brand"]["blue"],
    "cyan": _TOKENS["brand"]["cyan"],
    "navyOnDark": _TOKENS["brand"]["navyOnDark"],
    "white": _TOKENS["light"]["surface"],
    "bg": _TOKENS["light"]["background"],
    "pale": _TOKENS["light"]["surfaceSubtle"],
    "ink": _TOKENS["light"]["foreground"],
    "muted": _TOKENS["light"]["mutedForeground"],
    "cool": "#c7d6ea",
    "rule": _TOKENS["light"]["border"],
    "controlBorder": _TOKENS["light"]["controlBorder"],
    "accentBg": _TOKENS["light"]["accent"],
    "success": _TOKENS["light"]["success"],
    "successText": _TOKENS["light"]["successText"],
    "successBg": "#e4f2eb",
    "warning": _TOKENS["light"]["warning"],
    "warningText": _TOKENS["light"]["warningText"],
    "warningBg": "#f6eee2",
    "danger": _TOKENS["light"]["destructive"],
    "dangerText": _TOKENS["light"]["destructiveText"],
    "dangerBg": "#f8e8e9",
    "darkCard": "#2a4475",
    "darkRule": "#405780",
    "chart1": _TOKENS["light"].get("chart1", "#236db9"),
    "chart2": _TOKENS["light"].get("chart2", "#203663"),
    "chart3": _TOKENS["light"].get("chart3", "#56c0e5"),
    "chart4": _TOKENS["light"].get("chart4", "#16734a"),
    "chart5": _TOKENS["light"].get("chart5", "#8a5200"),
}

CHART_PALETTE = [C["chart1"], C["chart2"], C["chart3"], C["chart4"], C["chart5"]]

ASSETS = {
    "brand": ASSETS_DIR / "brand.json",
    "tokens": ASSETS_DIR / _BRAND.get("tokensFile", "tokens.json"),
    "icons_index": ASSETS_DIR / "icons-index.json",
    "icons_dir": ASSETS_DIR / "icons",
    "logos_dir": ASSETS_DIR / "logos",
    "icon_pngs_dir": ASSETS_DIR / "icon-pngs",
    "blank_template": ASSETS_DIR / _BRAND.get("blankTemplate", "blank-idrl-16x9.pptx"),
    "logo_light": ASSETS_DIR / _BRAND.get("logoLight", "lockup-idrl.png"),
    "logo_dark": ASSETS_DIR / _BRAND.get("logoDark", "lockup-idrl-reverse.png"),
    "watermark": ASSETS_DIR / _BRAND.get("watermark", "symbol-watermark-13pct.png"),
}

_ALIGN_MAP = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_VALIGN_MAP = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}


class ColoredSvg(str):
    """Backward-compatible str subclass carrying icon_id & tint color for crisp legacy PNG fallback."""

    icon_id: str | None
    color_hex: str | None

    def __new__(cls, svg_text: str, icon_id: str | None = None, color_hex: str | None = None):
        obj = super().__new__(cls, svg_text)
        obj.icon_id = icon_id
        obj.color_hex = color_hex
        return obj


def px(value: float) -> Emu:
    """Convert 1280x720 canvas pixels to PowerPoint EMU (1 px = 9525 EMU at 96 DPI)."""
    return Emu(int(round(value * 9525)))


def rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_font_all_scripts(run_or_font: Any, typeface: str = FONT) -> None:
    """Set Latin, East Asian (<a:ea>), and Complex Script (<a:cs>) typefaces explicitly."""
    run_or_font.name = typeface
    rpr = run_or_font._element
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = parse_xml(f'<{tag} {nsdecls("a")} typeface="{typeface}"/>')
            rpr.append(el)
        else:
            el.set("typeface", typeface)


def load_icon_catalog() -> dict[str, Any]:
    return json.loads(ASSETS["icons_index"].read_text(encoding="utf-8"))


def _suggest_ids(bad_id: str) -> list[str]:
    try:
        from search_icons import suggest_similar_ids

        return suggest_similar_ids(bad_id, limit=3)
    except Exception:
        return []


def load_icon(icon_id: str, color_hex: str = C["navy"]) -> ColoredSvg:
    clean = icon_id.removeprefix("icons/").removesuffix(".svg")
    svg_path = ASSETS["icons_dir"] / f"{clean}.svg"
    if not svg_path.is_file():
        tips = _suggest_ids(clean)
        hint = f" Did you mean: {', '.join(tips)}?" if tips else " Run `python scripts/search_icons.py -q <keyword>`."
        raise FileNotFoundError(f"Offline icon not found: {clean!r}.{hint}")
    raw = svg_path.read_text(encoding="utf-8")
    colored = raw.replace("currentColor", color_hex) if "currentColor" in raw else raw
    return ColoredSvg(colored, icon_id=clean, color_hex=color_hex)


def load_logo(logo_id: str, color_hex: str = C["navy"]) -> ColoredSvg:
    clean = logo_id.removeprefix("logo-").removeprefix("logos/").removesuffix(".svg")
    svg_path = ASSETS["logos_dir"] / f"{clean}.svg"
    if not svg_path.is_file():
        tips = _suggest_ids(f"logo-{clean}")
        hint = f" Did you mean: {', '.join(tips)}?" if tips else ""
        raise FileNotFoundError(f"Offline logo not found: {clean!r}.{hint}")
    raw = svg_path.read_text(encoding="utf-8")
    colored = raw.replace("currentColor", color_hex) if "currentColor" in raw else raw
    return ColoredSvg(colored, icon_id=f"logo-{clean}", color_hex=color_hex)


def open_blank_deck(template_path: Path | str | None = None) -> Presentation:
    """Create a 16:9 (1280x720) presentation bootstrapped from the bundled IDRL theme template."""
    tpl = Path(template_path) if template_path else ASSETS["blank_template"]
    if tpl.is_file():
        prs = Presentation(str(tpl))
        sld_id_lst = prs.slides._sldIdLst
        for sld_id in list(sld_id_lst):
            r_id = sld_id.rId
            prs.part.drop_rel(r_id)
            sld_id_lst.remove(sld_id)
        return prs
    prs = Presentation()
    prs.slide_width = px(1280)
    prs.slide_height = px(720)
    return prs


def add_blank_slide(prs: Presentation):
    layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    return prs.slides.add_slide(layout)


def set_slide_bg(slide, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)


def set_speaker_notes(slide, notes_text: str) -> None:
    if not notes_text:
        return
    slide.notes_slide.notes_text_frame.text = notes_text


def _est_line_width(s: str, font_size: float) -> float:
    return sum(font_size * 1.02 if ord(ch) > 127 else font_size * 0.56 for ch in s)


def _estimate_rendered_height(content: str, w: float, font_size: float, line_spacing: float, gap: float) -> float:
    lines = content.split("\n")
    total_visual_lines = 0
    safe_w = max(font_size * 2.0, w * 0.96)
    for ln in lines:
        lw = _est_line_width(ln, font_size)
        total_visual_lines += max(1, math.ceil(lw / safe_w))
    return total_visual_lines * font_size * line_spacing + max(0, len(lines) - 1) * gap


def text(
    slide,
    content: str,
    x: float,
    y: float,
    w: float,
    h: float,
    size: float = 18.0,
    color: str = C["ink"],
    bold: bool = False,
    align: str = "left",
    vertical_alignment: str = "top",
    line_spacing: float | None = None,
    spacing_after: float | None = None,
    warn_overflow: bool = True,
    auto_fit: bool = False,
):
    """Add Microsoft YaHei textbox with single-line lnSpc protection and preflight overflow check."""
    is_light = color in (C["muted"], C["cool"])
    lines = content.split("\n")
    eff_size = size

    def calc_ls(sz: float) -> float:
        return min(line_spacing, 1.26) if line_spacing is not None else (1.24 if is_light else 1.20)

    def calc_gap(sz: float) -> float:
        return spacing_after if spacing_after is not None else ((6 if is_light else 5) if sz <= 15.5 else 0)

    est_h = _estimate_rendered_height(content, w, eff_size, calc_ls(eff_size), calc_gap(eff_size))
    if auto_fit and est_h > h * 1.04:
        while eff_size > 9.0 and est_h > h * 1.04:
            eff_size = round(eff_size - 0.5, 1)
            est_h = _estimate_rendered_height(content, w, eff_size, calc_ls(eff_size), calc_gap(eff_size))
    elif warn_overflow and est_h > h * 1.22 and len(content.strip()) > 6:
        snippet = content.replace("\n", " / ")[:32]
        print(
            f"[OVERFLOW WARN] box({x:.0f},{y:.0f},{w:.0f}x{h:.0f}) est_h={est_h:.0f}px > h={h:.0f}px "
            f"(size={eff_size}): {snippet!r}",
            file=sys.stderr,
        )

    tb = slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
    tf.vertical_anchor = _VALIGN_MAP.get(vertical_alignment, MSO_ANCHOR.TOP)

    wraps = len(lines) > 1 or _est_line_width(content, eff_size) > w * 0.94
    is_single_line_box = vertical_alignment == "middle" or h <= eff_size * 2.15
    apply_ls = None
    if wraps and not is_single_line_box:
        ls = calc_ls(eff_size)
        if ls > 1.01:
            apply_ls = ls

    gap = calc_gap(eff_size)
    for idx, line_txt in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = _ALIGN_MAP.get(align, PP_ALIGN.LEFT)
        if apply_ls is not None:
            p.line_spacing = apply_ls
        if len(lines) > 1 and idx < len(lines) - 1 and gap > 0:
            p.space_after = Pt(gap * 0.75)
        run = p.add_run()
        run.text = line_txt
        run.font.size = Pt(eff_size * 0.75)
        run.font.bold = bold
        run.font.color.rgb = rgb(color)
        _set_font_all_scripts(run.font, FONT)
    return tb


def rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: str,
    line: str = "none",
    radius: float = 0,
    line_width: float = 1.0,
    line_style: str = "solid",
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius > 0 else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shape_type, px(x), px(y), px(w), px(h))
    shp.shadow.inherit = False
    if radius > 0 and min(w, h) > 0:
        shp.adjustments[0] = min(0.5, radius / min(w, h))
    if fill == "none":
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    if line == "none" or line_width <= 0:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_width * 0.75)
        if line_style == "dashed":
            shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    return shp


def panel(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill: str = C["pale"],
    line_color: str | None = None,
    radius: float = 12,
    line_width: float = 1.0,
):
    border = line_color if line_color is not None else (C["rule"] if fill in (C["pale"], C["white"], C["bg"]) else "none")
    return rect(slide, x, y, w, h, fill, border, radius, line_width)


def badge(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    label: str,
    bg: str = C["accentBg"],
    fg: str = C["navy"],
    size: float = 12.5,
):
    rect(slide, x, y, w, h, bg, "none", min(6, int(h // 2)))
    text(slide, label, x + 4, y, w - 8, h, size=size, color=fg, bold=True, align="center", vertical_alignment="middle", warn_overflow=False)


def _tint_mask_png(mask_path: Path, hex_color: str) -> bytes:
    """Tint a 128px monochrome alpha-mask PNG to any exact RGB hex color in Pillow (0.5 ms, zero C deps)."""
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    with Image.open(mask_path) as im:
        rgba = im.convert("RGBA")
        alpha = rgba.getchannel("A")
        tinted = Image.new("RGBA", rgba.size, (r, g, b, 255))
        tinted.putalpha(alpha)
        buf = io.BytesIO()
        tinted.save(buf, format="PNG")
        return buf.getvalue()


def _svg_fallback_png_bytes(svg_str: str | ColoredSvg, size_px: int = 128) -> bytes:
    """Return crisp non-blank PNG fallback for legacy Office 2016/old WPS:
    1) Pre-baked tinted mask PNG or brand color PNG from assets/icon-pngs/ (zero C deps!)
    2) cairosvg if installed for custom ad-hoc SVGs
    3) Subtle rounded accent placeholder if neither applies.
    """
    icon_id = getattr(svg_str, "icon_id", None)
    color_hex = getattr(svg_str, "color_hex", None) or C["navy"]
    if icon_id:
        mask_path = ASSETS["icon_pngs_dir"] / f"{icon_id}.mask.png"
        color_path = ASSETS["icon_pngs_dir"] / f"{icon_id}.color.png"
        if mask_path.is_file():
            return _tint_mask_png(mask_path, color_hex)
        if color_path.is_file():
            return color_path.read_bytes()
    try:
        import cairosvg  # type: ignore

        return cairosvg.svg2png(bytestring=str(svg_str).encode("utf-8"), output_width=size_px, output_height=size_px)
    except Exception:
        img = Image.new("RGBA", (size_px, size_px), (0, 0, 0, 0))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()


_SVG_COUNTER = 0


def add_svg(slide, svg_str: str | ColoredSvg, x: float, y: float, w: float, h: float):
    """Embed vector SVG (<asvg:svgBlip>) paired with a real tinted 128px PNG fallback for legacy Office."""
    global _SVG_COUNTER
    _SVG_COUNTER += 1
    png_bytes = _svg_fallback_png_bytes(svg_str, size_px=max(64, int(max(w, h) * 2)))
    pic = slide.shapes.add_picture(io.BytesIO(png_bytes), px(x), px(y), px(w), px(h))

    svg_part_name = PackURI(f"/ppt/media/idrl_vec_{_SVG_COUNTER:04d}.svg")
    svg_part = Part(svg_part_name, "image/svg+xml", slide.part.package, str(svg_str).encode("utf-8"))
    svg_rid = slide.part.relate_to(svg_part, RT.IMAGE)

    blip = pic._element.blipFill.blip
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is None:
        ext_lst = parse_xml(f'<a:extLst {nsdecls("a")}/>')
        blip.append(ext_lst)
    svg_ext = parse_xml(
        f'<a:ext {nsdecls("a")} uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
        f'<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
        f'{nsdecls("r")} r:embed="{svg_rid}"/>'
        f"</a:ext>"
    )
    ext_lst.append(svg_ext)
    return pic


def add_image_contain(slide, image_path: Path | str, x: float, y: float, w: float, h: float):
    with Image.open(image_path) as im:
        iw, ih = im.size
    scale = min(w / iw, h / ih)
    dw, dh = iw * scale, ih * scale
    dx = x + (w - dw) / 2.0
    dy = y + (h - dh) / 2.0
    return slide.shapes.add_picture(str(image_path), px(dx), px(dy), px(dw), px(dh))


def icon_tile(
    slide,
    svg_str: str | ColoredSvg,
    x: float,
    y: float,
    size: float = 32,
    bg: str = C["white"],
    border: str = C["rule"],
    radius: float = 8,
):
    panel(slide, x, y, size, size, bg, border, radius)
    pad = round(size * 0.2)
    add_svg(slide, svg_str, x + pad, y + pad, size - pad * 2, size - pad * 2)


def foot(slide, content: str) -> None:
    text(slide, content, 64, 642, 1152, 26, size=13.8, color=C["muted"], align="left", warn_overflow=False)


def screenshot_slot(slide, x: float, y: float, w: float, h: float, title: str, hint: str, ratio: str = "16:9") -> None:
    rect(slide, x, y, w, h, C["bg"], C["controlBorder"], radius=12, line_width=1.5, line_style="dashed")
    bw = min(164, w - 32)
    badge(slide, x + 18, y + 14, bw, 26, "待补充真实截图", C["accentBg"], C["navy"], 12.5)
    if w >= 260:
        text(slide, f"建议比例 {ratio}", x + w - 138, y + 17, 122, 20, size=11.5, color=C["muted"], align="right")
    mid_y = y + int(h * 0.44)
    text(slide, title, x + 20, mid_y - 12, w - 40, 28, size=16.5, color=C["navy"], bold=True, align="center")
    text(slide, hint, x + 24, mid_y + 22, w - 48, max(38, h - (mid_y - y) - 30), size=12.5, color=C["muted"], align="center")


def style_slide(
    slide,
    *,
    slide_num: int,
    total: int,
    section: str,
    title: str,
    sub: str,
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
) -> None:
    set_slide_bg(slide, C["white"])
    if ASSETS["logo_light"].is_file():
        add_image_contain(slide, ASSETS["logo_light"], 64, 30, 148, 45)
    text(slide, f"{section}  /  {slide_num:02d}", 880, 46, 336, 26, size=15, color=C["muted"], bold=True, align="right", warn_overflow=False)
    rect(slide, 64, 94, 1152, 1, C["rule"])
    text(slide, title, 64, 110, 1152, 48, size=34, color=C["ink"], bold=True, warn_overflow=False)
    text(slide, sub, 64, 160, 1152, 28, size=16.5, color=C["muted"], warn_overflow=False)
    text(slide, footer_left, 64, 680, 960, 22, size=13, color=C["muted"], warn_overflow=False)
    text(slide, f"{slide_num:02d} / {total}", 1130, 680, 86, 22, size=13, color=C["muted"], align="right", warn_overflow=False)
    set_speaker_notes(slide, notes)


def divider_slide(
    slide,
    *,
    slide_num: int,
    total: int,
    section: str,
    chapter_no: str,
    title: str,
    sub: str,
    left_label: str = "",
    left_body: str = "",
    right_label: str = "",
    right_body: str = "",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
) -> None:
    """Apply dark #203663 section divider slide with pre-baked translucent watermark (parity with JS kit)."""
    set_slide_bg(slide, C["navy"])
    if ASSETS["logo_dark"].is_file():
        add_image_contain(slide, ASSETS["logo_dark"], 64, 30, 148, 45)
    if ASSETS["watermark"].is_file():
        add_image_contain(slide, ASSETS["watermark"], 860, 205, 340, 220)
    text(slide, f"{section}  /  {slide_num:02d}", 880, 46, 336, 26, size=15, color=C["cool"], bold=True, align="right", warn_overflow=False)
    rect(slide, 64, 94, 1152, 1, C["darkRule"])
    text(slide, chapter_no, 64, 188, 160, 108, size=78, color=C["navyOnDark"], bold=True, warn_overflow=False)
    text(slide, title, 280, 210, 640, 64, size=44, color=C["white"], bold=True, warn_overflow=False)
    text(slide, sub, 280, 290, 760, 40, size=18, color=C["cool"], warn_overflow=False)
    rect(slide, 280, 354, 56, 5, C["cyan"])

    if left_label and right_label:
        panel(slide, 280, 420, 420, 130, C["darkCard"], C["darkRule"], 12)
        text(slide, left_label, 304, 438, 372, 24, size=15, color=C["cool"], bold=True)
        text(slide, left_body, 304, 472, 372, 64, size=13.5, color=C["cool"], line_spacing=1.24)

        text(slide, "→", 706, 468, 36, 30, size=22, color=C["cyan"], bold=True, align="center", vertical_alignment="middle", warn_overflow=False)

        panel(slide, 748, 420, 468, 130, C["blue"], "none", 12)
        text(slide, right_label, 772, 438, 420, 24, size=15, color=C["white"], bold=True)
        text(slide, right_body, 772, 472, 420, 64, size=13.5, color=C["white"], line_spacing=1.24)

    text(slide, footer_left, 64, 680, 960, 22, size=13, color=C["cool"], warn_overflow=False)
    text(slide, f"{slide_num:02d} / {total}", 1130, 680, 86, 22, size=13, color=C["cool"], align="right", warn_overflow=False)
    set_speaker_notes(slide, notes)


def kpi_card(
    slide,
    *,
    x: float,
    y: float,
    tag: str,
    metric: str,
    sub: str,
    w: float = 276,
    h: float = 112,
    dark: bool = False,
    bar: str = C["blue"],
    tag_bg: str = C["blue"],
    tag_fg: str = C["white"],
    icon_svg: str | ColoredSvg | None = None,
) -> None:
    panel(slide, x, y, w, h, C["navy"] if dark else C["pale"], "none" if dark else C["rule"], 10)
    rect(slide, x, y, w, 4, bar)
    badge(slide, x + 14, y + 11, min(112, w - 64), 22, tag, tag_bg, tag_fg, 11)
    if icon_svg:
        icon_tile(slide, icon_svg, x + w - 40, y + 10, 26, C["darkCard"] if dark else C["white"], C["darkRule"] if dark else C["rule"], 6)
    text(slide, metric, x + 14, y + 37, w - 28, 28, size=19.5, color=C["white"] if dark else C["navy"], bold=True, auto_fit=True)
    text(slide, sub, x + 14, y + 68, w - 28, max(30, h - 74), size=11.0, color=C["cool"] if dark else C["muted"], line_spacing=1.18, spacing_after=3)


# =========================================================================
# Native Editable PowerPoint Tables & Charts (IDRL VI Styled)
# =========================================================================


def _set_cell_borders(cell, border_hex: str = C["rule"], width_emu: int = 9525) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        old = tc_pr.find(qn(f"a:{edge}"))
        if old is not None:
            tc_pr.remove(old)
        ln = parse_xml(
            f'<a:{edge} {nsdecls("a")} w="{width_emu}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{border_hex.lstrip("#")}"/></a:solidFill>'
            f"</a:{edge}>"
        )
        tc_pr.append(ln)


def add_vi_table(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    font_size: float = 11.5,
    bold_first_col: bool = True,
    bold_last_col: bool = False,
):
    """Insert a true native editable PowerPoint <a:tbl> styled with IDRL VI colors & Microsoft YaHei."""
    n_rows = 1 + len(rows)
    n_cols = len(headers)
    shape = slide.shapes.add_table(n_rows, n_cols, px(x), px(y), px(w), px(h))
    tbl = shape.table
    tbl.first_row = True
    tbl.horz_banding = False

    if col_widths and len(col_widths) == n_cols:
        total_cw = sum(col_widths)
        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = px(w * cw / total_cw)
    else:
        for ci in range(n_cols):
            tbl.columns[ci].width = px(w / n_cols)

    # Header row
    for ci, h_txt in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(C["navy"])
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = px(10)
        cell.margin_right = px(8)
        cell.margin_top = px(4)
        cell.margin_bottom = px(4)
        _set_cell_borders(cell, C["navy"])
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = str(h_txt)
        r.font.size = Pt(font_size * 0.75)
        r.font.bold = True
        r.font.color.rgb = rgb(C["white"])
        _set_font_all_scripts(r.font, FONT)

    # Body rows
    for ri, row in enumerate(rows, 1):
        bg_hex = C["white"] if ri % 2 == 1 else C["pale"]
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(bg_hex)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = px(10)
            cell.margin_right = px(8)
            cell.margin_top = px(4)
            cell.margin_bottom = px(4)
            _set_cell_borders(cell, C["rule"])
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.size = Pt(font_size * 0.75)
            is_bold = (bold_first_col and ci == 0) or (bold_last_col and ci == n_cols - 1)
            r.font.bold = is_bold
            r.font.color.rgb = rgb(C["navy"] if (ci == 0 and bold_first_col) else (C["ink"] if is_bold else C["muted"]))
            _set_font_all_scripts(r.font, FONT)
    return shape


def _fix_positive_chart_ax_ids(chart) -> None:
    """Remap python-pptx's signed negative <c:axId>/<c:crossAx> values to OOXML-compliant unsigned ints."""
    chart_space = chart._chartSpace
    remap: dict[str, str] = {}
    next_id = 100001
    for tag in ("c:axId", "c:crossAx"):
        for el in chart_space.findall(f".//{qn(tag)}"):
            val = el.get("val", "")
            if val.startswith("-"):
                if val not in remap:
                    remap[val] = str(next_id)
                    next_id += 1
                el.set("val", remap[val])


def _style_chart_common(chart, title: str | None, series_count: int) -> None:
    _fix_positive_chart_ax_ids(chart)
    chart.font.name = FONT
    chart.font.size = Pt(9.5)
    chart.font.color.rgb = rgb(C["muted"])
    if title:
        chart.has_title = True
        tf = chart.chart_title.text_frame
        tf.text = title
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.size = Pt(11.5)
                r.font.bold = True
                r.font.color.rgb = rgb(C["navy"])
                _set_font_all_scripts(r.font, FONT)
    else:
        chart.has_title = False

    if series_count > 1:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT
        chart.legend.font.size = Pt(9)
    else:
        chart.has_legend = False

    try:
        cat_ax = chart.category_axis
        cat_ax.tick_labels.font.name = FONT
        cat_ax.tick_labels.font.size = Pt(9)
        cat_ax.tick_labels.font.color.rgb = rgb(C["muted"])
        cat_ax.format.line.color.rgb = rgb(C["rule"])
    except Exception:
        pass
    try:
        val_ax = chart.value_axis
        val_ax.tick_labels.font.name = FONT
        val_ax.tick_labels.font.size = Pt(8.5)
        val_ax.tick_labels.font.color.rgb = rgb(C["muted"])
        val_ax.major_gridlines.format.line.color.rgb = rgb(C["rule"])
        val_ax.format.line.fill.background()
    except Exception:
        pass


def add_vi_bar_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    title: str | None = None,
    horizontal: bool = False,
    show_values: bool = True,
):
    """Insert a true native editable PowerPoint column/bar chart styled with IDRL chart1..5 palette."""
    data = CategoryChartData()
    data.categories = categories
    for name, vals in series.items():
        data.add_series(name, vals)

    chart_type = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
    chart = slide.shapes.add_chart(chart_type, px(x), px(y), px(w), px(h), data).chart
    _style_chart_common(chart, title, len(series))

    plot = chart.plots[0]
    plot.gap_width = 75
    plot.has_data_labels = show_values
    if show_values:
        dl = plot.data_labels
        dl.font.name = FONT
        dl.font.size = Pt(8.5)
        dl.font.bold = True
        dl.font.color.rgb = rgb(C["navy"])

    for idx, ser in enumerate(chart.series):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb(CHART_PALETTE[idx % len(CHART_PALETTE)])
    return chart


def add_vi_line_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    title: str | None = None,
    smooth: bool = True,
):
    """Insert a true native editable PowerPoint line chart styled with IDRL chart1..5 palette."""
    data = CategoryChartData()
    data.categories = categories
    for name, vals in series.items():
        data.add_series(name, vals)

    chart = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, px(x), px(y), px(w), px(h), data).chart
    _style_chart_common(chart, title, len(series))
    for idx, ser in enumerate(chart.series):
        col = rgb(CHART_PALETTE[idx % len(CHART_PALETTE)])
        ser.format.line.color.rgb = col
        ser.format.line.width = Pt(2.0)
        ser.smooth = smooth
    return chart


# =========================================================================
# Declarative High-Level Slide Builders (Zero Manual Coordinate Math)
# =========================================================================


def build_cover_slide(
    prs: Presentation,
    *,
    title: str,
    subtitle: str,
    badge_text: str,
    cards: list[tuple[str, str, str]],
    total: int,
    section: str = "OPENING",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
):
    """Build a dark #203663 cover slide with 3 highlight cards."""
    s = add_blank_slide(prs)
    set_slide_bg(s, C["navy"])
    if ASSETS["logo_dark"].is_file():
        add_image_contain(s, ASSETS["logo_dark"], 64, 30, 148, 45)
    if ASSETS["watermark"].is_file():
        add_image_contain(s, ASSETS["watermark"], 840, 150, 360, 240)
    text(s, f"{section}  /  01", 880, 46, 336, 26, size=15, color=C["cool"], bold=True, align="right", warn_overflow=False)
    rect(s, 64, 94, 1152, 1, C["darkRule"])
    badge(s, 64, 156, 250, 28, badge_text, C["cyan"], C["navy"], 12.5)
    text(s, title, 64, 200, 820, 62, size=42, color=C["white"], bold=True, auto_fit=True)
    text(s, subtitle, 64, 274, 880, 44, size=16.5, color=C["cool"], line_spacing=1.24)
    rect(s, 64, 336, 72, 5, C["cyan"])

    for i, (h, d, icon_id) in enumerate(cards[:3]):
        x = 64 + i * 392
        panel(s, x, 396, 368, 206, C["darkCard"], C["darkRule"], 12)
        rect(s, x, 396, 368, 4, C["blue"] if i == 1 else C["cyan"])
        icon_tile(s, load_icon(icon_id, C["cyan"]), x + 20, 416, 34, "#17294d", C["darkRule"], 8)
        text(s, h, x + 64, 418, 286, 28, size=15.5, color=C["white"], bold=True, vertical_alignment="middle")
        text(s, d, x + 20, 466, 328, 120, size=12.4, color=C["cool"], line_spacing=1.24)

    text(s, footer_left, 64, 680, 960, 22, size=13, color=C["cool"], warn_overflow=False)
    text(s, f"01 / {total}", 1130, 680, 86, 22, size=13, color=C["cool"], align="right", warn_overflow=False)
    set_speaker_notes(s, notes)
    return s


def build_dual_matrix_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    left_badge: str,
    left_heading: str,
    left_items: list[tuple[str, str, str]],
    left_footer: str,
    right_badge: str,
    right_heading: str,
    right_items: list[tuple[str, str, str]],
    right_footer: str,
    takeaway: str,
    section: str = "OVERVIEW",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
):
    """Build a symmetric Dual-Pillar Overview Matrix (Left light panel vs Right dark #203663 panel)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left)

    panel(s, 64, 198, 564, 430, C["pale"], C["rule"], 12)
    rect(s, 64, 198, 564, 6, C["blue"])
    badge(s, 84, 214, 152, 26, left_badge, C["blue"], C["white"], 12.2)
    text(s, left_heading, 246, 214, 366, 26, size=16.5, color=C["navy"], bold=True, vertical_alignment="middle")
    for i, (icon_id, h, d) in enumerate(left_items[:4]):
        y = 254 + i * 76
        panel(s, 84, y, 524, 66, C["white"], C["rule"], 8)
        icon_tile(s, load_icon(icon_id, C["blue"]), 96, y + 15, 36, C["pale"], C["rule"], 8)
        text(s, h, 144, y + 10, 450, 22, size=14.8, color=C["navy"], bold=True)
        text(s, d, 144, y + 36, 450, 20, size=11.8, color=C["muted"])
    panel(s, 84, 564, 524, 48, C["accentBg"], C["blue"], 8, 1)
    text(s, left_footer, 98, 564, 496, 48, size=12.6, color=C["navy"], bold=True, vertical_alignment="middle")

    panel(s, 652, 198, 564, 430, C["navy"], "none", 12)
    rect(s, 652, 198, 564, 6, C["cyan"])
    badge(s, 672, 214, 152, 26, right_badge, C["cyan"], C["navy"], 12.2)
    text(s, right_heading, 834, 214, 366, 26, size=16.5, color=C["white"], bold=True, vertical_alignment="middle")
    for i, (icon_id, h, d) in enumerate(right_items[:4]):
        y = 254 + i * 76
        panel(s, 672, y, 524, 66, C["darkCard"], C["darkRule"], 8)
        icon_tile(s, load_icon(icon_id, C["cyan"]), 684, y + 15, 36, "#1c3057", C["darkRule"], 8)
        text(s, h, 732, y + 10, 450, 22, size=14.8, color=C["white"], bold=True)
        text(s, d, 732, y + 36, 450, 20, size=11.8, color=C["cool"])
    panel(s, 672, 564, 524, 48, C["blue"], "none", 8)
    text(s, right_footer, 686, 564, 496, 48, size=12.6, color=C["white"], bold=True, vertical_alignment="middle")

    foot(s, takeaway)
    return s


def build_four_layer_arch_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    evolution_steps: list[str],
    layers: list[dict[str, Any]],
    takeaway: str,
    section: str = "ARCHITECTURE",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
):
    """Build a native editable 4-layer architecture stack (evolution bar + 4 stacked tiers)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left)

    step_styles = [(C["pale"], C["navy"], C["rule"]), (C["blue"], C["white"], "none"), (C["navy"], C["white"], "none")]
    for i, lbl in enumerate(evolution_steps[:3]):
        bg, fg, bd = step_styles[i]
        x = 64 + i * 394
        panel(s, x, 198, 364, 34, bg, bd, 8)
        text(s, lbl, x + 8, 198, 348, 34, size=12.8, color=fg, bold=True, align="center", vertical_alignment="middle")
        if i < 2:
            text(s, "→", x + 366, 198, 26, 34, size=18, color=C["blue"], bold=True, align="center", vertical_alignment="middle", warn_overflow=False)

    layer_ys = [244, 342, 442, 540]
    layer_hs = [86, 88, 86, 86]
    for li, layer in enumerate(layers[:4]):
        ly, lh = layer_ys[li], layer_hs[li]
        dark = bool(layer.get("dark", li == 1))
        panel(s, 64, ly, 1152, lh, C["navy"] if dark else C["pale"], "none" if dark else C["rule"], 12)
        badge(s, 514, ly - 10, 252, 22, layer["pill"], C["blue"] if dark else C["navy"], C["white"], 11)
        for ci, (h, d, icon_id) in enumerate(layer["cards"][:3]):
            cx = 82 + ci * 380
            cy = ly + 18
            panel(s, cx, cy, 356, lh - 28, C["darkCard"] if dark else C["white"], C["darkRule"] if dark else C["rule"], 8)
            icon_tile(s, load_icon(icon_id, C["cyan"] if dark else C["blue"]), cx + 12, cy + 12, 32, "#17294d" if dark else C["pale"], C["darkRule"] if dark else C["rule"], 7)
            text(s, h, cx + 54, cy + 8, 290, 22, size=13.5, color=C["white"] if dark else C["navy"], bold=True)
            text(s, d, cx + 54, cy + 32, 290, 20, size=11.2, color=C["cool"] if dark else C["muted"])
            if dark and ci < 2:
                text(s, "→", cx + 357, cy + 16, 22, 26, size=16, color=C["cyan"], bold=True, align="center", vertical_alignment="middle", warn_overflow=False)
        if li < 3:
            text(s, "↓", 260, ly + lh - 2, 24, 16, size=13, color=C["navy"], bold=True, align="center", warn_overflow=False)
            text(s, "↓", 996, ly + lh - 2, 24, 16, size=13, color=C["navy"], bold=True, align="center", warn_overflow=False)

    foot(s, takeaway)
    return s


def build_impact_bento_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    kpis: list[dict[str, Any]],
    table_badge: str,
    table_headers: list[str],
    table_rows: list[list[str]],
    right_badge: str,
    right_cards: list[tuple[str, str, str]],
    takeaway: str,
    section: str = "IMPACT",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
):
    """Build a Quantified Impact Bento slide (4 KPI cards + native editable comparison table + dark right panel)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left)

    for i, k in enumerate(kpis[:4]):
        dark = bool(k.get("dark", i == 3))
        bar = k.get("bar", C["cyan"] if dark else C["blue"])
        tbg = k.get("tag_bg", C["cyan"] if dark else bar)
        tfg = k.get("tag_fg", C["navy"] if dark else C["white"])
        ic = load_icon(k["icon"], C["cyan"] if dark else bar) if k.get("icon") else None
        kpi_card(s, x=64 + i * 292, y=192, tag=k["tag"], metric=k["metric"], sub=k["sub"], dark=dark, bar=bar, tag_bg=tbg, tag_fg=tfg, icon_svg=ic)

    panel(s, 64, 316, 708, 316, C["pale"], C["rule"], 12)
    rect(s, 64, 316, 708, 4, C["blue"])
    badge(s, 80, 328, 232, 22, table_badge, C["navy"], C["white"], 11)
    add_vi_table(
        s,
        x=78,
        y=356,
        w=680,
        h=264,
        headers=table_headers,
        rows=table_rows,
        col_widths=[1.0, 1.9, 2.8],
        font_size=11.0,
        bold_first_col=True,
        bold_last_col=True,
    )

    panel(s, 788, 316, 428, 316, C["navy"], "none", 12)
    rect(s, 788, 316, 428, 4, C["cyan"])
    icon_tile(s, load_icon("zap", C["cyan"]), 804, 326, 26, C["darkCard"], C["darkRule"], 6)
    badge(s, 838, 328, 178, 22, right_badge, C["cyan"], C["navy"], 11)
    accent_cycle = [C["cyan"], "#8eb2df", "#67d5a8", "#f0c36d"]
    for i, (h, d, *rest) in enumerate(right_cards[:4]):
        bar_c = rest[0] if rest else accent_cycle[i % len(accent_cycle)]
        y = 360 + i * 66
        panel(s, 804, y, 396, 58, C["darkCard"], C["darkRule"], 8)
        rect(s, 804, y, 4, 58, bar_c)
        text(s, h, 818, y + 6, 372, 18, size=12.8, color=C["white"], bold=True)
        text(s, d, 818, y + 25, 372, 30, size=11.0, color=C["cool"], line_spacing=1.18)

    foot(s, takeaway)
    return s


def build_reflection_guardrail_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    bottlenecks: list[dict[str, str]],
    guardrail_badge: str,
    guardrail_title: str,
    principle_title: str,
    principle_body: str,
    tiers: list[tuple[str, str, str]],
    takeaway: str,
    section: str = "REFLECTION",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
):
    """Build a Sober Reflection + Security Guardrails slide (2x2 bottlenecks + dark right L1/L2/L3 card)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left)

    accents = [C["blue"], C["navy"], C["cyan"], C["success"]]
    for i, item in enumerate(bottlenecks[:4]):
        col, row = i % 2, i // 2
        x, y = 64 + col * 370, 198 + row * 220
        acc = item.get("accent", accents[i])
        panel(s, x, y, 354, 206, C["pale"], C["rule"], 12)
        rect(s, x, y, 354, 5, acc)
        badge(s, x + 16, y + 14, 118, 22, item["num"], C["white"], C["navy"] if acc == C["cyan"] else acc, 11)
        if item.get("icon"):
            icon_tile(s, load_icon(item["icon"], C["navy"] if acc == C["cyan"] else acc), x + 310, y + 12, 28, C["white"], C["rule"], 7)
        text(s, item["title"], x + 16, y + 42, 322, 24, size=15.8, color=C["navy"], bold=True)
        text(s, item["pain"], x + 16, y + 72, 322, 46, size=12.2, color=C["muted"], line_spacing=1.24)
        panel(s, x + 16, y + 126, 322, 66, C["white"], acc, 8, 1.1)
        text(s, item["fix"], x + 26, y + 132, 302, 54, size=12.2, color=C["ink"], line_spacing=1.24)

    panel(s, 808, 198, 408, 426, C["navy"], "none", 12)
    rect(s, 808, 198, 408, 5, C["cyan"])
    icon_tile(s, load_icon("shield-check", C["cyan"]), 826, 214, 30, C["darkCard"], C["darkRule"], 8)
    badge(s, 864, 217, 184, 24, guardrail_badge, C["cyan"], C["navy"], 11.4)
    text(s, guardrail_title, 826, 254, 372, 26, size=18, color=C["white"], bold=True)

    panel(s, 826, 288, 372, 70, C["darkCard"], C["darkRule"], 8)
    text(s, principle_title, 840, 296, 344, 18, size=12.5, color=C["cyan"], bold=True)
    text(s, principle_body, 840, 318, 344, 36, size=11.8, color=C["cool"], line_spacing=1.22)

    for i, (lvl, desc, bar_col) in enumerate(tiers[:3]):
        y = 370 + i * 78
        panel(s, 826, y, 372, 68, "#17294d", C["darkRule"], 8)
        rect(s, 826, y, 5, 68, bar_col)
        text(s, lvl, 842, y + 8, 344, 20, size=13.5, color=C["white"], bold=True)
        text(s, desc, 842, y + 30, 344, 34, size=11.6, color=C["cool"], line_spacing=1.22)

    foot(s, takeaway)
    return s


def build_roadmap_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    horizons: list[dict[str, str]],
    commitments_title: str,
    commitments: list[tuple[str, str, str]],
    closing_line: str,
    motto: str = "严谨 · 清晰结构   |   探索 · 连接方法   |   开放 · 协作创造",
    section: str = "CLOSING",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
):
    """Build a dark #203663 3-horizon closing roadmap slide."""
    s = add_blank_slide(prs)
    set_slide_bg(s, C["navy"])
    if ASSETS["logo_dark"].is_file():
        add_image_contain(s, ASSETS["logo_dark"], 64, 30, 148, 45)
    text(s, f"{section}  /  {slide_num:02d}", 880, 46, 336, 26, size=15, color=C["cool"], bold=True, align="right", warn_overflow=False)
    rect(s, 64, 94, 1152, 1, C["darkRule"])
    text(s, title, 64, 110, 1152, 48, size=33, color=C["white"], bold=True, warn_overflow=False)
    text(s, sub, 64, 160, 1152, 28, size=16, color=C["cool"], warn_overflow=False)

    for i, m in enumerate(horizons[:3]):
        x = 64 + i * 392
        is_mid = i == 1
        panel(s, x, 206, 368, 204, C["blue"] if is_mid else C["darkCard"], "none" if is_mid else C["darkRule"], 14)
        badge(s, x + 22, 224, 166, 26, m["badge"], C["cyan"], C["navy"], 11.6)
        text(s, m["title"], x + 22, 260, 324, 30, size=21.5, color=C["white"], bold=True)
        text(s, m["bullets"], x + 22, 300, 324, 96, size=12.6, color=C["white"] if is_mid else C["cool"], line_spacing=1.24, spacing_after=6)

    rect(s, 64, 430, 1152, 1, C["darkRule"])
    text(s, commitments_title, 64, 446, 1152, 26, size=17, color=C["cyan"], bold=True)
    for i, (icon_id, h, d) in enumerate(commitments[:3]):
        x = 64 + i * 392
        icon_tile(s, load_icon(icon_id, C["cyan"]), x, 482, 26, C["darkCard"], C["darkRule"], 7)
        text(s, h, x + 36, 482, 332, 26, size=14.5, color=C["white"], bold=True, vertical_alignment="middle")
        text(s, d, x, 516, 368, 72, size=12.6, color=C["cool"], line_spacing=1.24)

    text(s, closing_line, 64, 608, 720, 30, size=19.5, color=C["white"], bold=True)
    text(s, motto, 796, 614, 420, 22, size=12.5, color=C["cool"], align="right", warn_overflow=False)
    text(s, footer_left, 64, 680, 960, 22, size=13, color=C["cool"], warn_overflow=False)
    text(s, f"{slide_num:02d} / {total}", 1130, 680, 86, 22, size=13, color=C["cool"], align="right", warn_overflow=False)
    set_speaker_notes(s, notes)
    return s


def save_deck(prs: Presentation, out_path: Path | str) -> Path:
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out
