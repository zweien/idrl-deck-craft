"""Pure open-source, cross-platform IDRL VI presentation authoring kit (python-pptx + Pillow).

v1.5 First-Class Engine — works 100% offline on Windows, Kylin (银河麒麟), and Ubuntu Linux:
- Brand-configurable via assets/brand.json + assets/tokens.json (1-file team re-theming)
- Mandatory brand logo helper (add_brand_logo) that fails loudly if logo PNG is missing & tags IDRL_BRAND_LOGO
- Conference-room-readable semantic TYPE scale (1 px = 0.75 pt) + automatic MIN_READABLE_PX floor (14px = 10.5pt)
- Dual-layer SVG + tinted 128px PNG fallback (<asvg:svgBlip> + Pillow alpha-tinted PNG) without cairosvg
- Built-in single-line <a:lnSpc> vertical-sink protection + preflight text overflow estimator
- Native editable PowerPoint tables (add_vi_table) & 8 native editable PowerPoint chart families
  (bar/highlight, stacked/100%, line, dual-axis combo, center-KPI donut, filled radar, scatter/bubble, area, waterfall)
  with Light & Dark themes
- Restrained Executive Motion Engine (idrl_motion.py): fade/push/wipe/morph transitions + hybrid/auto/click/none
  progressive entrance beats + native chart build hints (coexists safely with click-to-play MP4 videos!)
- 9 declarative executive slide builders (6 core layouts + 3 Chart-First data storytelling layouts!)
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
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Pt

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))
import idrl_charts as _charts  # noqa: E402
import idrl_motion as _motion  # noqa: E402

DEFAULT_MOTION_MODE = "hybrid"


def set_motion_mode(mode: str) -> str:
    """Set global default motion pacing ('hybrid' | 'auto' | 'click' | 'none')."""
    global DEFAULT_MOTION_MODE
    m = (mode or "hybrid").lower().strip()
    if m not in _motion.VALID_MOTION_MODES:
        raise ValueError(f"Invalid motion mode {mode!r}; expected one of {_motion.VALID_MOTION_MODES}")
    DEFAULT_MOTION_MODE = m
    return DEFAULT_MOTION_MODE


def get_motion_mode() -> str:
    return DEFAULT_MOTION_MODE


def set_slide_transition(
    slide,
    *,
    kind: str = "fade",
    duration_ms: int = 450,
    direction: str = "l",
    advance_on_click: bool = True,
) -> None:
    """Attach a restrained executive slide transition ('fade'|'push'|'wipe'|'morph'|'none')."""
    _motion.set_slide_transition(
        slide, kind=kind, duration_ms=duration_ms, direction=direction, advance_on_click=advance_on_click
    )


def set_morph_tag(shape, morph_key: str) -> None:
    """Tag a shape with '!!<morph_key>' for smooth PowerPoint Morph transitions across adjacent slides."""
    _motion.set_morph_tag(shape, morph_key)


def apply_entrance_beats(
    slide,
    beats: list[dict[str, Any]],
    *,
    mode: str | None = None,
    transition: str | None = "fade",
    transition_ms: int = 450,
    transition_dir: str = "l",
) -> None:
    """Apply restrained progressive entrance beats & slide transition onto `slide`."""
    _motion.apply_entrance_beats(
        slide,
        beats,
        mode=mode if mode is not None else DEFAULT_MOTION_MODE,
        transition=transition,
        transition_ms=transition_ms,
        transition_dir=transition_dir,
    )


def _chart_build_hint(chart_spec: dict[str, Any]) -> str | None:
    ct = str(chart_spec.get("type", "")).lower().strip()
    if ct in ("bar", "column", "hbar", "waterfall"):
        return "category"
    if ct in ("combo", "line", "radar", "area", "stacked_area"):
        return "series"
    return None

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

# Conference-room-readable semantic typography scale on 1280x720 canvas (1 px = 0.75 pt in PowerPoint 16:9).
# Use TYPE["..."] instead of guessing small raw numbers!
TYPE = {
    "cover_title": 46.0,    # 34.5 pt
    "divider_title": 46.0,  # 34.5 pt
    "title": 36.0,          # 27.0 pt
    "subtitle": 18.5,       # 13.9 pt
    "section": 16.0,        # 12.0 pt
    "kpi": 22.5,            # 16.9 pt
    "card_title": 17.5,     # 13.1 pt
    "body": 16.0,           # 12.0 pt
    "compact": 14.5,        # 10.9 pt (dense tables / 4-row cards)
    "badge": 13.8,          # 10.35 pt
    "caption": 14.5,        # 10.9 pt
    "takeaway": 15.5,       # 11.6 pt
    "footer": 14.0,         # 10.5 pt
}

MIN_READABLE_PX = 14.0  # 10.5 pt minimum floor for body/descriptive text (prevents microscopic LLM slides)
LOGO_SHAPE_NAME = "IDRL_BRAND_LOGO"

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
    size: float = TYPE["body"],
    color: str = C["ink"],
    bold: bool = False,
    align: str = "left",
    vertical_alignment: str = "top",
    line_spacing: float | None = None,
    spacing_after: float | None = None,
    warn_overflow: bool = True,
    auto_fit: bool = False,
    size_pt: float | None = None,
    min_size: float = MIN_READABLE_PX,
    allow_small: bool = False,
):
    """Add Microsoft YaHei textbox with single-line lnSpc protection, readable font floor, and overflow check.

    Note: `size` is in 1280x720 canvas px (1 px = 0.75 pt in PowerPoint). Alternatively pass `size_pt`
    in direct PowerPoint points (e.g. `size_pt=14` -> `18.67px`). Normal text is floored at `min_size`
    (14.0px = 10.5pt) unless `allow_small=True`.
    """
    is_light = color in (C["muted"], C["cool"])
    lines = content.split("\n")
    eff_size = (size_pt / 0.75) if size_pt is not None else float(size)

    if not allow_small and eff_size < min_size:
        snippet = content.replace("\n", " / ")[:24]
        print(
            f"[FONT FLOOR] Clamped size={eff_size:.1f}px ({eff_size * 0.75:.1f}pt) -> "
            f"{min_size:.1f}px ({min_size * 0.75:.1f}pt) for {snippet!r}. Trim text instead of shrinking font.",
            file=sys.stderr,
        )
        eff_size = min_size

    def calc_ls(sz: float) -> float:
        return min(line_spacing, 1.26) if line_spacing is not None else (1.24 if is_light else 1.20)

    def calc_gap(sz: float) -> float:
        return spacing_after if spacing_after is not None else ((5 if is_light else 4) if sz <= 17.0 else 0)

    est_h = _estimate_rendered_height(content, w, eff_size, calc_ls(eff_size), calc_gap(eff_size))
    fit_floor = min_size if not allow_small else 12.0
    if auto_fit and est_h > h * 1.04:
        while eff_size > fit_floor and est_h > h * 1.04:
            eff_size = round(max(fit_floor, eff_size - 0.5), 1)
            est_h = _estimate_rendered_height(content, w, eff_size, calc_ls(eff_size), calc_gap(eff_size))
    elif warn_overflow and est_h > h * 1.22 and len(content.strip()) > 6:
        snippet = content.replace("\n", " / ")[:32]
        print(
            f"[OVERFLOW WARN] box({x:.0f},{y:.0f},{w:.0f}x{h:.0f}) est_h={est_h:.0f}px > h={h:.0f}px "
            f"(size={eff_size:.1f}px/{eff_size * 0.75:.1f}pt): {snippet!r}",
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
    size: float = TYPE["badge"],
):
    rect(slide, x, y, w, h, bg, "none", min(6, int(h // 2)))
    eff = max(13.5, size)  # >= 10.1 pt in PowerPoint
    text(
        slide,
        label,
        x + 4,
        y,
        w - 8,
        h,
        size=eff,
        color=fg,
        bold=True,
        align="center",
        vertical_alignment="middle",
        warn_overflow=False,
        allow_small=True,
    )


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


def add_brand_logo(
    slide,
    *,
    dark: bool = False,
    x: float = 64,
    y: float = 26,
    w: float = 152,
    h: float = 46,
):
    """Embed the official IDRL brand lockup PNG (light or reverse dark) and fail loudly if missing."""
    logo_path = ASSETS["logo_dark" if dark else "logo_light"]
    if not logo_path.is_file():
        raise FileNotFoundError(
            f"Required brand logo asset missing: {logo_path}. "
            f"Verify assets/brand.json and keep assets/ alongside scripts/idrl_slide_kit.py."
        )
    pic = add_image_contain(slide, logo_path, x, y, w, h)
    pic.name = LOGO_SHAPE_NAME
    cnvpr = pic._element.find(qn("p:nvPicPr"))
    if cnvpr is not None:
        c = cnvpr.find(qn("p:cNvPr"))
        if c is not None:
            c.set("descr", "IDRL Brand Logo")
    return pic


def add_watermark(slide, x: float = 840, y: float = 150, w: float = 360, h: float = 240):
    """Embed the pre-baked translucent brand watermark on dark cover/divider slides."""
    wm = ASSETS["watermark"]
    if not wm.is_file():
        raise FileNotFoundError(f"Required brand watermark asset missing: {wm}")
    pic = add_image_contain(slide, wm, x, y, w, h)
    pic.name = "IDRL_BRAND_WATERMARK"
    return pic


def foot(slide, content: str) -> None:
    text(slide, content, 64, 640, 1152, 26, size=TYPE["takeaway"], color=C["muted"], align="left", warn_overflow=False)


def screenshot_slot(slide, x: float, y: float, w: float, h: float, title: str, hint: str, ratio: str = "16:9") -> None:
    rect(slide, x, y, w, h, C["bg"], C["controlBorder"], radius=12, line_width=1.5, line_style="dashed")
    bw = min(184, w - 32)
    badge(slide, x + 18, y + 14, bw, 28, "待补充真实截图", C["accentBg"], C["navy"], TYPE["badge"])
    if w >= 280:
        text(slide, f"建议比例 {ratio}", x + w - 160, y + 17, 142, 22, size=TYPE["footer"], color=C["muted"], align="right")
    mid_y = y + int(h * 0.44)
    text(slide, title, x + 20, mid_y - 16, w - 40, 32, size=TYPE["card_title"] + 1.5, color=C["navy"], bold=True, align="center")
    text(slide, hint, x + 24, mid_y + 22, w - 48, max(44, h - (mid_y - y) - 30), size=TYPE["compact"], color=C["muted"], align="center")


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
    motion: str | None = None,
) -> None:
    set_slide_bg(slide, C["white"])
    add_brand_logo(slide, dark=False)
    text(slide, f"{section}  /  {slide_num:02d}", 860, 44, 356, 28, size=TYPE["section"], color=C["muted"], bold=True, align="right", warn_overflow=False)
    rect(slide, 64, 90, 1152, 1, C["rule"])
    text(slide, title, 64, 102, 1152, 50, size=TYPE["title"], color=C["ink"], bold=True, auto_fit=True, warn_overflow=False)
    text(slide, sub, 64, 154, 1152, 30, size=TYPE["subtitle"], color=C["muted"], auto_fit=True, warn_overflow=False)
    text(slide, footer_left, 64, 678, 960, 24, size=TYPE["footer"], color=C["muted"], warn_overflow=False)
    text(slide, f"{slide_num:02d} / {total}", 1120, 678, 96, 24, size=TYPE["footer"], color=C["muted"], align="right", warn_overflow=False)
    set_speaker_notes(slide, notes)
    eff_motion = DEFAULT_MOTION_MODE if motion is None else motion
    if eff_motion != "none":
        set_slide_transition(slide, kind="fade", duration_ms=450)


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
    motion: str | None = None,
) -> None:
    """Apply dark #203663 section divider slide with mandatory reverse logo, watermark & push transition."""
    set_slide_bg(slide, C["navy"])
    add_brand_logo(slide, dark=True)
    add_watermark(slide, 860, 205, 340, 220)
    text(slide, f"{section}  /  {slide_num:02d}", 860, 44, 356, 28, size=TYPE["section"], color=C["cool"], bold=True, align="right", warn_overflow=False)
    rect(slide, 64, 90, 1152, 1, C["darkRule"])
    text(slide, chapter_no, 64, 184, 168, 112, size=80, color=C["navyOnDark"], bold=True, warn_overflow=False)
    text(slide, title, 280, 206, 660, 68, size=TYPE["divider_title"], color=C["white"], bold=True, auto_fit=True, warn_overflow=False)
    text(slide, sub, 280, 288, 780, 44, size=20.0, color=C["cool"], warn_overflow=False)
    rect(slide, 280, 354, 56, 5, C["cyan"])

    beats: list[dict[str, Any]] = []
    if left_label and right_label:
        b0 = len(slide.shapes)
        panel(slide, 280, 416, 420, 140, C["darkCard"], C["darkRule"], 12)
        text(slide, left_label, 304, 434, 372, 26, size=TYPE["card_title"], color=C["cool"], bold=True)
        text(slide, left_body, 304, 470, 372, 72, size=TYPE["body"], color=C["cool"], line_spacing=1.22)
        left_shps = list(slide.shapes)[b0:]

        b1 = len(slide.shapes)
        text(slide, "→", 706, 470, 36, 32, size=24, color=C["cyan"], bold=True, align="center", vertical_alignment="middle", warn_overflow=False)
        arr_shps = list(slide.shapes)[b1:]

        b2 = len(slide.shapes)
        panel(slide, 748, 416, 468, 140, C["blue"], "none", 12)
        text(slide, right_label, 772, 434, 420, 26, size=TYPE["card_title"], color=C["white"], bold=True)
        text(slide, right_body, 772, 470, 420, 72, size=TYPE["body"], color=C["white"], line_spacing=1.22)
        right_shps = list(slide.shapes)[b2:]

        beats = [
            {"shapes": left_shps, "effect": "fade", "trigger": "auto", "stagger_ms": 0},
            {"shapes": arr_shps, "effect": "wipe", "direction": "left", "trigger": "auto", "stagger_ms": 140},
            {"shapes": right_shps, "effect": "float_up", "trigger": "auto", "stagger_ms": 140},
        ]

    text(slide, footer_left, 64, 678, 960, 24, size=TYPE["footer"], color=C["cool"], warn_overflow=False)
    text(slide, f"{slide_num:02d} / {total}", 1120, 678, 96, 24, size=TYPE["footer"], color=C["cool"], align="right", warn_overflow=False)
    set_speaker_notes(slide, notes)
    eff_motion = DEFAULT_MOTION_MODE if motion is None else motion
    if eff_motion != "none":
        if beats:
            apply_entrance_beats(slide, beats, mode=eff_motion, transition="push", transition_ms=550, transition_dir="l")
        else:
            set_slide_transition(slide, kind="push", duration_ms=550, direction="l")


def kpi_card(
    slide,
    *,
    x: float,
    y: float,
    tag: str,
    metric: str,
    sub: str,
    w: float = 276,
    h: float = 118,
    dark: bool = False,
    bar: str = C["blue"],
    tag_bg: str = C["blue"],
    tag_fg: str = C["white"],
    icon_svg: str | ColoredSvg | None = None,
) -> None:
    panel(slide, x, y, w, h, C["navy"] if dark else C["pale"], "none" if dark else C["rule"], 10)
    rect(slide, x, y, w, 4, bar)
    badge(slide, x + 14, y + 10, min(132, w - 62), 24, tag, tag_bg, tag_fg, 13.5)
    if icon_svg:
        icon_tile(slide, icon_svg, x + w - 40, y + 9, 26, C["darkCard"] if dark else C["white"], C["darkRule"] if dark else C["rule"], 6)
    text(slide, metric, x + 14, y + 38, w - 28, 30, size=TYPE["kpi"], color=C["white"] if dark else C["navy"], bold=True, auto_fit=True)
    text(slide, sub, x + 14, y + 70, w - 28, max(36, h - 76), size=14.0, color=C["cool"] if dark else C["muted"], line_spacing=1.16, spacing_after=2)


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
    font_size: float = TYPE["compact"],
    bold_first_col: bool = True,
    bold_last_col: bool = False,
):
    """Insert a true native editable PowerPoint <a:tbl> styled with IDRL VI colors & Microsoft YaHei."""
    eff_fs = max(MIN_READABLE_PX, float(font_size))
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
        cell.margin_left = px(8)
        cell.margin_right = px(6)
        cell.margin_top = px(3)
        cell.margin_bottom = px(3)
        _set_cell_borders(cell, C["navy"])
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = str(h_txt)
        r.font.size = Pt(eff_fs * 0.75)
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
            cell.margin_left = px(8)
            cell.margin_right = px(6)
            cell.margin_top = px(3)
            cell.margin_bottom = px(3)
            _set_cell_borders(cell, C["rule"])
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.size = Pt(eff_fs * 0.75)
            is_bold = (bold_first_col and ci == 0) or (bold_last_col and ci == n_cols - 1)
            r.font.bold = is_bold
            r.font.color.rgb = rgb(C["navy"] if (ci == 0 and bold_first_col) else (C["ink"] if is_bold else C["muted"]))
            _set_font_all_scripts(r.font, FONT)
    return shape


def _fix_positive_chart_ax_ids(chart) -> None:
    _charts.fix_positive_chart_ax_ids(chart)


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
    highlight_index: int | list[int] | None = None,
    highlight_color: str | None = None,
    value_format: str | None = None,
    theme: str = "light",
    y_title: str | None = None,
):
    """Native clustered column or horizontal bar chart with optional spotlight highlight_index."""
    return _charts.add_vi_bar_chart(
        slide, x=x, y=y, w=w, h=h, categories=categories, series=series, colors=C, font_name=FONT,
        title=title, horizontal=horizontal, show_values=show_values,
        highlight_index=highlight_index, highlight_color=highlight_color,
        value_format=value_format, theme=theme, y_title=y_title,
    )


def add_vi_stacked_bar_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    title: str | None = None,
    percent: bool = False,
    horizontal: bool = False,
    show_values: bool = True,
    value_format: str | None = None,
    theme: str = "light",
):
    """Native stacked or 100%-stacked column/bar chart."""
    return _charts.add_vi_stacked_bar_chart(
        slide, x=x, y=y, w=w, h=h, categories=categories, series=series, colors=C, font_name=FONT,
        title=title, percent=percent, horizontal=horizontal, show_values=show_values,
        value_format=value_format, theme=theme,
    )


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
    show_values: bool = False,
    value_format: str | None = None,
    theme: str = "light",
    y_title: str | None = None,
):
    """Native multi-series line chart with markers and IDRL palette."""
    return _charts.add_vi_line_chart(
        slide, x=x, y=y, w=w, h=h, categories=categories, series=series, colors=C, font_name=FONT,
        title=title, smooth=smooth, show_values=show_values, value_format=value_format,
        theme=theme, y_title=y_title,
    )


def add_vi_combo_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    bar_series: dict[str, list[float | int]],
    line_series: dict[str, list[float | int]],
    title: str | None = None,
    bar_format: str | None = None,
    line_format: str | None = None,
    show_bar_values: bool = True,
    show_line_values: bool = True,
    smooth: bool = True,
    theme: str = "light",
):
    """True native OOXML Dual-Axis Column + Line combo chart."""
    return _charts.add_vi_combo_chart(
        slide, x=x, y=y, w=w, h=h, categories=categories, bar_series=bar_series, line_series=line_series,
        colors=C, font_name=FONT, title=title, bar_format=bar_format, line_format=line_format,
        show_bar_values=show_bar_values, show_line_values=show_line_values, smooth=smooth, theme=theme,
    )


def add_vi_donut_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    values: list[float | int],
    title: str | None = None,
    center_metric: str | None = None,
    center_label: str | None = None,
    hole_size: int = 62,
    show_percent: bool = True,
    theme: str = "light",
    series_name: str = "占比",
):
    """Native Doughnut chart with optional centered hero KPI metric overlay."""
    return _charts.add_vi_donut_chart(
        slide, x=x, y=y, w=w, h=h, categories=categories, values=values, colors=C, font_name=FONT,
        title=title, center_metric=center_metric, center_label=center_label, hole_size=hole_size,
        show_percent=show_percent, theme=theme, series_name=series_name,
    )


def add_vi_radar_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    title: str | None = None,
    filled: bool = True,
    min_value: float = 0.0,
    max_value: float | None = None,
    theme: str = "light",
):
    """Native filled multi-series radar chart for benchmarks & model evaluation."""
    return _charts.add_vi_radar_chart(
        slide, x=x, y=y, w=w, h=h, categories=categories, series=series, colors=C, font_name=FONT,
        title=title, filled=filled, min_value=min_value, max_value=max_value, theme=theme,
    )


def add_vi_scatter_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    series: dict[str, list[tuple[float, float]]],
    title: str | None = None,
    with_lines: bool = False,
    x_title: str | None = None,
    y_title: str | None = None,
    show_values: bool = False,
    theme: str = "light",
):
    """Native XY Scatter chart (Pareto frontier / accuracy-vs-latency trade-off)."""
    return _charts.add_vi_scatter_chart(
        slide, x=x, y=y, w=w, h=h, series=series, colors=C, font_name=FONT,
        title=title, with_lines=with_lines, x_title=x_title, y_title=y_title,
        show_values=show_values, theme=theme,
    )


def add_vi_bubble_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    series: dict[str, list[tuple[float, float, float]]],
    title: str | None = None,
    x_title: str | None = None,
    y_title: str | None = None,
    theme: str = "light",
):
    """Native Bubble chart (ROI 4-quadrant / multi-variable portfolio comparison)."""
    return _charts.add_vi_bubble_chart(
        slide, x=x, y=y, w=w, h=h, series=series, colors=C, font_name=FONT,
        title=title, x_title=x_title, y_title=y_title, theme=theme,
    )


def add_vi_area_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    title: str | None = None,
    stacked: bool = False,
    value_format: str | None = None,
    theme: str = "light",
    y_title: str | None = None,
):
    """Native Area / Stacked Area trend chart."""
    return _charts.add_vi_area_chart(
        slide, x=x, y=y, w=w, h=h, categories=categories, series=series, colors=C, font_name=FONT,
        title=title, stacked=stacked, value_format=value_format, theme=theme, y_title=y_title,
    )


def add_vi_waterfall_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    steps: list[tuple[str, float, str]],
    title: str | None = None,
    value_format: str | None = None,
    theme: str = "light",
    y_title: str | None = None,
):
    """Cross-version compatible native Waterfall Bridge chart (Office 2016–365 & WPS safe)."""
    return _charts.add_vi_waterfall_chart(
        slide, x=x, y=y, w=w, h=h, steps=steps, colors=C, font_name=FONT,
        title=title, value_format=value_format, theme=theme, y_title=y_title,
    )


def render_vi_chart(slide, spec: dict[str, Any], *, x: float, y: float, w: float, h: float, theme: str = "light"):
    """Render any of the 8 supported native VI charts from a declarative `spec` dict."""
    return _charts.render_vi_chart(slide, spec, x=x, y=y, w=w, h=h, colors=C, font_name=FONT, theme=theme)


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
    motion: str | None = None,
):
    """Build a dark #203663 cover slide with mandatory reverse brand logo and 3 highlight cards."""
    s = add_blank_slide(prs)
    set_slide_bg(s, C["navy"])
    add_brand_logo(s, dark=True)
    add_watermark(s, 840, 146, 360, 240)
    text(s, f"{section}  /  01", 860, 44, 356, 28, size=TYPE["section"], color=C["cool"], bold=True, align="right", warn_overflow=False)
    rect(s, 64, 90, 1152, 1, C["darkRule"])
    badge(s, 64, 146, 280, 30, badge_text, C["cyan"], C["navy"], 14.0)
    text(s, title, 64, 192, 820, 66, size=TYPE["cover_title"], color=C["white"], bold=True, auto_fit=True)
    text(s, subtitle, 64, 268, 860, 56, size=19.0, color=C["cool"], line_spacing=1.24)
    rect(s, 64, 336, 72, 5, C["cyan"])

    beats: list[dict[str, Any]] = []
    for i, (h, d, icon_id) in enumerate(cards[:3]):
        b0 = len(s.shapes)
        x = 64 + i * 392
        panel(s, x, 384, 368, 232, C["darkCard"], C["darkRule"], 12)
        rect(s, x, 384, 368, 4, C["blue"] if i == 1 else C["cyan"])
        icon_tile(s, load_icon(icon_id, C["cyan"]), x + 20, 404, 36, "#17294d", C["darkRule"], 8)
        text(s, h, x + 66, 406, 284, 32, size=18.5, color=C["white"], bold=True, vertical_alignment="middle")
        text(s, d, x + 20, 456, 328, 146, size=15.5, color=C["cool"], line_spacing=1.24)
        beats.append({"shapes": list(s.shapes)[b0:], "effect": "float_up", "trigger": "auto", "stagger_ms": 150})

    text(s, footer_left, 64, 678, 960, 24, size=TYPE["footer"], color=C["cool"], warn_overflow=False)
    text(s, f"01 / {total}", 1120, 678, 96, 24, size=TYPE["footer"], color=C["cool"], align="right", warn_overflow=False)
    set_speaker_notes(s, notes)
    apply_entrance_beats(s, beats, mode=motion, transition="fade", transition_ms=450)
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
    motion: str | None = None,
):
    """Build a symmetric Dual-Pillar Overview Matrix (Left light panel vs Right dark #203663 panel)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left, motion=motion)

    b_left = len(s.shapes)
    panel(s, 64, 194, 564, 438, C["pale"], C["rule"], 12)
    rect(s, 64, 194, 564, 6, C["blue"])
    badge(s, 84, 210, 166, 28, left_badge, C["blue"], C["white"], 13.8)
    text(s, left_heading, 260, 210, 352, 28, size=18.0, color=C["navy"], bold=True, vertical_alignment="middle", auto_fit=True)
    for i, (icon_id, h, d) in enumerate(left_items[:4]):
        y = 250 + i * 78
        panel(s, 84, y, 524, 68, C["white"], C["rule"], 8)
        icon_tile(s, load_icon(icon_id, C["blue"]), 96, y + 15, 38, C["pale"], C["rule"], 8)
        text(s, h, 146, y + 8, 450, 24, size=16.5, color=C["navy"], bold=True)
        text(s, d, 146, y + 36, 450, 24, size=14.4, color=C["muted"])
    panel(s, 84, 566, 524, 50, C["accentBg"], C["blue"], 8, 1)
    text(s, left_footer, 98, 566, 496, 50, size=14.8, color=C["navy"], bold=True, vertical_alignment="middle", auto_fit=True)
    left_shps = list(s.shapes)[b_left:]

    b_right = len(s.shapes)
    panel(s, 652, 194, 564, 438, C["navy"], "none", 12)
    rect(s, 652, 194, 564, 6, C["cyan"])
    badge(s, 672, 210, 166, 28, right_badge, C["cyan"], C["navy"], 13.8)
    text(s, right_heading, 848, 210, 352, 28, size=18.0, color=C["white"], bold=True, vertical_alignment="middle", auto_fit=True)
    for i, (icon_id, h, d) in enumerate(right_items[:4]):
        y = 250 + i * 78
        panel(s, 672, y, 524, 68, C["darkCard"], C["darkRule"], 8)
        icon_tile(s, load_icon(icon_id, C["cyan"]), 684, y + 15, 38, "#1c3057", C["darkRule"], 8)
        text(s, h, 734, y + 8, 450, 24, size=16.5, color=C["white"], bold=True)
        text(s, d, 734, y + 36, 450, 24, size=14.4, color=C["cool"])
    panel(s, 672, 566, 524, 50, C["blue"], "none", 8)
    text(s, right_footer, 686, 566, 496, 50, size=14.8, color=C["white"], bold=True, vertical_alignment="middle", auto_fit=True)
    right_shps = list(s.shapes)[b_right:]

    foot(s, takeaway)
    apply_entrance_beats(
        s,
        [
            {"shapes": left_shps, "effect": "fade", "trigger": "auto"},
            {"shapes": right_shps, "effect": "float_up", "trigger": "click", "stagger_ms": 180},
        ],
        mode=motion,
        transition="fade",
    )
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
    motion: str | None = None,
):
    """Build a native editable 4-layer architecture stack (evolution bar + 4 stacked tiers)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left, motion=motion)

    step_styles = [(C["pale"], C["navy"], C["rule"]), (C["blue"], C["white"], "none"), (C["navy"], C["white"], "none")]
    for i, lbl in enumerate(evolution_steps[:3]):
        bg, fg, bd = step_styles[i]
        x = 64 + i * 394
        panel(s, x, 192, 364, 34, bg, bd, 8)
        text(s, lbl, x + 8, 192, 348, 34, size=14.8, color=fg, bold=True, align="center", vertical_alignment="middle", auto_fit=True)
        if i < 2:
            text(s, "→", x + 366, 192, 26, 34, size=20, color=C["blue"], bold=True, align="center", vertical_alignment="middle", warn_overflow=False)

    layer_ys = [238, 338, 438, 538]
    layer_hs = [88, 90, 88, 88]
    tier_shapes: list[list[Any]] = []
    for li, layer in enumerate(layers[:4]):
        b0 = len(s.shapes)
        ly, lh = layer_ys[li], layer_hs[li]
        dark = bool(layer.get("dark", li == 1))
        panel(s, 64, ly, 1152, lh, C["navy"] if dark else C["pale"], "none" if dark else C["rule"], 12)
        badge(s, 496, ly - 10, 288, 24, layer["pill"], C["blue"] if dark else C["navy"], C["white"], 13.5)
        for ci, (h, d, icon_id) in enumerate(layer["cards"][:3]):
            cx = 82 + ci * 380
            cy = ly + 18
            panel(s, cx, cy, 356, lh - 26, C["darkCard"] if dark else C["white"], C["darkRule"] if dark else C["rule"], 8)
            icon_tile(s, load_icon(icon_id, C["cyan"] if dark else C["blue"]), cx + 12, cy + 13, 34, "#17294d" if dark else C["pale"], C["darkRule"] if dark else C["rule"], 7)
            text(s, h, cx + 56, cy + 6, 290, 24, size=16.0, color=C["white"] if dark else C["navy"], bold=True, auto_fit=True)
            text(s, d, cx + 56, cy + 33, 290, 24, size=14.0, color=C["cool"] if dark else C["muted"], auto_fit=True)
            if dark and ci < 2:
                text(s, "→", cx + 357, cy + 16, 22, 28, size=18, color=C["cyan"], bold=True, align="center", vertical_alignment="middle", warn_overflow=False)
        if li < 3:
            text(s, "↓", 260, ly + lh - 3, 24, 16, size=14, color=C["navy"], bold=True, align="center", warn_overflow=False, allow_small=True)
            text(s, "↓", 996, ly + lh - 3, 24, 16, size=14, color=C["navy"], bold=True, align="center", warn_overflow=False, allow_small=True)
        tier_shapes.append(list(s.shapes)[b0:])

    foot(s, takeaway)
    # 3 crisp story beats (bottom foundation -> dark core engine -> top delivery tier)
    beats: list[dict[str, Any]] = []
    if len(tier_shapes) >= 4:
        beats = [
            {"shapes": tier_shapes[2] + tier_shapes[3], "effect": "fade", "trigger": "auto"},
            {"shapes": tier_shapes[1], "effect": "wipe", "direction": "left", "trigger": "click", "stagger_ms": 160},
            {"shapes": tier_shapes[0], "effect": "float_up", "trigger": "click", "stagger_ms": 160},
        ]
    elif tier_shapes:
        beats = [{"shapes": shps, "effect": "fade", "trigger": "auto" if idx == 0 else "click"} for idx, shps in enumerate(tier_shapes)]
    apply_entrance_beats(s, beats, mode=motion, transition="fade")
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
    motion: str | None = None,
):
    """Build a Quantified Impact Bento slide (4 KPI cards + native editable comparison table + dark right panel)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left, motion=motion)

    beats: list[dict[str, Any]] = []
    for i, k in enumerate(kpis[:4]):
        b0 = len(s.shapes)
        dark = bool(k.get("dark", i == 3))
        bar = k.get("bar", C["cyan"] if dark else C["blue"])
        tbg = k.get("tag_bg", C["cyan"] if dark else bar)
        tfg = k.get("tag_fg", C["navy"] if dark else C["white"])
        ic = load_icon(k["icon"], C["cyan"] if dark else bar) if k.get("icon") else None
        kpi_card(s, x=64 + i * 292, y=190, tag=k["tag"], metric=k["metric"], sub=k["sub"], dark=dark, bar=bar, tag_bg=tbg, tag_fg=tfg, icon_svg=ic)
        beats.append({"shapes": list(s.shapes)[b0:], "effect": "float_up", "trigger": "auto", "stagger_ms": 110})

    b_tbl = len(s.shapes)
    panel(s, 64, 318, 708, 316, C["pale"], C["rule"], 12)
    rect(s, 64, 318, 708, 4, C["blue"])
    badge(s, 80, 328, 264, 24, table_badge, C["navy"], C["white"], 13.5)
    add_vi_table(
        s,
        x=78,
        y=358,
        w=680,
        h=266,
        headers=table_headers,
        rows=table_rows,
        col_widths=[1.08, 1.82, 2.9],
        font_size=14.2,
        bold_first_col=True,
        bold_last_col=True,
    )
    beats.append({"shapes": list(s.shapes)[b_tbl:], "effect": "fade", "trigger": "auto", "stagger_ms": 140})

    b_sci = len(s.shapes)
    panel(s, 788, 318, 428, 316, C["navy"], "none", 12)
    rect(s, 788, 318, 428, 4, C["cyan"])
    icon_tile(s, load_icon("zap", C["cyan"]), 804, 327, 26, C["darkCard"], C["darkRule"], 6)
    badge(s, 838, 328, 204, 24, right_badge, C["cyan"], C["navy"], 13.5)
    accent_cycle = [C["cyan"], "#8eb2df", "#67d5a8", "#f0c36d"]
    for i, (h, d, *rest) in enumerate(right_cards[:4]):
        bar_c = rest[0] if rest else accent_cycle[i % len(accent_cycle)]
        y = 359 + i * 67
        panel(s, 804, y, 396, 60, C["darkCard"], C["darkRule"], 8)
        rect(s, 804, y, 4, 60, bar_c)
        text(s, h, 818, y + 4, 374, 22, size=15.0, color=C["white"], bold=True)
        text(s, d, 818, y + 26, 374, 32, size=14.0, color=C["cool"], line_spacing=1.14, auto_fit=True)
    beats.append({"shapes": list(s.shapes)[b_sci:], "effect": "fade", "trigger": "auto", "stagger_ms": 140})

    foot(s, takeaway)
    apply_entrance_beats(s, beats, mode=motion, transition="fade")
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
    motion: str | None = None,
):
    """Build a Sober Reflection + Security Guardrails slide (2x2 bottlenecks + dark right L1/L2/L3 card)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left, motion=motion)

    b_left = len(s.shapes)
    accents = [C["blue"], C["navy"], C["cyan"], C["success"]]
    for i, item in enumerate(bottlenecks[:4]):
        col, row = i % 2, i // 2
        x, y = 64 + col * 370, 194 + row * 222
        acc = item.get("accent", accents[i])
        panel(s, x, y, 354, 210, C["pale"], C["rule"], 12)
        rect(s, x, y, 354, 5, acc)
        badge(s, x + 16, y + 12, 134, 24, item["num"], C["white"], C["navy"] if acc == C["cyan"] else acc, 13.5)
        if item.get("icon"):
            icon_tile(s, load_icon(item["icon"], C["navy"] if acc == C["cyan"] else acc), x + 310, y + 11, 28, C["white"], C["rule"], 7)
        text(s, item["title"], x + 16, y + 40, 322, 26, size=17.5, color=C["navy"], bold=True)
        text(s, item["pain"], x + 16, y + 70, 322, 50, size=14.4, color=C["muted"], line_spacing=1.20)
        panel(s, x + 16, y + 126, 322, 72, C["white"], acc, 8, 1.1)
        text(s, item["fix"], x + 26, y + 132, 302, 60, size=14.4, color=C["ink"], line_spacing=1.20)
    left_shps = list(s.shapes)[b_left:]

    b_right = len(s.shapes)
    panel(s, 808, 194, 408, 432, C["navy"], "none", 12)
    rect(s, 808, 194, 408, 5, C["cyan"])
    icon_tile(s, load_icon("shield-check", C["cyan"]), 826, 210, 30, C["darkCard"], C["darkRule"], 8)
    badge(s, 864, 212, 206, 26, guardrail_badge, C["cyan"], C["navy"], 13.5)
    text(s, guardrail_title, 826, 248, 372, 28, size=19.5, color=C["white"], bold=True)

    panel(s, 826, 282, 372, 76, C["darkCard"], C["darkRule"], 8)
    text(s, principle_title, 840, 288, 344, 22, size=14.8, color=C["cyan"], bold=True)
    text(s, principle_body, 840, 312, 344, 42, size=14.0, color=C["cool"], line_spacing=1.18)

    for i, (lvl, desc, bar_col) in enumerate(tiers[:3]):
        y = 368 + i * 82
        panel(s, 826, y, 372, 72, "#17294d", C["darkRule"], 8)
        rect(s, 826, y, 5, 72, bar_col)
        text(s, lvl, 842, y + 6, 344, 22, size=15.5, color=C["white"], bold=True)
        text(s, desc, 842, y + 30, 344, 38, size=14.0, color=C["cool"], line_spacing=1.18)
    right_shps = list(s.shapes)[b_right:]

    foot(s, takeaway)
    apply_entrance_beats(
        s,
        [
            {"shapes": left_shps, "effect": "fade", "trigger": "auto"},
            {"shapes": right_shps, "effect": "float_up", "trigger": "click", "stagger_ms": 180},
        ],
        mode=motion,
        transition="fade",
    )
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
    motion: str | None = None,
):
    """Build a dark #203663 3-horizon closing roadmap slide with mandatory reverse brand logo."""
    s = add_blank_slide(prs)
    set_slide_bg(s, C["navy"])
    add_brand_logo(s, dark=True)
    text(s, f"{section}  /  {slide_num:02d}", 860, 44, 356, 28, size=TYPE["section"], color=C["cool"], bold=True, align="right", warn_overflow=False)
    rect(s, 64, 90, 1152, 1, C["darkRule"])
    text(s, title, 64, 102, 1152, 50, size=TYPE["title"], color=C["white"], bold=True, auto_fit=True, warn_overflow=False)
    text(s, sub, 64, 154, 1152, 30, size=TYPE["subtitle"], color=C["cool"], auto_fit=True, warn_overflow=False)

    beats: list[dict[str, Any]] = []
    for i, m in enumerate(horizons[:3]):
        b0 = len(s.shapes)
        x = 64 + i * 392
        is_mid = i == 1
        panel(s, x, 198, 368, 214, C["blue"] if is_mid else C["darkCard"], "none" if is_mid else C["darkRule"], 14)
        badge(s, x + 22, 214, 186, 28, m["badge"], C["cyan"], C["navy"], 13.8)
        text(s, m["title"], x + 22, 250, 324, 34, size=23.0, color=C["white"], bold=True)
        text(s, m["bullets"], x + 22, 292, 324, 110, size=15.5, color=C["white"] if is_mid else C["cool"], line_spacing=1.22, spacing_after=5)
        beats.append({"shapes": list(s.shapes)[b0:], "effect": "float_up", "trigger": "auto", "stagger_ms": 140})

    b_comm = len(s.shapes)
    rect(s, 64, 428, 1152, 1, C["darkRule"])
    text(s, commitments_title, 64, 442, 1152, 28, size=18.5, color=C["cyan"], bold=True)
    for i, (icon_id, h, d) in enumerate(commitments[:3]):
        x = 64 + i * 392
        icon_tile(s, load_icon(icon_id, C["cyan"]), x, 480, 28, C["darkCard"], C["darkRule"], 7)
        text(s, h, x + 38, 480, 330, 28, size=16.5, color=C["white"], bold=True, vertical_alignment="middle")
        text(s, d, x, 514, 368, 76, size=14.6, color=C["cool"], line_spacing=1.22)

    text(s, closing_line, 64, 606, 700, 32, size=20.5, color=C["white"], bold=True, auto_fit=True)
    text(s, motto, 772, 612, 444, 24, size=14.0, color=C["cool"], align="right", warn_overflow=False)
    beats.append({"shapes": list(s.shapes)[b_comm:], "effect": "fade", "trigger": "auto", "stagger_ms": 160})

    text(s, footer_left, 64, 678, 960, 24, size=TYPE["footer"], color=C["cool"], warn_overflow=False)
    text(s, f"{slide_num:02d} / {total}", 1120, 678, 96, 24, size=TYPE["footer"], color=C["cool"], align="right", warn_overflow=False)
    set_speaker_notes(s, notes)
    apply_entrance_beats(s, beats, mode=motion, transition="fade")
    return s


# =========================================================================
# Chart-First Declarative Executive Builders (v1.4 + v1.5 Motion)
# =========================================================================


def build_chart_insight_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    chart_badge: str,
    chart: dict[str, Any],
    hero_badge: str,
    hero_metric: str,
    hero_desc: str,
    insights: list[tuple[str, str, str]],
    takeaway: str,
    chart_caption: str = "",
    chart_dark: bool = False,
    section: str = "INSIGHT",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
    motion: str | None = None,
):
    """Chart-First Slide: Left 62% native editable chart + Right 38% dark hero conclusion + 2–3 insight cards."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left, motion=motion)

    # Beat 1 (auto): Left 62% chart panel
    b_chart = len(s.shapes)
    panel_fill = C["navy"] if chart_dark else C["pale"]
    panel_line = "none" if chart_dark else C["rule"]
    panel(s, 64, 194, 710, 438, panel_fill, panel_line, 12)
    rect(s, 64, 194, 710, 5, C["cyan"] if chart_dark else C["blue"])
    badge(s, 82, 208, min(320, max(210, len(chart_badge) * 16 + 32)), 26, chart_badge, C["cyan"] if chart_dark else C["navy"], C["navy"] if chart_dark else C["white"], 13.8)
    chart_h = 342 if chart_caption else 376
    render_vi_chart(s, chart, x=78, y=242, w=682, h=chart_h, theme="dark" if chart_dark else "light")
    if chart_caption:
        text(s, chart_caption, 84, 594, 670, 28, size=14.0, color=C["cool"] if chart_dark else C["muted"], auto_fit=True)
    chart_shps = list(s.shapes)[b_chart:]

    # Beat 2 (click in hybrid/click): Right 38% hero conclusion card
    b_hero = len(s.shapes)
    rx, rw = 792, 424
    panel(s, rx, 194, rw, 146, C["navy"], "none", 12)
    rect(s, rx, 194, rw, 5, C["cyan"])
    badge(s, rx + 18, 210, 176, 24, hero_badge, C["cyan"], C["navy"], 13.5)
    text(s, hero_metric, rx + 18, 242, rw - 36, 40, size=28.0, color=C["white"], bold=True, auto_fit=True)
    text(s, hero_desc, rx + 18, 286, rw - 36, 46, size=14.4, color=C["cool"], line_spacing=1.18, auto_fit=True)
    hero_shps = list(s.shapes)[b_hero:]

    # Beat 3 (click in hybrid/click): Right insight stack
    b_ins = len(s.shapes)
    items = insights[:3]
    n_ins = max(1, len(items))
    avail_h = 278
    gap = 12
    card_h = (avail_h - gap * (n_ins - 1)) / n_ins
    accents = [C["blue"], C["success"], C["cyan"]]
    for i, (icon_id, h_txt, d_txt) in enumerate(items):
        cy = 354 + i * (card_h + gap)
        acc = accents[i % len(accents)]
        panel(s, rx, cy, rw, card_h, C["pale"], C["rule"], 10)
        rect(s, rx, cy, 5, card_h, acc)
        icon_tile(s, load_icon(icon_id, acc if acc != C["cyan"] else C["navy"]), rx + 16, cy + (card_h - 34) / 2.0, 34, C["white"], C["rule"], 7)
        text(s, h_txt, rx + 62, cy + 10, rw - 76, 24, size=16.0, color=C["navy"], bold=True, auto_fit=True)
        text(s, d_txt, rx + 62, cy + 36, rw - 76, max(36, card_h - 44), size=14.0, color=C["muted"], line_spacing=1.16, auto_fit=True)
    ins_shps = list(s.shapes)[b_ins:]

    foot(s, takeaway)
    apply_entrance_beats(
        s,
        [
            {"shapes": chart_shps, "effect": "fade", "trigger": "auto", "chart_build": _chart_build_hint(chart)},
            {"shapes": hero_shps, "effect": "float_up", "trigger": "click", "stagger_ms": 160},
            {"shapes": ins_shps, "effect": "float_up", "trigger": "click", "stagger_ms": 160},
        ],
        mode=motion,
        transition="fade",
    )
    return s


def build_dual_chart_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    left_badge: str,
    left_chart: dict[str, Any],
    left_caption: str,
    right_badge: str,
    right_chart: dict[str, Any],
    right_caption: str,
    takeaway: str,
    left_dark: bool = False,
    right_dark: bool = False,
    section: str = "ANALYTICS",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
    motion: str | None = None,
):
    """Chart-First Slide: Side-by-side dual native editable charts (independently Light or Dark themed)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left, motion=motion)

    cols = [
        (64, left_badge, left_chart, left_caption, left_dark, C["blue"]),
        (650, right_badge, right_chart, right_caption, right_dark, C["cyan"]),
    ]
    col_beats: list[dict[str, Any]] = []
    for ci, (x, b_txt, ch_spec, cap, is_dark, accent) in enumerate(cols):
        b0 = len(s.shapes)
        panel(s, x, 194, 566, 438, C["navy"] if is_dark else C["pale"], "none" if is_dark else C["rule"], 12)
        rect(s, x, 194, 566, 5, C["cyan"] if is_dark else accent)
        bw = min(340, max(200, len(b_txt) * 15 + 36))
        badge(s, x + 18, 208, bw, 26, b_txt, C["cyan"] if is_dark else C["navy"], C["navy"] if is_dark else C["white"], 13.8)
        render_vi_chart(s, ch_spec, x=x + 14, y=242, w=538, h=332, theme="dark" if is_dark else "light")
        cap_bg = C["darkCard"] if is_dark else C["white"]
        cap_bd = C["darkRule"] if is_dark else C["rule"]
        panel(s, x + 16, 582, 534, 38, cap_bg, cap_bd, 8)
        text(s, cap, x + 28, 582, 510, 38, size=14.2, color=C["white"] if is_dark else C["ink"], bold=True, vertical_alignment="middle", auto_fit=True)
        col_beats.append(
            {
                "shapes": list(s.shapes)[b0:],
                "effect": "fade" if ci == 0 else "float_up",
                "trigger": "auto" if ci == 0 else "click",
                "stagger_ms": 180,
                "chart_build": _chart_build_hint(ch_spec),
            }
        )

    foot(s, takeaway)
    apply_entrance_beats(s, col_beats, mode=motion, transition="fade")
    return s


def build_kpi_chart_dashboard_slide(
    prs: Presentation,
    *,
    slide_num: int,
    total: int,
    title: str,
    sub: str,
    kpis: list[dict[str, Any]],
    left_badge: str,
    left_chart: dict[str, Any],
    right_badge: str,
    right_chart: dict[str, Any],
    takeaway: str,
    left_dark: bool = False,
    right_dark: bool = True,
    section: str = "DASHBOARD",
    notes: str = "",
    footer_left: str = DEFAULT_FOOTER,
    motion: str | None = None,
):
    """Executive Cockpit: Top 4 KPI cards + Bottom Left main native chart (61%) + Right secondary chart (39%)."""
    s = add_blank_slide(prs)
    style_slide(s, slide_num=slide_num, total=total, section=section, title=title, sub=sub, notes=notes, footer_left=footer_left, motion=motion)

    beats: list[dict[str, Any]] = []
    for i, k in enumerate(kpis[:4]):
        b0 = len(s.shapes)
        dark = bool(k.get("dark", i == 3))
        bar = k.get("bar", C["cyan"] if dark else C["blue"])
        tbg = k.get("tag_bg", C["cyan"] if dark else bar)
        tfg = k.get("tag_fg", C["navy"] if dark else C["white"])
        ic = load_icon(k["icon"], C["cyan"] if dark else bar) if k.get("icon") else None
        kpi_card(s, x=64 + i * 292, y=190, tag=k["tag"], metric=k["metric"], sub=k["sub"], dark=dark, bar=bar, tag_bg=tbg, tag_fg=tfg, icon_svg=ic)
        beats.append({"shapes": list(s.shapes)[b0:], "effect": "float_up", "trigger": "auto", "stagger_ms": 110})

    # Bottom Left (696px)
    b_l = len(s.shapes)
    panel(s, 64, 318, 696, 316, C["navy"] if left_dark else C["pale"], "none" if left_dark else C["rule"], 12)
    rect(s, 64, 318, 696, 4, C["cyan"] if left_dark else C["blue"])
    badge(s, 80, 328, min(320, max(210, len(left_badge) * 15 + 32)), 24, left_badge, C["cyan"] if left_dark else C["navy"], C["navy"] if left_dark else C["white"], 13.5)
    render_vi_chart(s, left_chart, x=76, y=358, w=672, h=268, theme="dark" if left_dark else "light")
    beats.append({"shapes": list(s.shapes)[b_l:], "effect": "fade", "trigger": "auto", "stagger_ms": 140, "chart_build": _chart_build_hint(left_chart)})

    # Bottom Right (440px)
    b_r = len(s.shapes)
    panel(s, 776, 318, 440, 316, C["navy"] if right_dark else C["pale"], "none" if right_dark else C["rule"], 12)
    rect(s, 776, 318, 440, 4, C["cyan"] if right_dark else C["blue"])
    badge(s, 792, 328, min(320, max(200, len(right_badge) * 15 + 32)), 24, right_badge, C["cyan"] if right_dark else C["navy"], C["navy"] if right_dark else C["white"], 13.5)
    render_vi_chart(s, right_chart, x=788, y=358, w=416, h=268, theme="dark" if right_dark else "light")
    beats.append({"shapes": list(s.shapes)[b_r:], "effect": "fade", "trigger": "auto", "stagger_ms": 140, "chart_build": _chart_build_hint(right_chart)})

    foot(s, takeaway)
    apply_entrance_beats(s, beats, mode=motion, transition="fade")
    return s


def save_deck(prs: Presentation, out_path: Path | str) -> Path:
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out
