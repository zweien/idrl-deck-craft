"""Native editable PowerPoint (<c:chart>) visualization engine for IDRL VI (python-pptx + OOXML).

All 8 chart types produce 100% native PowerPoint / WPS charts backed by embedded Excel sheets
(double-click in PowerPoint or WPS to edit numbers live) with:
- Light (#ffffff / #f5f8fc) and Dark (#203663 / #2a4475) theme presets
- Automatic unsigned <c:axId>/<c:crossAx> sanitization for strict OpenXML / .NET / WPS fidelity
- Microsoft YaHei all-script typography (>= 10.5pt) & clean borderless consulting aesthetics

Supported charts:
1. add_vi_bar_chart()         — Column or horizontal bar with optional highlight_index spotlight
2. add_vi_stacked_bar_chart() — Stacked or 100% stacked column/bar with centered data labels
3. add_vi_line_chart()        — Smooth/straight multi-series line chart with markers & values
4. add_vi_combo_chart()       — True dual-axis Column + Line combo chart (shared Excel sheet)
5. add_vi_donut_chart()       — Doughnut chart with optional center hero KPI metric overlay
6. add_vi_radar_chart()       — Semi-transparent filled multi-series radar benchmark chart
7. add_vi_scatter_chart() &
   add_vi_bubble_chart()      — XY scatter (Pareto frontier) & Bubble (ROI quadrant) charts
8. add_vi_area_chart()        — Semi-transparent area / stacked-area trend chart
9. add_vi_waterfall_chart()   — 100% Office 2016–365 / WPS compatible bridge waterfall chart
"""

from __future__ import annotations

from typing import Any

from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Pt


def _px(value: float) -> Emu:
    return Emu(int(round(value * 9525)))


def _rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_font_all_scripts(font_obj: Any, typeface: str) -> None:
    font_obj.name = typeface
    rpr = font_obj._element
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = parse_xml(f'<{tag} {nsdecls("a")} typeface="{typeface}"/>')
            rpr.append(el)
        else:
            el.set("typeface", typeface)


def _theme_cfg(theme: str, colors: dict[str, str]) -> dict[str, Any]:
    if theme == "dark":
        return {
            "palette": [colors["cyan"], "#8eb2df", "#67d5a8", "#f0c36d", "#f08a8e"],
            "muted_bar": "#425f8f",
            "highlight_bar": colors["cyan"],
            "text": "#e6effa",
            "muted_text": colors["cool"],
            "grid": colors["darkRule"],
            "axis_line": "#526f9e",
            "title": colors["white"],
            "label_on_fill": colors["white"],
            "separator": colors["navy"],
            "positive": "#67d5a8",
            "negative": "#f08a8e",
            "total": colors["cyan"],
        }
    return {
        "palette": [colors["chart1"], colors["chart2"], colors["chart3"], colors["chart4"], colors["chart5"]],
        "muted_bar": "#bdd0e6",
        "highlight_bar": colors["blue"],
        "text": colors["ink"],
        "muted_text": colors["muted"],
        "grid": colors["rule"],
        "axis_line": "#c5d3e3",
        "title": colors["navy"],
        "label_on_fill": colors["white"],
        "separator": colors["white"],
        "positive": colors["success"],
        "negative": colors["danger"],
        "total": colors["navy"],
    }


def fix_positive_chart_ax_ids(chart) -> None:
    """Remap python-pptx's signed negative <c:axId>/<c:crossAx> values to OOXML unsigned ints."""
    chart_space = chart._chartSpace
    remap: dict[str, str] = {}
    used: set[int] = set()
    for tag in ("c:axId", "c:crossAx"):
        for el in chart_space.findall(f".//{qn(tag)}"):
            val = el.get("val", "")
            if val.isdigit():
                used.add(int(val))
    next_id = 100001
    for tag in ("c:axId", "c:crossAx"):
        for el in chart_space.findall(f".//{qn(tag)}"):
            val = el.get("val", "")
            if val.startswith("-") or not val.isdigit():
                if val not in remap:
                    while next_id in used:
                        next_id += 1
                    remap[val] = str(next_id)
                    used.add(next_id)
                    next_id += 1
                el.set("val", remap[val])


def _set_clean_chart_backgrounds(chart) -> None:
    """Remove ugly default PowerPoint chart outer border & plot-area fill so charts blend into panels."""
    cs = chart._chartSpace
    old_sp = cs.find(qn("c:spPr"))
    if old_sp is not None:
        cs.remove(old_sp)
    cs.append(parse_xml(f'<c:spPr {nsdecls("c", "a")}><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'))

    plot_area = cs.find(f".//{qn('c:plotArea')}")
    if plot_area is not None:
        old_pa_sp = plot_area.find(qn("c:spPr"))
        if old_pa_sp is not None:
            plot_area.remove(old_pa_sp)
        plot_area.append(parse_xml(f'<c:spPr {nsdecls("c", "a")}><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'))


def _ensure_txpr_font(parent_el, font_name: str, pt_size: float, hex_color: str, bold: bool = False) -> None:
    """Attach clean <c:txPr> with explicit Microsoft YaHei <a:latin>/<a:ea>/<a:cs> to an axis/legend/dLbls."""
    old = parent_el.find(qn("c:txPr"))
    if old is not None:
        parent_el.remove(old)
    sz = int(round(pt_size * 100))
    b_attr = ' b="1"' if bold else ""
    col = hex_color.lstrip("#").upper()
    txpr = parse_xml(
        f'<c:txPr {nsdecls("c", "a")}>'
        f'<a:bodyPr/><a:lstStyle/>'
        f'<a:p><a:pPr><a:defRPr sz="{sz}"{b_attr}>'
        f'<a:solidFill><a:srgbClr val="{col}"/></a:solidFill>'
        f'<a:latin typeface="{font_name}"/><a:ea typeface="{font_name}"/><a:cs typeface="{font_name}"/>'
        f'</a:defRPr></a:pPr><a:endParaRPr lang="zh-CN"/></a:p>'
        f'</c:txPr>'
    )
    parent_el.append(txpr)


def _set_series_solid_fill(ser, hex_color: str, alpha_pct: int | None = None, border_hex: str | None = None, border_pt: float = 0.0) -> None:
    """Set series fill color with optional OOXML alpha transparency (0..100%) and optional stroke."""
    ser_el = ser._element
    old_sp = ser_el.find(qn("c:spPr"))
    if old_sp is not None:
        ser_el.remove(old_sp)
    col = hex_color.lstrip("#").upper()
    alpha_xml = f'<a:alpha val="{int(alpha_pct * 1000)}"/>' if alpha_pct is not None else ""
    if border_hex and border_pt > 0:
        bcol = border_hex.lstrip("#").upper()
        bw = int(round(border_pt * 12700))
        ln_xml = f'<a:ln w="{bw}"><a:solidFill><a:srgbClr val="{bcol}"/></a:solidFill></a:ln>'
    else:
        ln_xml = '<a:ln><a:noFill/></a:ln>'
    sp = parse_xml(
        f'<c:spPr {nsdecls("c", "a")}>'
        f'<a:solidFill><a:srgbClr val="{col}">{alpha_xml}</a:srgbClr></a:solidFill>'
        f'{ln_xml}'
        f'</c:spPr>'
    )
    ser_el.append(sp)


def _set_point_color(ser, pt_idx: int, hex_color: str, border_hex: str | None = None, border_pt: float = 0.0) -> None:
    """Color an individual data point (<c:dPt>) inside a series (used for highlight_index, donut slices, waterfall)."""
    ser_el = ser._element
    col = hex_color.lstrip("#").upper()
    if border_hex and border_pt > 0:
        bcol = border_hex.lstrip("#").upper()
        bw = int(round(border_pt * 12700))
        ln_xml = f'<a:ln w="{bw}"><a:solidFill><a:srgbClr val="{bcol}"/></a:solidFill></a:ln>'
    else:
        ln_xml = '<a:ln><a:noFill/></a:ln>'
    dpt = parse_xml(
        f'<c:dPt {nsdecls("c", "a")}>'
        f'<c:idx val="{pt_idx}"/>'
        f'<c:bubble3D val="0"/>'
        f'<c:spPr><a:solidFill><a:srgbClr val="{col}"/></a:solidFill>{ln_xml}</c:spPr>'
        f'</c:dPt>'
    )
    # Insert <c:dPt> before <c:dLbls>/<c:cat>/<c:val>/<c:spPr> to satisfy strict CT_BarSer/CT_PieSer ordering
    insert_before = None
    for tag in ("c:dLbls", "c:trendline", "c:errBars", "c:cat", "c:val", "c:xVal", "c:yVal", "c:extLst"):
        el = ser_el.find(qn(tag))
        if el is not None:
            insert_before = el
            break
    if insert_before is not None:
        ser_el.insert(list(ser_el).index(insert_before), dpt)
    else:
        ser_el.append(dpt)


def _style_chart_common(
    chart,
    *,
    title: str | None,
    series_count: int,
    font_name: str,
    colors: dict[str, str],
    theme: str = "light",
    show_legend: bool | None = None,
    legend_pos: XL_LEGEND_POSITION = XL_LEGEND_POSITION.TOP,
    value_format: str | None = None,
    y_title: str | None = None,
    x_title: str | None = None,
    hide_val_axis: bool = False,
) -> dict[str, Any]:
    cfg = _theme_cfg(theme, colors)
    fix_positive_chart_ax_ids(chart)
    _set_clean_chart_backgrounds(chart)

    chart.font.name = font_name
    chart.font.size = Pt(11.0)
    chart.font.color.rgb = _rgb(cfg["muted_text"])

    if title:
        chart.has_title = True
        tf = chart.chart_title.text_frame
        tf.text = title
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.size = Pt(13.0)
                r.font.bold = True
                r.font.color.rgb = _rgb(cfg["title"])
                _set_font_all_scripts(r.font, font_name)
    else:
        chart.has_title = False

    want_legend = (series_count > 1) if show_legend is None else show_legend
    if want_legend:
        chart.has_legend = True
        chart.legend.position = legend_pos
        chart.legend.include_in_layout = False  # Emits <c:overlay val="0"/> so legend NEVER overlaps plot area!
        _ensure_txpr_font(chart.legend._element, font_name, 10.5, cfg["text"], bold=False)
    else:
        chart.has_legend = False

    try:
        cat_ax = chart.category_axis
        _ensure_txpr_font(cat_ax._element, font_name, 10.5, cfg["muted_text"])
        cat_ax.format.line.color.rgb = _rgb(cfg["axis_line"])
        if x_title:
            cat_ax.has_title = True
            cat_ax.axis_title.text_frame.text = x_title
            for p in cat_ax.axis_title.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(10.5)
                    r.font.color.rgb = _rgb(cfg["muted_text"])
                    _set_font_all_scripts(r.font, font_name)
    except Exception:
        pass

    try:
        val_ax = chart.value_axis
        if hide_val_axis:
            val_ax.visible = False
            val_ax.has_major_gridlines = False
            del_el = val_ax._element.find(qn("c:delete"))
            if del_el is not None:
                del_el.set("val", "1")
            else:
                val_ax._element.append(parse_xml(f'<c:delete {nsdecls("c")} val="1"/>'))
        else:
            _ensure_txpr_font(val_ax._element, font_name, 10.5, cfg["muted_text"])
            val_ax.major_gridlines.format.line.color.rgb = _rgb(cfg["grid"])
            val_ax.format.line.fill.background()
            if value_format:
                val_ax.tick_labels.number_format = value_format
            if y_title:
                val_ax.has_title = True
                val_ax.axis_title.text_frame.text = y_title
                for p in val_ax.axis_title.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(10.5)
                        r.font.color.rgb = _rgb(cfg["muted_text"])
                        _set_font_all_scripts(r.font, font_name)
    except Exception:
        pass

    return cfg


# =========================================================================
# 1. Column / Horizontal Bar Chart (with Spotlight Highlight Support)
# =========================================================================


def add_vi_bar_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    colors: dict[str, str],
    font_name: str,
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
    data = CategoryChartData()
    data.categories = categories
    for name, vals in series.items():
        data.add_series(name, vals)

    chart_type = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
    chart = slide.shapes.add_chart(chart_type, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(series),
        font_name=font_name,
        colors=colors,
        theme=theme,
        value_format=value_format,
        y_title=y_title,
        hide_val_axis=horizontal and show_values,
    )

    plot = chart.plots[0]
    plot.gap_width = 72
    plot.has_data_labels = show_values
    if show_values:
        dl = plot.data_labels
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        if value_format:
            dl.number_format = value_format
        _ensure_txpr_font(dl._element, font_name, 10.5, cfg["title"], bold=True)

    hl_set: set[int] = set()
    if isinstance(highlight_index, int):
        hl_set = {highlight_index}
    elif isinstance(highlight_index, (list, tuple, set)):
        hl_set = {int(i) for i in highlight_index}

    for idx, ser in enumerate(chart.series):
        if len(series) == 1 and hl_set:
            _set_series_solid_fill(ser, cfg["muted_bar"])
            spot_col = highlight_color or cfg["highlight_bar"]
            for ci in range(len(categories)):
                _set_point_color(ser, ci, spot_col if ci in hl_set else cfg["muted_bar"])
        else:
            _set_series_solid_fill(ser, cfg["palette"][idx % len(cfg["palette"])])

    if horizontal:
        # Put the 1st category at the top (natural reading order for rankings)
        try:
            chart.category_axis.reverse_order = True
        except Exception:
            pass

    return chart


# =========================================================================
# 2. Stacked / 100% Stacked Column or Bar Chart
# =========================================================================


def add_vi_stacked_bar_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    percent: bool = False,
    horizontal: bool = False,
    show_values: bool = True,
    value_format: str | None = None,
    theme: str = "light",
):
    """Native stacked or 100%-stacked column/bar chart for structural share & composition trends."""
    data = CategoryChartData()
    data.categories = categories
    ser_items = list(series.items())
    if percent and ser_items:
        # Auto-normalize raw 0..100 numbers to 0..1 fractions so Excel's '0%' format shows '65%', never '6500%'
        n_cats = len(categories)
        max_raw = max((abs(v) for _, vals in ser_items for v in vals), default=0)
        if max_raw > 1.05:
            col_sums = [sum(abs(vals[ci]) for _, vals in ser_items) or 1.0 for ci in range(n_cats)]
            ser_items = [(name, [vals[ci] / col_sums[ci] for ci in range(n_cats)]) for name, vals in ser_items]
    for name, vals in ser_items:
        data.add_series(name, vals)

    if horizontal:
        ct = XL_CHART_TYPE.BAR_STACKED_100 if percent else XL_CHART_TYPE.BAR_STACKED
    else:
        ct = XL_CHART_TYPE.COLUMN_STACKED_100 if percent else XL_CHART_TYPE.COLUMN_STACKED

    chart = slide.shapes.add_chart(ct, _px(x), _px(y), _px(w), _px(h), data).chart
    fmt = value_format or ("0%" if percent else None)
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(series),
        font_name=font_name,
        colors=colors,
        theme=theme,
        show_legend=True,
        value_format=fmt,
    )

    plot = chart.plots[0]
    plot.gap_width = 80
    plot.has_data_labels = show_values
    if show_values:
        dl = plot.data_labels
        dl.position = XL_LABEL_POSITION.CENTER
        if fmt:
            dl.number_format = fmt
        _ensure_txpr_font(dl._element, font_name, 10.5, cfg["label_on_fill"], bold=True)

    for idx, ser in enumerate(chart.series):
        _set_series_solid_fill(ser, cfg["palette"][idx % len(cfg["palette"])])

    if horizontal:
        try:
            chart.category_axis.reverse_order = True
        except Exception:
            pass
    return chart


# =========================================================================
# 3. Line Chart (Light & Dark Themes, Clean Markers & Direct Values)
# =========================================================================


def add_vi_line_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    smooth: bool = True,
    show_values: bool = False,
    value_format: str | None = None,
    theme: str = "light",
    y_title: str | None = None,
):
    """Native multi-series line chart with markers and IDRL palette."""
    data = CategoryChartData()
    data.categories = categories
    for name, vals in series.items():
        data.add_series(name, vals)

    chart = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(series),
        font_name=font_name,
        colors=colors,
        theme=theme,
        value_format=value_format,
        y_title=y_title,
    )

    plot = chart.plots[0]
    plot.has_data_labels = show_values
    if show_values:
        dl = plot.data_labels
        dl.position = XL_LABEL_POSITION.ABOVE
        if value_format:
            dl.number_format = value_format
        _ensure_txpr_font(dl._element, font_name, 10.5, cfg["title"], bold=True)

    for idx, ser in enumerate(chart.series):
        hex_col = cfg["palette"][idx % len(cfg["palette"])]
        ser.format.line.color.rgb = _rgb(hex_col)
        ser.format.line.width = Pt(2.4)
        ser.smooth = smooth
        try:
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 6
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = _rgb(hex_col)
            ser.marker.format.line.color.rgb = _rgb(cfg["separator"])
        except Exception:
            pass
    return chart


# =========================================================================
# 4. Dual-Axis Column + Line Combo Chart (True OOXML Dual plotArea)
# =========================================================================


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
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    bar_format: str | None = None,
    line_format: str | None = None,
    show_bar_values: bool = True,
    show_line_values: bool = True,
    smooth: bool = True,
    theme: str = "light",
):
    """True native OOXML Dual-Axis Column + Line combo chart (double-click edits one unified Excel sheet)."""
    data = CategoryChartData()
    data.categories = categories
    bar_names = list(bar_series.keys())
    line_names = list(line_series.keys())
    for name in bar_names:
        data.add_series(name, bar_series[name])
    for name in line_names:
        data.add_series(name, line_series[name])

    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(bar_names) + len(line_names),
        font_name=font_name,
        colors=colors,
        theme=theme,
        show_legend=True,
        value_format=bar_format,
    )

    cs = chart._chartSpace
    plot_area = cs.find(f".//{qn('c:plotArea')}")
    bar_chart_el = plot_area.find(qn("c:barChart"))
    all_ser_els = list(bar_chart_el.findall(qn("c:ser")))

    # Style primary bar series
    for idx in range(len(bar_names)):
        ser_el = all_ser_els[idx]
        col = cfg["palette"][idx % len(cfg["palette"])].lstrip("#").upper()
        old_sp = ser_el.find(qn("c:spPr"))
        if old_sp is not None:
            ser_el.remove(old_sp)
        ser_el.append(parse_xml(f'<c:spPr {nsdecls("c", "a")}><a:solidFill><a:srgbClr val="{col}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>'))

    # Bar data labels
    if show_bar_values:
        plot = chart.plots[0]
        plot.gap_width = 75
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        if bar_format:
            dl.number_format = bar_format
        _ensure_txpr_font(dl._element, font_name, 10.5, cfg["title"], bold=True)

    # Extract primary category axis id
    primary_ax_ids = [el.get("val") for el in bar_chart_el.findall(qn("c:axId"))]
    cat_ax_id = primary_ax_ids[0]
    sec_cat_ax_id = "200001"
    sec_val_ax_id = "200002"

    # Build <c:lineChart> for the secondary line series
    line_chart_el = parse_xml(
        f'<c:lineChart {nsdecls("c", "a")}>'
        f'<c:grouping val="standard"/>'
        f'<c:varyColors val="0"/>'
        f'</c:lineChart>'
    )
    line_color_offset = max(1, len(bar_names))
    if theme == "light" and len(bar_names) == 1:
        line_palette = [colors["cyan"], colors["navy"], colors["warning"]]
    else:
        line_palette = [cfg["palette"][(line_color_offset + k) % len(cfg["palette"])] for k in range(len(line_names) + 2)]

    for k, idx in enumerate(range(len(bar_names), len(bar_names) + len(line_names))):
        ser_el = all_ser_els[idx]
        bar_chart_el.remove(ser_el)
        # Strip any bar-specific child tags (<c:invertIfNegative>)
        inv = ser_el.find(qn("c:invertIfNegative"))
        if inv is not None:
            ser_el.remove(inv)
        lcol = line_palette[k % len(line_palette)].lstrip("#").upper()
        sep_col = cfg["separator"].lstrip("#").upper()
        old_sp = ser_el.find(qn("c:spPr"))
        if old_sp is not None:
            ser_el.remove(old_sp)
        # Insert line spPr + marker + smooth in valid CT_LineSer order
        sp_el = parse_xml(
            f'<c:spPr {nsdecls("c", "a")}>'
            f'<a:ln w="31750" cap="rnd"><a:solidFill><a:srgbClr val="{lcol}"/></a:solidFill></a:ln>'
            f'</c:spPr>'
        )
        marker_el = parse_xml(
            f'<c:marker {nsdecls("c", "a")}>'
            f'<c:symbol val="circle"/><c:size val="7"/>'
            f'<c:spPr><a:solidFill><a:srgbClr val="{lcol}"/></a:solidFill>'
            f'<a:ln w="12700"><a:solidFill><a:srgbClr val="{sep_col}"/></a:solidFill></a:ln></c:spPr>'
            f'</c:marker>'
        )
        # Put spPr right after <c:tx> (or <c:order>), marker after spPr, smooth at end
        cat_el = ser_el.find(qn("c:cat"))
        insert_pos = list(ser_el).index(cat_el) if cat_el is not None else len(ser_el)
        ser_el.insert(insert_pos, sp_el)
        ser_el.insert(insert_pos + 1, marker_el)
        ser_el.append(parse_xml(f'<c:smooth {nsdecls("c")} val="{"1" if smooth else "0"}"/>'))
        line_chart_el.append(ser_el)

    if show_line_values:
        lcol = line_palette[0].lstrip("#").upper()
        numfmt_xml = f'<c:numFmt formatCode="{line_format}" sourceLinked="0"/>' if line_format else ""
        dlbls = parse_xml(
            f'<c:dLbls {nsdecls("c", "a")}>'
            f'{numfmt_xml}'
            f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1050" b="1">'
            f'<a:solidFill><a:srgbClr val="{lcol}"/></a:solidFill>'
            f'<a:latin typeface="{font_name}"/><a:ea typeface="{font_name}"/><a:cs typeface="{font_name}"/>'
            f'</a:defRPr></a:pPr><a:endParaRPr lang="zh-CN"/></a:p></c:txPr>'
            f'<c:dLblPos val="t"/>'
            f'<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>'
            f'</c:dLbls>'
        )
        line_chart_el.append(dlbls)

    line_chart_el.append(parse_xml(f'<c:marker {nsdecls("c")} val="1"/>'))
    line_chart_el.append(parse_xml(f'<c:smooth {nsdecls("c")} val="{"1" if smooth else "0"}"/>'))
    line_chart_el.append(parse_xml(f'<c:axId {nsdecls("c")} val="{sec_cat_ax_id}"/>'))
    line_chart_el.append(parse_xml(f'<c:axId {nsdecls("c")} val="{sec_val_ax_id}"/>'))

    # Insert <c:lineChart> right after <c:barChart>
    bar_idx = list(plot_area).index(bar_chart_el)
    plot_area.insert(bar_idx + 1, line_chart_el)

    # Hidden secondary category axis + visible right-hand secondary value axis
    sec_lcol = line_palette[0].lstrip("#").upper()
    numfmt_ax = f'<c:numFmt formatCode="{line_format}" sourceLinked="0"/>' if line_format else ""
    sec_cat_ax = parse_xml(
        f'<c:catAx {nsdecls("c", "a")}>'
        f'<c:axId val="{sec_cat_ax_id}"/>'
        f'<c:scaling><c:orientation val="minMax"/></c:scaling>'
        f'<c:delete val="1"/>'
        f'<c:axPos val="t"/>'
        f'<c:tickLblPos val="none"/>'
        f'<c:crossAx val="{sec_val_ax_id}"/>'
        f'<c:crosses val="autoZero"/>'
        f'<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>'
        f'</c:catAx>'
    )
    sec_val_ax = parse_xml(
        f'<c:valAx {nsdecls("c", "a")}>'
        f'<c:axId val="{sec_val_ax_id}"/>'
        f'<c:scaling><c:orientation val="minMax"/></c:scaling>'
        f'<c:delete val="0"/>'
        f'<c:axPos val="r"/>'
        f'{numfmt_ax}'
        f'<c:majorTickMark val="none"/><c:minorTickMark val="none"/>'
        f'<c:tickLblPos val="nextTo"/>'
        f'<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
        f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1050">'
        f'<a:solidFill><a:srgbClr val="{sec_lcol}"/></a:solidFill>'
        f'<a:latin typeface="{font_name}"/><a:ea typeface="{font_name}"/><a:cs typeface="{font_name}"/>'
        f'</a:defRPr></a:pPr><a:endParaRPr lang="zh-CN"/></a:p></c:txPr>'
        f'<c:crossAx val="{sec_cat_ax_id}"/>'
        f'<c:crosses val="max"/>'
        f'<c:crossBetween val="between"/>'
        f'</c:valAx>'
    )
    # Insert axes right before <c:spPr> of plotArea (strict OOXML sequence)
    pa_sp = plot_area.find(qn("c:spPr"))
    if pa_sp is not None:
        sp_pos = list(plot_area).index(pa_sp)
        plot_area.insert(sp_pos, sec_cat_ax)
        plot_area.insert(sp_pos + 1, sec_val_ax)
    else:
        plot_area.append(sec_cat_ax)
        plot_area.append(sec_val_ax)

    # Also keep primary valAx cleanly ordered
    _ = cat_ax_id
    return chart


# =========================================================================
# 5. Doughnut / Center-KPI Ring Chart
# =========================================================================


def add_vi_donut_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    values: list[float | int],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    center_metric: str | None = None,
    center_label: str | None = None,
    hole_size: int = 62,
    show_percent: bool = True,
    theme: str = "light",
    series_name: str = "占比",
):
    """Native Doughnut chart with clean white/navy slice dividers and optional center hero KPI text."""
    data = CategoryChartData()
    data.categories = categories
    data.add_series(series_name, values)

    chart = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(categories),
        font_name=font_name,
        colors=colors,
        theme=theme,
        show_legend=True,
        legend_pos=XL_LEGEND_POSITION.BOTTOM,
    )

    # Set hole size cleanly inside <c:doughnutChart>
    doughnut_el = chart._chartSpace.find(f".//{qn('c:doughnutChart')}")
    if doughnut_el is not None:
        old_hs = doughnut_el.find(qn("c:holeSize"))
        if old_hs is not None:
            old_hs.set("val", str(hole_size))
        else:
            doughnut_el.append(parse_xml(f'<c:holeSize {nsdecls("c")} val="{hole_size}"/>'))

    plot = chart.plots[0]
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.show_percentage = show_percent
    dl.show_value = not show_percent
    dl.show_category_name = False
    if show_percent:
        dl.number_format = "0%"
    _ensure_txpr_font(dl._element, font_name, 10.5, cfg["label_on_fill"], bold=True)

    ser = chart.series[0]
    for ci in range(len(categories)):
        _set_point_color(ser, ci, cfg["palette"][ci % len(cfg["palette"])], border_hex=cfg["separator"], border_pt=1.5)

    # Optional center hero KPI overlay centered inside the ring
    if center_metric:
        # Legend at bottom takes ~28px, optional title at top takes ~24px
        top_off = 24 if title else 0
        bot_off = 32
        ring_cy = y + top_off + (h - top_off - bot_off) / 2.0
        ring_cx = x + w / 2.0
        box_w = min(w * 0.46, 170)
        box_h = 56 if center_label else 34
        tb = slide.shapes.add_textbox(_px(ring_cx - box_w / 2.0), _px(ring_cy - box_h / 2.0), _px(box_w), _px(box_h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        p0 = tf.paragraphs[0]
        p0.alignment = PP_ALIGN.CENTER
        r0 = p0.add_run()
        r0.text = center_metric
        r0.font.size = Pt(18.0)
        r0.font.bold = True
        r0.font.color.rgb = _rgb(cfg["title"])
        _set_font_all_scripts(r0.font, font_name)

        if center_label:
            p1 = tf.add_paragraph()
            p1.alignment = PP_ALIGN.CENTER
            r1 = p1.add_run()
            r1.text = center_label
            r1.font.size = Pt(10.5)
            r1.font.color.rgb = _rgb(cfg["muted_text"])
            _set_font_all_scripts(r1.font, font_name)

    return chart


# =========================================================================
# 6. Multi-Series Filled Radar Chart (Benchmarks & Model Evaluation)
# =========================================================================


def add_vi_radar_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    filled: bool = True,
    min_value: float = 0.0,
    max_value: float | None = None,
    theme: str = "light",
):
    """Native filled radar chart with semi-transparent polygons and crisp IDRL outlines."""
    data = CategoryChartData()
    data.categories = categories
    for name, vals in series.items():
        data.add_series(name, vals)

    ct = XL_CHART_TYPE.RADAR_FILLED if filled else XL_CHART_TYPE.RADAR_MARKERS
    chart = slide.shapes.add_chart(ct, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(series),
        font_name=font_name,
        colors=colors,
        theme=theme,
        show_legend=True,
        legend_pos=XL_LEGEND_POSITION.BOTTOM,
    )

    # Give radar vertices generous top/bottom margin so vertex labels never collide with legend or clip
    plot_area = chart._chartSpace.find(f".//{qn('c:plotArea')}")
    if plot_area is not None:
        old_lay = plot_area.find(qn("c:layout"))
        if old_lay is not None:
            plot_area.remove(old_lay)
        lay = parse_xml(
            f'<c:layout {nsdecls("c")}><c:manualLayout>'
            f'<c:layoutTarget val="inner"/>'
            f'<c:xMode val="edge"/><c:yMode val="edge"/>'
            f'<c:x val="0.16"/><c:y val="0.11"/><c:w val="0.68"/><c:h val="0.66"/>'
            f'</c:manualLayout></c:layout>'
        )
        plot_area.insert(0, lay)

    try:
        val_ax = chart.value_axis
        if max_value is not None:
            val_ax.maximum_scale = max_value
        val_ax.minimum_scale = min_value
        # Keep radial axis clean (no cluttered stacked numbers on top of web)
        val_ax.tick_labels.font.size = Pt(9.5)
        _ensure_txpr_font(val_ax._element, font_name, 9.5, cfg["muted_text"])
    except Exception:
        pass

    for idx, ser in enumerate(chart.series):
        col = cfg["palette"][idx % len(cfg["palette"])]
        if filled:
            _set_series_solid_fill(ser, col, alpha_pct=22, border_hex=col, border_pt=2.4)
        else:
            ser.format.line.color.rgb = _rgb(col)
            ser.format.line.width = Pt(2.4)
    return chart


# =========================================================================
# 7. XY Scatter (Pareto Frontier) & Bubble Chart (ROI Quadrant)
# =========================================================================


def add_vi_scatter_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    series: dict[str, list[tuple[float, float]]],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    with_lines: bool = False,
    x_title: str | None = None,
    y_title: str | None = None,
    show_values: bool = False,
    theme: str = "light",
):
    """Native XY Scatter chart (Pareto frontier / accuracy-vs-latency trade-off)."""
    data = XyChartData()
    for name, pts in series.items():
        s = data.add_series(name)
        for px_v, py_v in pts:
            s.add_data_point(px_v, py_v)

    ct = XL_CHART_TYPE.XY_SCATTER_LINES if with_lines else XL_CHART_TYPE.XY_SCATTER
    chart = slide.shapes.add_chart(ct, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(series),
        font_name=font_name,
        colors=colors,
        theme=theme,
        show_legend=len(series) > 1,
        x_title=x_title,
        y_title=y_title,
    )

    # Style both X and Y valAx cleanly
    for ax_el in chart._chartSpace.findall(f".//{qn('c:valAx')}"):
        _ensure_txpr_font(ax_el, font_name, 10.5, cfg["muted_text"])

    for idx, ser in enumerate(chart.series):
        col = cfg["palette"][idx % len(cfg["palette"])]
        if with_lines:
            ser.format.line.color.rgb = _rgb(col)
            ser.format.line.width = Pt(2.2)
        try:
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = 9
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = _rgb(col)
            ser.marker.format.line.color.rgb = _rgb(cfg["separator"])
        except Exception:
            pass
        if show_values:
            ser.has_data_labels = True
            _ensure_txpr_font(ser.data_labels._element, font_name, 10.0, cfg["title"], bold=True)
    return chart


def add_vi_bubble_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    series: dict[str, list[tuple[float, float, float]]],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    x_title: str | None = None,
    y_title: str | None = None,
    theme: str = "light",
):
    """Native Bubble chart for ROI 4-quadrant & multi-variable portfolio comparison (x, y, size)."""
    data = BubbleChartData()
    for name, pts in series.items():
        s = data.add_series(name)
        for bx, by, bsz in pts:
            s.add_data_point(bx, by, bsz)

    chart = slide.shapes.add_chart(XL_CHART_TYPE.BUBBLE, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(series),
        font_name=font_name,
        colors=colors,
        theme=theme,
        show_legend=len(series) > 1,
        x_title=x_title,
        y_title=y_title,
    )

    for ax_el in chart._chartSpace.findall(f".//{qn('c:valAx')}"):
        _ensure_txpr_font(ax_el, font_name, 10.5, cfg["muted_text"])

    for idx, ser in enumerate(chart.series):
        col = cfg["palette"][idx % len(cfg["palette"])]
        _set_series_solid_fill(ser, col, alpha_pct=65, border_hex=col, border_pt=1.8)
    return chart


# =========================================================================
# 8. Area / Stacked Area Trend Chart
# =========================================================================


def add_vi_area_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    categories: list[str],
    series: dict[str, list[float | int]],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    stacked: bool = False,
    value_format: str | None = None,
    theme: str = "light",
    y_title: str | None = None,
):
    """Native Area / Stacked Area chart with translucent IDRL fill + bold top edge."""
    data = CategoryChartData()
    data.categories = categories
    for name, vals in series.items():
        data.add_series(name, vals)

    ct = XL_CHART_TYPE.AREA_STACKED if stacked else XL_CHART_TYPE.AREA
    chart = slide.shapes.add_chart(ct, _px(x), _px(y), _px(w), _px(h), data).chart
    cfg = _style_chart_common(
        chart,
        title=title,
        series_count=len(series),
        font_name=font_name,
        colors=colors,
        theme=theme,
        value_format=value_format,
        y_title=y_title,
    )

    for idx, ser in enumerate(chart.series):
        col = cfg["palette"][idx % len(cfg["palette"])]
        _set_series_solid_fill(ser, col, alpha_pct=35 if not stacked else 75, border_hex=col, border_pt=2.0)
    return chart


# =========================================================================
# 9. Cross-Version Compatible Native Waterfall Bridge Chart
# =========================================================================


def add_vi_waterfall_chart(
    slide,
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    steps: list[tuple[str, float, str]],
    colors: dict[str, str],
    font_name: str,
    title: str | None = None,
    value_format: str | None = None,
    theme: str = "light",
    y_title: str | None = None,
):
    """Cross-version native Waterfall Bridge chart built on COLUMN_STACKED (100% Office 2016–365 & WPS safe).

    Each item in `steps` is `(label, value, kind)` where `kind` is:
      - `"total"` : full anchored bar from 0 (e.g., baseline start or final total)
      - `"delta"` : positive or negative floating step from running total
    """
    labels: list[str] = []
    bases: list[float] = []
    deltas: list[float] = []
    bar_colors: list[str] = []

    cfg = _theme_cfg(theme, colors)
    running = 0.0
    for lbl, val, kind in steps:
        labels.append(lbl)
        if kind == "total":
            running = float(val)
            bases.append(0.0)
            deltas.append(abs(running))
            bar_colors.append(cfg["total"])
        else:
            v = float(val)
            if v >= 0:
                bases.append(max(0.0, running))
                deltas.append(v)
                bar_colors.append(cfg["negative"] if running > 0 and len(steps) > 2 else cfg["positive"])
            else:
                bases.append(max(0.0, running + v))
                deltas.append(abs(v))
                bar_colors.append(cfg["positive"])
            running += v

    data = CategoryChartData()
    data.categories = labels
    data.add_series("_base", bases)
    data.add_series("变化量", deltas)

    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, _px(x), _px(y), _px(w), _px(h), data).chart
    _style_chart_common(
        chart,
        title=title,
        series_count=1,
        font_name=font_name,
        colors=colors,
        theme=theme,
        show_legend=False,
        value_format=value_format,
        y_title=y_title,
    )

    plot = chart.plots[0]
    plot.gap_width = 68

    # Hide transparent base series completely
    base_ser = chart.series[0]
    old_sp = base_ser._element.find(qn("c:spPr"))
    if old_sp is not None:
        base_ser._element.remove(old_sp)
    base_ser._element.append(parse_xml(f'<c:spPr {nsdecls("c", "a")}><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'))

    # Color each visible delta/total step semantically
    vis_ser = chart.series[1]
    _set_series_solid_fill(vis_ser, cfg["total"])
    for idx, bcol in enumerate(bar_colors):
        _set_point_color(vis_ser, idx, bcol)

    # Show clean value labels ONLY on the visible series (explicit <c:dLbls> with showVal=1)
    vis_el = vis_ser._element
    old_dl = vis_el.find(qn("c:dLbls"))
    if old_dl is not None:
        vis_el.remove(old_dl)
    lcol = cfg["label_on_fill"].lstrip("#").upper()
    numfmt_xml = f'<c:numFmt formatCode="{value_format}" sourceLinked="0"/>' if value_format else ""
    dlbls_el = parse_xml(
        f'<c:dLbls {nsdecls("c", "a")}>'
        f'{numfmt_xml}'
        f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1050" b="1">'
        f'<a:solidFill><a:srgbClr val="{lcol}"/></a:solidFill>'
        f'<a:latin typeface="{font_name}"/><a:ea typeface="{font_name}"/><a:cs typeface="{font_name}"/>'
        f'</a:defRPr></a:pPr><a:endParaRPr lang="zh-CN"/></a:p></c:txPr>'
        f'<c:dLblPos val="ctr"/>'
        f'<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>'
        f'</c:dLbls>'
    )
    cat_el = vis_el.find(qn("c:cat"))
    if cat_el is not None:
        vis_el.insert(list(vis_el).index(cat_el), dlbls_el)
    else:
        vis_el.append(dlbls_el)

    return chart


# =========================================================================
# Declarative Dispatcher (Render Any of the 8 Chart Types from a Spec Dict)
# =========================================================================


def render_vi_chart(
    slide,
    spec: dict[str, Any],
    *,
    x: float,
    y: float,
    w: float,
    h: float,
    colors: dict[str, str],
    font_name: str,
    theme: str = "light",
):
    """Render any of the 8 supported native VI charts from a declarative `spec` dictionary."""
    ctype = str(spec.get("type", "bar")).lower().strip()
    eff_theme = spec.get("theme", theme)
    common = {"x": x, "y": y, "w": w, "h": h, "colors": colors, "font_name": font_name, "theme": eff_theme}
    if "title" in spec:
        common["title"] = spec["title"]

    if ctype in ("bar", "column", "hbar"):
        return add_vi_bar_chart(
            slide,
            categories=spec["categories"],
            series=spec["series"],
            horizontal=spec.get("horizontal", ctype == "hbar"),
            show_values=spec.get("show_values", True),
            highlight_index=spec.get("highlight_index"),
            highlight_color=spec.get("highlight_color"),
            value_format=spec.get("value_format"),
            y_title=spec.get("y_title"),
            **common,
        )
    if ctype in ("stacked", "stacked_bar", "stacked_100", "percent_bar"):
        return add_vi_stacked_bar_chart(
            slide,
            categories=spec["categories"],
            series=spec["series"],
            percent=spec.get("percent", ctype in ("stacked_100", "percent_bar")),
            horizontal=spec.get("horizontal", False),
            show_values=spec.get("show_values", True),
            value_format=spec.get("value_format"),
            **common,
        )
    if ctype == "line":
        return add_vi_line_chart(
            slide,
            categories=spec["categories"],
            series=spec["series"],
            smooth=spec.get("smooth", True),
            show_values=spec.get("show_values", False),
            value_format=spec.get("value_format"),
            y_title=spec.get("y_title"),
            **common,
        )
    if ctype == "combo":
        return add_vi_combo_chart(
            slide,
            categories=spec["categories"],
            bar_series=spec["bar_series"],
            line_series=spec["line_series"],
            bar_format=spec.get("bar_format"),
            line_format=spec.get("line_format"),
            show_bar_values=spec.get("show_bar_values", True),
            show_line_values=spec.get("show_line_values", True),
            smooth=spec.get("smooth", True),
            **common,
        )
    if ctype in ("donut", "doughnut", "ring"):
        return add_vi_donut_chart(
            slide,
            categories=spec["categories"],
            values=spec["values"],
            center_metric=spec.get("center_metric"),
            center_label=spec.get("center_label"),
            hole_size=spec.get("hole_size", 62),
            show_percent=spec.get("show_percent", True),
            series_name=spec.get("series_name", "占比"),
            **common,
        )
    if ctype == "radar":
        return add_vi_radar_chart(
            slide,
            categories=spec["categories"],
            series=spec["series"],
            filled=spec.get("filled", True),
            min_value=spec.get("min_value", 0.0),
            max_value=spec.get("max_value"),
            **common,
        )
    if ctype == "scatter":
        return add_vi_scatter_chart(
            slide,
            series=spec["series"],
            with_lines=spec.get("with_lines", False),
            x_title=spec.get("x_title"),
            y_title=spec.get("y_title"),
            show_values=spec.get("show_values", False),
            **common,
        )
    if ctype == "bubble":
        return add_vi_bubble_chart(
            slide,
            series=spec["series"],
            x_title=spec.get("x_title"),
            y_title=spec.get("y_title"),
            **common,
        )
    if ctype in ("area", "stacked_area"):
        return add_vi_area_chart(
            slide,
            categories=spec["categories"],
            series=spec["series"],
            stacked=spec.get("stacked", ctype == "stacked_area"),
            value_format=spec.get("value_format"),
            y_title=spec.get("y_title"),
            **common,
        )
    if ctype == "waterfall":
        return add_vi_waterfall_chart(
            slide,
            steps=spec["steps"],
            value_format=spec.get("value_format"),
            y_title=spec.get("y_title"),
            **common,
        )
    raise ValueError(f"Unsupported native chart type: {ctype!r}")
