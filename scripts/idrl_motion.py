"""Restrained executive PowerPoint OOXML slide transitions & entrance animations for IDRL VI.

Pure open-source, zero extra dependencies (lxml/python-pptx stdlib OOXML):
- Enforces strict ISO/IEC 29500 <p:sld> child order:
    <p:cSld> -> <p:clrMapOvr> -> <p:transition> -> <p:timing> -> <p:extLst>
- Supports 4 restrained executive slide transitions:
    fade (default), push (section dividers), wipe, morph (with automatic <mc:Fallback><p:fade/> for Office 2016/WPS!)
- Supports 3 restrained entrance effects:
    fade (preset 10), wipe (preset 22, up/right), float_up (preset 42 fade + subtle 2.5% upward glide)
- Supports 4 global/per-slide pacing modes:
    hybrid (default: auto micro-stagger on standard pages, 2–3 logical click beats on complex pages),
    auto (all beats cascade smoothly on entry <= 1.0s, zero extra mouse clicks),
    click (each logical beat advances on presenter click),
    none (static slide, no transitions or animations)
- Preserves existing <p:video> nodes inside <p:timing> so click-to-play MP4 videos never break!
"""

from __future__ import annotations

from typing import Any

from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

VALID_MOTION_MODES = ("hybrid", "auto", "click", "none")

# Forbidden tacky animation presets (checked by audit_deck.py as well)
FORBIDDEN_PRESET_IDS = {26, 37, 47, 53}  # bounce, swivel, spin, pinwheel


def _local_tag(el) -> str:
    return el.tag.split("}")[-1] if "}" in el.tag else el.tag


def _insert_sld_child_ordered(sld_el, new_el, target_role: str) -> None:
    """Insert <p:transition> (or mc:AlternateContent transition) / <p:timing> in strict ISO/IEC 29500 <p:sld> order."""
    # Canonical <p:sld> order: cSld -> clrMapOvr -> transition -> timing -> extLst
    order_rank = {
        "cSld": 1,
        "clrMapOvr": 2,
        "transition": 3,
        "AlternateContent": 3,
        "timing": 4,
        "extLst": 5,
    }
    my_rank = order_rank[target_role]
    children = list(sld_el)
    for idx, ch in enumerate(children):
        ch_rank = order_rank.get(_local_tag(ch), 99)
        if ch_rank > my_rank:
            sld_el.insert(idx, new_el)
            return
    sld_el.append(new_el)


def remove_slide_transition(slide) -> None:
    """Remove any existing <p:transition> or transition <mc:AlternateContent> from a slide."""
    sld = slide._element
    for ch in list(sld):
        lt = _local_tag(ch)
        if lt == "transition":
            sld.remove(ch)
        elif lt == "AlternateContent" and ch.find(f".//{{{NS_P}}}transition") is not None:
            sld.remove(ch)


def set_slide_transition(
    slide,
    *,
    kind: str = "fade",
    duration_ms: int = 450,
    direction: str = "l",
    advance_on_click: bool = True,
) -> None:
    """Attach an executive slide transition in strict <p:sld> schema order.

    Supported `kind`:
      - "fade"  : smooth cross-fade (default, 100% cross-version compatible)
      - "push"  : crisp horizontal slide push (ideal for chapter dividers)
      - "wipe"  : directional wipe
      - "morph" : PowerPoint 2019+/365 & newer WPS Morph with automatic <mc:Fallback><p:fade/>
      - "none"  : remove transition
    """
    remove_slide_transition(slide)
    k = (kind or "none").lower().strip()
    if k == "none":
        return

    sld = slide._element
    spd = "fast" if duration_ms <= 350 else ("slow" if duration_ms >= 800 else "med")
    adv_attr = "" if advance_on_click else ' advClick="0"'
    dir_code = direction if direction in ("l", "r", "u", "d") else "l"

    if k == "morph":
        el = parse_xml(
            f'<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" xmlns:p159="{NS_P159}">'
            f'<mc:Choice Requires="p159">'
            f'<p:transition spd="{spd}" p14:dur="{int(duration_ms)}"{adv_attr}>'
            f'<p159:morph option="byObject"/>'
            f"</p:transition>"
            f"</mc:Choice>"
            f"<mc:Fallback>"
            f'<p:transition spd="{spd}" p14:dur="{int(duration_ms)}"{adv_attr}><p:fade/></p:transition>'
            f"</mc:Fallback>"
            f"</mc:AlternateContent>"
        )
        _insert_sld_child_ordered(sld, el, "AlternateContent")
        return

    if k == "push":
        inner = f'<p:push dir="{dir_code}"/>'
    elif k == "wipe":
        inner = f'<p:wipe dir="{dir_code}"/>'
    else:
        inner = "<p:fade/>"

    el = parse_xml(
        f'<p:transition xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" spd="{spd}" p14:dur="{int(duration_ms)}"{adv_attr}>'
        f"{inner}"
        f"</p:transition>"
    )
    _insert_sld_child_ordered(sld, el, "transition")


def set_morph_tag(shape, morph_key: str) -> None:
    """Prefix a shape's name with '!!' for PowerPoint Morph object matching across adjacent slides."""
    clean = morph_key.lstrip("!")
    shape.name = f"!!{clean}"


def _shape_spid(shape_or_id: Any) -> str | None:
    if isinstance(shape_or_id, int):
        return str(shape_or_id)
    if isinstance(shape_or_id, str) and shape_or_id.isdigit():
        return shape_or_id
    sid = getattr(shape_or_id, "shape_id", None)
    if sid is not None:
        return str(sid)
    return None


def _is_chart_shape(shape: Any) -> bool:
    return bool(getattr(shape, "has_chart", False))


class _IdGen:
    def __init__(self, start: int = 1):
        self.cur = start

    def next(self) -> int:
        val = self.cur
        self.cur += 1
        return val


def _build_shape_anim_par(
    spid: str,
    *,
    effect: str,
    node_type: str,
    delay_ms: int,
    duration_ms: int,
    direction: str,
    ids: _IdGen,
    grp_id: int = 0,
) -> str:
    """Return a single valid <p:par> entrance animation block for one shape spid."""
    eff = (effect or "fade").lower().strip()
    dur = max(120, int(duration_ms))
    dly = max(0, int(delay_ms))

    if eff == "wipe":
        if direction == "left":
            preset_id, subtype, filt = 22, 8, "wipe(right)"
        else:
            preset_id, subtype, filt = 22, 4, "wipe(up)"
        extra_anim = ""
    elif eff in ("float_up", "float"):
        preset_id, subtype, filt = 42, 4, "fade"
        # Smooth upward glide of 2.5% slide height while fading in
        extra_anim = (
            f'<p:anim calcmode="lin" valueType="num">'
            f'<p:cBhvr additive="base">'
            f'<p:cTn id="{ids.next()}" dur="{dur}" fill="hold"/>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
            f'<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>'
            f"</p:cBhvr>"
            f'<p:tavLst>'
            f'<p:tav tm="0"><p:val><p:strVal val="#ppt_y+0.025"/></p:val></p:tav>'
            f'<p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>'
            f"</p:tavLst>"
            f"</p:anim>"
        )
    else:
        preset_id, subtype, filt = 10, 0, "fade"
        extra_anim = ""

    outer_id = ids.next()
    set_id = ids.next()
    eff_id = ids.next()

    return (
        f"<p:par>"
        f'<p:cTn id="{outer_id}" presetID="{preset_id}" presetClass="entr" presetSubtype="{subtype}" '
        f'fill="hold" grpId="{grp_id}" nodeType="{node_type}">'
        f'<p:stCondLst><p:cond delay="{dly}"/></p:stCondLst>'
        f"<p:childTnLst>"
        f"<p:set>"
        f"<p:cBhvr>"
        f'<p:cTn id="{set_id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
        f"</p:cBhvr>"
        f'<p:to><p:strVal val="visible"/></p:to>'
        f"</p:set>"
        f'<p:animEffect transition="in" filter="{filt}">'
        f"<p:cBhvr>"
        f'<p:cTn id="{eff_id}" dur="{dur}"/>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        f"</p:cBhvr>"
        f"</p:animEffect>"
        f"{extra_anim}"
        f"</p:childTnLst>"
        f"</p:cTn>"
        f"</p:par>"
    )


def apply_entrance_beats(
    slide,
    beats: list[dict[str, Any]],
    *,
    mode: str = "hybrid",
    transition: str | None = "fade",
    transition_ms: int = 450,
    transition_dir: str = "l",
) -> None:
    """Apply restrained slide transition + logical entrance animation beats onto `slide`.

    Each beat dict supports:
      - shapes      : list of python-pptx Shape objects (or integer spids) in this logical group
      - effect      : "fade" | "wipe" | "float_up" (default "fade")
      - trigger     : "auto" | "click" (interpreted according to `mode`:
                      - mode="none"   -> no transition, no timing
                      - mode="auto"   -> all beats run automatically with micro-stagger (<= 1.0s)
                      - mode="click"  -> beat 0 respects its trigger; beats >= 1 advance on click
                      - mode="hybrid" -> respects each beat's explicit trigger ("auto" or "click"))
      - delay_ms    : extra delay within auto cascade (default 0)
      - stagger_ms  : micro-stagger between sequential auto beats (default 140)
      - duration_ms : animation duration in ms (default 380)
      - direction   : "bottom" | "left" (for "wipe")
      - chart_build : optional "category" | "series" hint for native PowerPoint chart shapes
    """
    m = (mode or "hybrid").lower().strip()
    if m == "none":
        return

    if transition:
        set_slide_transition(slide, kind=transition, duration_ms=transition_ms, direction=transition_dir)

    # Filter out empty beats and deduplicate spids across the slide
    seen_spids: set[str] = set()
    clean_beats: list[dict[str, Any]] = []
    for raw_b in beats:
        sp_entries: list[tuple[str, bool]] = []
        for shp in raw_b.get("shapes", []):
            sid = _shape_spid(shp)
            if sid and sid not in seen_spids:
                seen_spids.add(sid)
                sp_entries.append((sid, _is_chart_shape(shp)))
        if sp_entries:
            b = dict(raw_b)
            b["_sp_entries"] = sp_entries
            clean_beats.append(b)

    if not clean_beats:
        return

    # Group beats into click-triggered outer <p:par> buckets
    # Bucket structure: {"is_click": bool, "items": [(spid, is_chart, effect, delay_ms, dur_ms, direction, chart_build)]}
    buckets: list[dict[str, Any]] = []
    auto_clock_ms = 0

    for bi, b in enumerate(clean_beats):
        req_trig = str(b.get("trigger", "auto")).lower()
        if m == "auto":
            is_click = False
        elif m == "click":
            is_click = (bi > 0) or (req_trig == "click")
        else:  # hybrid
            is_click = req_trig == "click"

        effect = b.get("effect", "fade")
        dur_ms = int(b.get("duration_ms", 380))
        direction = b.get("direction", "bottom")
        chart_build = b.get("chart_build")
        extra_delay = int(b.get("delay_ms", 0))
        stagger_ms = int(b.get("stagger_ms", 140))

        if is_click or not buckets:
            buckets.append({"is_click": is_click, "items": []})
            auto_clock_ms = extra_delay
        else:
            auto_clock_ms = min(850, auto_clock_ms + stagger_ms + extra_delay)

        cur_bucket = buckets[-1]
        for spid, is_chart in b["_sp_entries"]:
            cur_bucket["items"].append((spid, is_chart, effect, auto_clock_ms, dur_ms, direction, chart_build))

    # Preserve any existing <p:video> nodes in <p:timing> (coexists cleanly with embed_video.py!)
    sld = slide._element
    existing_timing = sld.find(qn("p:timing"))
    preserved_video_xmls: list[str] = []
    max_preserved_id = 0
    if existing_timing is not None:
        from lxml import etree  # bundled with python-pptx

        for vid in existing_timing.findall(f".//{{{NS_P}}}video"):
            for ctn in vid.findall(f".//{{{NS_P}}}cTn"):
                cid = ctn.get("id", "")
                if cid.isdigit():
                    max_preserved_id = max(max_preserved_id, int(cid))
            preserved_video_xmls.append(etree.tostring(vid, encoding="unicode"))
        sld.remove(existing_timing)

    ids = _IdGen(start=max(1, max_preserved_id + 1))
    root_id = ids.next()
    seq_id = ids.next()

    bucket_xmls: list[str] = []
    bld_xmls: list[str] = []

    for bucket in buckets:
        outer_par_id = ids.next()
        inner_par_id = ids.next()
        st_delay = "indefinite" if bucket["is_click"] else "0"

        item_xmls: list[str] = []
        for idx, (spid, is_chart, effect, dly, dur, direction, chart_build) in enumerate(bucket["items"]):
            if idx == 0:
                ntype = "clickEffect" if bucket["is_click"] else "afterEffect"
            else:
                ntype = "withEffect"
            item_xmls.append(
                _build_shape_anim_par(
                    spid,
                    effect=effect,
                    node_type=ntype,
                    delay_ms=dly,
                    duration_ms=dur,
                    direction=direction,
                    ids=ids,
                    grp_id=0,
                )
            )
            if is_chart and chart_build in ("category", "series"):
                bld_xmls.append(
                    f'<p:bldGraphic spid="{spid}" grpId="0">'
                    f'<p:bldSub><a:bldChart bld="{chart_build}"/></p:bldSub>'
                    f"</p:bldGraphic>"
                )

        bucket_xmls.append(
            f"<p:par>"
            f'<p:cTn id="{outer_par_id}" fill="hold">'
            f'<p:stCondLst><p:cond delay="{st_delay}"/></p:stCondLst>'
            f"<p:childTnLst>"
            f"<p:par>"
            f'<p:cTn id="{inner_par_id}" fill="hold">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f"<p:childTnLst>{''.join(item_xmls)}</p:childTnLst>"
            f"</p:cTn>"
            f"</p:par>"
            f"</p:childTnLst>"
            f"</p:cTn>"
            f"</p:par>"
        )

    bld_section = f"<p:bldLst>{''.join(bld_xmls)}</p:bldLst>" if bld_xmls else ""
    timing_el = parse_xml(
        f'<p:timing {nsdecls("p", "a")}>'
        f"<p:tnLst>"
        f"<p:par>"
        f'<p:cTn id="{root_id}" dur="indefinite" restart="never" nodeType="tmRoot">'
        f"<p:childTnLst>"
        f'<p:seq concurrent="1" nextAc="seek">'
        f'<p:cTn id="{seq_id}" dur="indefinite" nodeType="mainSeq">'
        f"<p:childTnLst>{''.join(bucket_xmls)}</p:childTnLst>"
        f"</p:cTn>"
        f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        f"</p:seq>"
        f"{''.join(preserved_video_xmls)}"
        f"</p:childTnLst>"
        f"</p:cTn>"
        f"</p:par>"
        f"</p:tnLst>"
        f"{bld_section}"
        f"</p:timing>"
    )
    _insert_sld_child_ordered(sld, timing_el, "timing")


def capture_shapes(slide, fn, *args, **kwargs) -> list[Any]:
    """Run `fn(*args, **kwargs)` and return the exact list of shapes newly added to `slide`."""
    before = len(slide.shapes)
    fn(*args, **kwargs)
    return list(slide.shapes)[before:]
