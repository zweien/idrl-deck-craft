"""Zero-dependency OOXML, media, typography, brand-logo, placeholder, and consistency auditor for IDRL PPTX decks.

Checks performed:
- XML well-formedness across every .xml and .rels entry in the archive
- Broken relationship targets (verifies every internal slide rel target exists in the ZIP)
- Slide count, 'NN / TOTAL' page stamps, and zero raw repository URLs on visible slides
- Top-left brand logo presence on Cover (P01) and EVERY slide (--no-logo-check to opt out)
- Minimum readable font size & median body font size gates (--min-font-pt, --min-median-body-pt)
- Embedded MP4 invariants: hlinkClick BEFORE extLst, videoFile, p14:media, timing, ZIP_STORED, mp4 MIME
- Single-line <a:lnSpc> vertical-sink risk on centered or tight-height single-paragraph boxes
- Explicit font uniformity check (optional --require-font, e.g. 'Microsoft YaHei')
- User placeholder preservation check (counts '待补充' / '配图占位' boxes; optional --expect-placeholders)
- Stale / forbidden terms across BOTH visible slide XML and speaker notesSlides
"""

from __future__ import annotations

import argparse
import posixpath
import re
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
}

REPO_URL_RE = re.compile(r"(https?://)?(github\.com|gitlab\.[a-z0-9.-]+)/\S+", re.IGNORECASE)
PLACEHOLDER_RE = re.compile(r"(待补充|配图占位)")
ETIQUETTE_RE = re.compile(r"(谢谢聆听|感谢聆听|多谢聆听|敬请聆听)")


def resolve_rel_target(rels_path: str, target: str) -> str:
    """Resolve a relative OOXML relationship Target against its owning part directory."""
    # e.g. ppt/slides/_rels/slide1.xml.rels -> base dir ppt/slides
    base_dir = posixpath.dirname(posixpath.dirname(rels_path))
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, target))


def _has_header_logo(
    slide_root: ET.Element,
    srels_map: dict[str, str],
    rels_path: str,
    z: zipfile.ZipFile,
    all_names: set[str],
) -> bool:
    """Return True if slide embeds a valid non-empty brand logo <p:pic> in the top-left header zone."""
    EMU_PER_PX = 9525.0
    for pic in slide_root.findall(".//p:pic", NS):
        cnv = pic.find("p:nvPicPr/p:cNvPr", NS)
        name = cnv.attrib.get("name", "") if cnv is not None else ""
        blip = pic.find(".//a:blip", NS)
        if blip is None:
            continue
        rid = blip.attrib.get(f"{{{NS['r']}}}embed", "")
        if not rid or rid not in srels_map:
            continue
        resolved = resolve_rel_target(rels_path, srels_map[rid])
        if resolved not in all_names or z.getinfo(resolved).file_size <= 0:
            continue
        if name == "IDRL_BRAND_LOGO":
            return True
        off = pic.find("p:spPr/a:xfrm/a:off", NS)
        ext = pic.find("p:spPr/a:xfrm/a:ext", NS)
        if off is not None and ext is not None:
            x = int(off.attrib.get("x", "0")) / EMU_PER_PX
            y = int(off.attrib.get("y", "0")) / EMU_PER_PX
            w = int(ext.attrib.get("cx", "0")) / EMU_PER_PX
            h = int(ext.attrib.get("cy", "0")) / EMU_PER_PX
            if x <= 260 and y <= 115 and 40 <= w <= 340 and 16 <= h <= 110:
                return True
    return False


def audit_pptx(
    pptx_path: str,
    expected_slides: int | None,
    expected_videos: list[int],
    forbid_terms: list[str],
    require_font: str | None,
    expect_placeholders: int | None,
    check_page_stamps: bool,
    check_repo_urls: bool,
    check_logos: bool = True,
    min_font_pt: float = 10.0,
    min_median_body_pt: float = 10.5,
    min_charts: int = 0,
    max_click_beats: int = 5,
) -> int:
    issues: list[str] = []
    videos_found: list[tuple[int, dict[str, bool]]] = []
    lnspc_risks = 0
    broken_links = 0
    placeholder_hits = 0
    logos_present = 0
    charts_count = 0
    transitions_count = 0
    animated_slides = 0
    non_matching_fonts: dict[str, int] = {}
    all_font_pts: list[float] = []
    body_font_pts: list[float] = []

    with zipfile.ZipFile(pptx_path, "r") as z:
        all_names = set(z.namelist())
        bad_xml: list[tuple[str, str]] = []
        for name in all_names:
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    ET.fromstring(z.read(name))
                except Exception as exc:
                    bad_xml.append((name, str(exc)))
        if bad_xml:
            issues.append(f"Bad XML files ({len(bad_xml)}): {bad_xml[:5]}")

        # Verify MP4 entries are uncompressed (ZIP_STORED == 0)
        for info in z.infolist():
            if info.filename.lower().endswith(".mp4") and info.compress_type != zipfile.ZIP_STORED:
                issues.append(f"MP4 not ZIP_STORED (compress_type={info.compress_type}): {info.filename}")

        if any(n.lower().endswith(".mp4") for n in all_names):
            ct_root = ET.fromstring(z.read("[Content_Types].xml"))
            has_mp4_ct = any(
                el.tag.endswith("}Default") and el.attrib.get("Extension", "").lower() == "mp4"
                for el in ct_root
            )
            if not has_mp4_ct:
                issues.append("[Content_Types].xml missing Default Extension='mp4'")

        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        rmap = {rel.attrib["Id"]: rel.attrib["Target"] for rel in pres_rels}
        sld_ids = pres.findall(".//p:sldIdLst/p:sldId", NS)
        total = len(sld_ids)

        if expected_slides is not None and total != expected_slides:
            issues.append(f"Slide count mismatch: expected {expected_slides}, got {total}")

        for idx, sld in enumerate(sld_ids, 1):
            rid = sld.attrib[f"{{{NS['r']}}}id"]
            target = rmap[rid].lstrip("/")
            if not target.startswith("ppt/"):
                target = "ppt/" + target
            if target not in all_names:
                broken_links += 1
                issues.append(f"P{idx:02d} slide target missing from archive: {target}")
                continue

            root = ET.fromstring(z.read(target))
            texts = [t.text for t in root.findall(".//a:t", NS) if t.text]
            full_text = " ".join(texts)

            placeholder_hits += len(PLACEHOLDER_RE.findall(full_text))

            if check_page_stamps and idx > 1:
                expected_stamp = f"{idx:02d} / {total}"
                if expected_stamp not in full_text:
                    issues.append(f"P{idx:02d} missing page stamp {expected_stamp!r}")

            if check_repo_urls:
                m = REPO_URL_RE.search(full_text)
                if m:
                    issues.append(f"P{idx:02d} visible slide contains repo URL: {m.group(0)!r}")

            for term in forbid_terms:
                if term in full_text:
                    issues.append(f"P{idx:02d} slide text contains forbidden term {term!r}")

            et_m = ETIQUETTE_RE.search(full_text)
            if et_m:
                issues.append(
                    f"P{idx:02d} slide text contains improper Chinese etiquette {et_m.group(0)!r} (敬谦错位) — "
                    f"replace with '汇报完毕 · 敬请各位领导批评指正！' (领导汇报) or '感谢倾听 · 欢迎交流探讨！' (技术交流)"
                )

            # Explicit font uniformity check
            if require_font:
                for tag_name in ("latin", "ea", "cs"):
                    for f_el in root.findall(f".//a:{tag_name}", NS):
                        tf = f_el.attrib.get("typeface", "").strip()
                        if not tf or tf.startswith("+"):
                            continue
                        if tf != require_font:
                            non_matching_fonts[tf] = non_matching_fonts.get(tf, 0) + 1

            # Single-line <a:lnSpc> vertical-sink risk check (centered OR tight-height box)
            for sp in root.findall(".//p:sp", NS):
                tx_body = sp.find("p:txBody", NS)
                if tx_body is None:
                    continue
                paras = tx_body.findall("a:p", NS)
                if len(paras) != 1:
                    continue
                p_pr = paras[0].find("a:pPr", NS)
                if p_pr is None or p_pr.find("a:lnSpc", NS) is None:
                    continue
                p_txt = "".join(t.text or "" for t in paras[0].findall(".//a:t", NS)).strip()
                if not p_txt:
                    continue
                body_pr = tx_body.find("a:bodyPr", NS)
                is_ctr = body_pr is not None and body_pr.attrib.get("anchor") == "ctr"
                ext = sp.find(".//p:spPr/a:xfrm/a:ext", NS)
                cy = int(ext.attrib.get("cy", "0")) if ext is not None else 0
                rpr = paras[0].find(".//a:rPr", NS)
                sz_hundredths = int(rpr.attrib.get("sz", "1800")) if rpr is not None and rpr.attrib.get("sz") else 1800
                # 1 pt = 12700 EMU; sz is in hundredths of a point -> sz * 127 EMU
                is_tight = cy > 0 and cy <= int(sz_hundredths * 127 * 2.15)
                if (is_ctr and len(p_txt) <= 24) or (is_tight and len(p_txt) <= 32):
                    lnspc_risks += 1

            # Minimum font-size readability check across shapes & table cells
            small_hits: list[tuple[float, str]] = []
            for r_el in root.findall(".//a:r", NS):
                t_el = r_el.find("a:t", NS)
                txt = (t_el.text or "").strip() if t_el is not None else ""
                if len(txt) < 2:
                    continue
                rpr = r_el.find("a:rPr", NS)
                if rpr is None or not rpr.attrib.get("sz"):
                    continue
                pt = int(rpr.attrib["sz"]) / 100.0
                all_font_pts.append(pt)
                if pt <= 18.0:
                    body_font_pts.append(pt)
                if min_font_pt > 0 and pt < min_font_pt - 0.05:
                    small_hits.append((pt, txt[:22]))
            if small_hits:
                worst_pt, worst_txt = min(small_hits, key=lambda item: item[0])
                issues.append(
                    f"P{idx:02d} has {len(small_hits)} tiny text run(s) < {min_font_pt:.1f}pt "
                    f"(smallest {worst_pt:.1f}pt: {worst_txt!r}) — raise size >= 14px (10.5pt) and trim text"
                )

            # Relationship target integrity + speaker notes + brand logo check
            rels_path = target.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            srels_map: dict[str, str] = {}
            if rels_path in all_names:
                srels = ET.fromstring(z.read(rels_path))
                for rel in srels:
                    if rel.attrib.get("TargetMode") == "External":
                        continue
                    rel_tgt = rel.attrib.get("Target", "")
                    if not rel_tgt:
                        continue
                    srels_map[rel.attrib.get("Id", "")] = rel_tgt
                    resolved = resolve_rel_target(rels_path, rel_tgt)
                    if resolved not in all_names:
                        broken_links += 1
                        issues.append(f"P{idx:02d} broken relationship target: {rel_tgt} -> {resolved}")
                    elif rel.attrib.get("Type", "").endswith("/notesSlide"):
                        nroot = ET.fromstring(z.read(resolved))
                        ntext = " ".join(t.text for t in nroot.findall(".//a:t", NS) if t.text)
                        for term in forbid_terms:
                            if term in ntext:
                                issues.append(f"P{idx:02d} speaker notes contain forbidden term {term!r}")
                        et_nm = ETIQUETTE_RE.search(ntext)
                        if et_nm:
                            issues.append(
                                f"P{idx:02d} speaker notes contain improper Chinese etiquette {et_nm.group(0)!r} (敬谦错位) — "
                                f"replace with '敬请批评指正' or '感谢倾听'"
                            )

            if _has_header_logo(root, srels_map, rels_path, z, all_names):
                logos_present += 1
            elif check_logos:
                issues.append(
                    f"P{idx:02d} missing top-left brand logo (<p:pic> in header zone) — "
                    f"use style_slide()/divider_slide()/build_cover_slide() or add_brand_logo(slide, dark=...)"
                )

            # Video structure & hlinkClick child-ordering check
            has_vf = root.find(".//a:videoFile", NS) is not None
            has_p14 = root.find(".//p14:media", NS) is not None
            has_timing = root.find(".//p:timing", NS) is not None
            has_hl = False
            hlink_order_ok = True
            for cnvpr in root.findall(".//p:pic/p:nvPicPr/p:cNvPr", NS):
                children = [el.tag.split("}")[-1] for el in list(cnvpr)]
                for el in cnvpr.findall("a:hlinkClick", NS):
                    if "ppaction://media" in el.attrib.get("action", ""):
                        has_hl = True
                        if "extLst" in children and children.index("hlinkClick") > children.index("extLst"):
                            hlink_order_ok = False
            if has_vf or has_p14:
                info = {
                    "hlink": has_hl,
                    "hlinkOrderOk": hlink_order_ok,
                    "videoFile": has_vf,
                    "p14media": has_p14,
                    "timing": has_timing,
                }
                videos_found.append((idx, info))
                if not all(info.values()):
                    issues.append(f"P{idx:02d} incomplete video OOXML: {info}")

            # Slide OOXML child order + Motion / Transition / Animation integrity check
            sld_rank = {"cSld": 1, "clrMapOvr": 2, "transition": 3, "AlternateContent": 3, "timing": 4, "extLst": 5}
            last_rank = 0
            has_trans = False
            for ch in list(root):
                lt = ch.tag.split("}")[-1]
                if lt == "transition" or (lt == "AlternateContent" and ch.find(".//p:transition", NS) is not None):
                    has_trans = True
                rk = sld_rank.get(lt, 0)
                if rk:
                    if rk < last_rank:
                        issues.append(f"P{idx:02d} invalid <p:sld> child element order near <{lt}> (triggers PowerPoint repair)")
                    last_rank = rk
            if has_trans:
                transitions_count += 1

            timing_el = root.find("p:timing", NS)
            if timing_el is not None:
                # Collect every valid shape id on this slide
                valid_spids = {
                    cnv.attrib["id"]
                    for cnv in root.findall(".//p:cNvPr", NS)
                    if cnv.attrib.get("id")
                }
                dangling = sorted({
                    tgt.attrib["spid"]
                    for tgt in timing_el.findall(".//p:spTgt", NS)
                    if tgt.attrib.get("spid") and tgt.attrib["spid"] not in valid_spids
                })
                if dangling:
                    issues.append(f"P{idx:02d} animation targets missing shape id(s): {dangling[:5]}")

                entr_nodes = timing_el.findall(".//p:cTn[@presetClass='entr']", NS)
                if entr_nodes:
                    animated_slides += 1
                    forbidden_presets = {"26", "37", "47", "53"}  # bounce, swivel, spin, pinwheel
                    bad_p = sorted({
                        n.attrib.get("presetID", "")
                        for n in entr_nodes
                        if n.attrib.get("presetID", "") in forbidden_presets
                    })
                    if bad_p:
                        issues.append(f"P{idx:02d} uses tacky/forbidden animation presetID(s): {bad_p}")

                    click_beats = len(timing_el.findall(".//p:cTn[@nodeType='clickEffect']", NS))
                    if max_click_beats > 0 and click_beats > max_click_beats:
                        issues.append(
                            f"P{idx:02d} has too many click beats ({click_beats} > {max_click_beats}) — group cards into 2–4 logical beats"
                        )

        found_video_slides = [v[0] for v in videos_found]
        for exp_v in expected_videos:
            if exp_v not in found_video_slides:
                issues.append(f"Expected embedded video missing on P{exp_v:02d}")

        if require_font and non_matching_fonts:
            issues.append(f"Non-{require_font} explicit fonts found: {non_matching_fonts}")

        if expect_placeholders is not None and placeholder_hits != expect_placeholders:
            issues.append(
                f"Placeholder count changed: expected {expect_placeholders}, found {placeholder_hits}"
            )

        # Native PowerPoint chart XML integrity check (axId unsigned + readable font sizes)
        chart_files = sorted(n for n in all_names if n.startswith("ppt/charts/chart") and n.endswith(".xml"))
        charts_count = len(chart_files)
        for cf in chart_files:
            croot = ET.fromstring(z.read(cf))
            neg_ids = [
                el.attrib.get("val", "")
                for tag in ("axId", "crossAx")
                for el in croot.findall(f".//c:{tag}", NS)
                if el.attrib.get("val", "").startswith("-")
            ]
            if neg_ids:
                issues.append(f"Chart {cf} contains signed negative axId/crossAx {neg_ids[:4]} (breaks strict OpenXML)")
            if min_font_pt > 0:
                chart_min_pt = min(min_font_pt - 0.5, 9.5)
                tiny_chart_pts = [
                    int(el.attrib["sz"]) / 100.0
                    for el in croot.findall(".//a:defRPr", NS) + croot.findall(".//a:rPr", NS)
                    if el.attrib.get("sz") and (int(el.attrib["sz"]) / 100.0) < chart_min_pt - 0.05
                ]
                if tiny_chart_pts:
                    issues.append(f"Chart {cf} has tiny text ({min(tiny_chart_pts):.1f}pt < {chart_min_pt:.1f}pt)")
        if min_charts > 0 and charts_count < min_charts:
            issues.append(f"Chart count below target: expected >= {min_charts} native charts, found {charts_count}")

        min_seen_pt = min(all_font_pts) if all_font_pts else 0.0
        median_body_pt = statistics.median(body_font_pts) if body_font_pts else 0.0
        if min_median_body_pt > 0 and body_font_pts and median_body_pt < min_median_body_pt - 0.05:
            issues.append(
                f"Deck median body font size too small ({median_body_pt:.1f}pt < {min_median_body_pt:.1f}pt) — "
                f"use TYPE['body'] (16px=12pt) or TYPE['compact'] (14.5px=10.9pt)"
            )

    print(
        f"AUDIT SUMMARY: BadXML={len(bad_xml)} Slides={total} Logos={logos_present}/{total} Charts={charts_count} "
        f"Transitions={transitions_count}/{total} Animated={animated_slides}/{total} "
        f"MinFontPt={min_seen_pt:.1f} MedianBodyPt={median_body_pt:.1f} Videos={found_video_slides} "
        f"BrokenLinks={broken_links} LnSpcRisk={lnspc_risks} Placeholders={placeholder_hits} Issues={len(issues)}"
    )
    for vid_idx, vinfo in videos_found:
        print(f"  Video P{vid_idx:02d}: {vinfo}")
    for iss in issues:
        print(f"  [ISSUE] {iss}")

    return 0 if not issues else 1


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit an IDRL PPTX deck for OOXML, media, font, and consistency invariants.")
    parser.add_argument("pptx", help="Path to the .pptx file")
    parser.add_argument("--expected-slides", type=int, default=None, help="Expected total slide count")
    parser.add_argument("--expected-videos", type=int, nargs="*", default=[], help="1-based slide numbers expected to embed video")
    parser.add_argument("--forbid", action="append", default=[], help="Stale or forbidden term to flag in slides and notes (repeatable)")
    parser.add_argument("--require-font", default=None, help="Require every explicit font face to match this family (e.g. 'Microsoft YaHei')")
    parser.add_argument("--expect-placeholders", type=int, default=None, help="Expected count of '待补充/配图占位' markers to verify untouched placeholders")
    parser.add_argument("--no-page-stamps", action="store_true", help="Skip checking 'NN / TOTAL' page footer stamps")
    parser.add_argument("--allow-repo-urls", action="store_true", help="Allow GitHub/GitLab URLs on visible slides")
    parser.add_argument("--no-logo-check", action="store_true", help="Skip checking top-left brand logo on cover & every slide")
    parser.add_argument("--min-font-pt", type=float, default=10.0, help="Minimum allowed text size in PowerPoint pt (default 10.0; 0 to disable)")
    parser.add_argument("--min-median-body-pt", type=float, default=10.5, help="Minimum deck median body font size in pt (default 10.5; 0 to disable)")
    parser.add_argument("--min-charts", type=int, default=0, help="Require at least N native PowerPoint charts (default 0)")
    parser.add_argument("--max-click-beats", type=int, default=5, help="Max allowed click beats per slide (default 5; 0 to disable)")
    args = parser.parse_args()

    code = audit_pptx(
        pptx_path=args.pptx,
        expected_slides=args.expected_slides,
        expected_videos=args.expected_videos,
        forbid_terms=args.forbid,
        require_font=args.require_font,
        expect_placeholders=args.expect_placeholders,
        check_page_stamps=not args.no_page_stamps,
        check_repo_urls=not args.allow_repo_urls,
        check_logos=not args.no_logo_check,
        min_font_pt=args.min_font_pt,
        min_median_body_pt=args.min_median_body_pt,
        min_charts=args.min_charts,
        max_click_beats=args.max_click_beats,
    )
    sys.exit(code)


if __name__ == "__main__":
    main()
