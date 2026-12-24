"""Automated regression test suite for idrl-deck-craft (Python unittest, zero extra test deps).

Run:
    python -m unittest discover -s tests -v
"""

from __future__ import annotations

import io
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from PIL import Image

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
EXAMPLES_DIR = SKILL_ROOT / "examples"
sys.path.insert(0, str(SCRIPTS_DIR))

import audit_deck
import embed_video
import export_pdf
import idrl_slide_kit as kit
import ingest_pptx
import make_contact_sheet
import merge_slides
import search_icons
import sync_notes


class IdlDeckCraftSuite(unittest.TestCase):
    def test_01_icon_catalog_and_search(self) -> None:
        cat = kit.load_icon_catalog()
        self.assertGreaterEqual(cat["count"], 187)
        hits = search_icons.search_icons("导弹 卫星", limit=5)
        self.assertTrue(len(hits) >= 2)
        ids = {h["id"] for h in hits}
        self.assertTrue(any("missile" in i or "satellite" in i for i in ids))

        # Verify friendly suggestion on typo
        with self.assertRaises(FileNotFoundError) as ctx:
            kit.load_icon("jet-fighterrr")
        self.assertIn("jet-fighter", str(ctx.exception))

    def test_02_fallback_png_masks_are_non_blank(self) -> None:
        # Monochrome icon tinting produces crisp visible pixels (not blank transparent PNG!)
        svg = kit.load_icon("jet-fighter", kit.C["cyan"])
        png_bytes = kit._svg_fallback_png_bytes(svg)
        with Image.open(io.BytesIO(png_bytes)) as im:
            self.assertEqual(im.size, (128, 128))
            alpha_extrema = im.getchannel("A").getextrema()
            self.assertGreater(alpha_extrema[1], 200, "Tinted fallback PNG must contain visible pixels")

        # Multi-color brand logo PNG fallback exists and is non-blank
        logo_svg = kit.load_logo("deepseek")
        logo_png = kit._svg_fallback_png_bytes(logo_svg)
        with Image.open(io.BytesIO(logo_png)) as im:
            self.assertGreater(im.getchannel("A").getextrema()[1], 200)

    def test_03_showcase_deck_build_audit_ingest_notes_merge(self) -> None:
        with tempfile.TemporaryDirectory(prefix="idrl_ci_") as tmp:
            tmp_dir = Path(tmp)
            deck_path = tmp_dir / "showcase.pptx"

            # 1) Build 6-slide showcase deck via CLI
            res = subprocess.run(
                [sys.executable, str(EXAMPLES_DIR / "sample_showcase_deck.py"), str(deck_path)],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertTrue(deck_path.is_file(), res.stdout + res.stderr)

            # 2) Audit OOXML, fonts, links, lnSpc, stamps
            code = audit_deck.audit_pptx(
                pptx_path=str(deck_path),
                expected_slides=6,
                expected_videos=[],
                forbid_terms=["AeroSpec", "22 Skill"],
                require_font="Microsoft YaHei",
                expect_placeholders=0,
                check_page_stamps=True,
                check_repo_urls=True,
            )
            self.assertEqual(code, 0, "Showcase deck must pass audit_deck with 0 issues")

            # Verify native chart & native table XML exist inside P03
            with zipfile.ZipFile(deck_path, "r") as zf:
                names = zf.namelist()
                self.assertTrue(any(n.startswith("ppt/charts/chart") for n in names), "Native chart missing")
                self.assertTrue(any(n.endswith(".svg") for n in names), "Native SVG icon missing")
                s3_xml = zf.read("ppt/slides/slide3.xml").decode("utf-8")
                self.assertIn("<a:tbl", s3_xml, "Native table missing on P03")

            # 3) Ingest PPTX back into outline + manifest + media/
            ingest_dir = tmp_dir / "ingested"
            manifest = ingest_pptx.ingest_pptx(deck_path, ingest_dir)
            self.assertEqual(manifest["slideCount"], 6)
            self.assertTrue((ingest_dir / "ingested-outline.md").is_file())
            self.assertTrue((ingest_dir / "ingested-manifest.json").is_file())
            self.assertGreaterEqual(len(manifest["slides"][2]["tables"]), 1, "Ingest must extract P03 native table")

            # 4) Sync speaker notes round-trip (--export -> edit -> --diff detects drift -> --push -> --diff clean)
            notes_md = tmp_dir / "notes.md"
            sync_notes.cmd_export(deck_path, notes_md)
            self.assertEqual(sync_notes.cmd_diff(deck_path, notes_md), 0)

            edited_md = notes_md.read_text(encoding="utf-8").replace("第四页展示声明式双板块总览矩阵。", "更新后的第四页实测备注。")
            notes_md.write_text(edited_md, encoding="utf-8")
            self.assertEqual(sync_notes.cmd_diff(deck_path, notes_md), 1, "Diff must catch edited note drift")

            synced_pptx = tmp_dir / "showcase-synced.pptx"
            sync_notes.cmd_push(deck_path, notes_md, synced_pptx)
            self.assertEqual(sync_notes.cmd_diff(synced_pptx, notes_md), 0, "Diff must be 0 after --push")

            # 5) Merge overlay slide & trim deck from 6 -> 5 slides
            merged_pptx = tmp_dir / "merged-5.pptx"
            merge_slides.merge_decks(
                base_pptx=str(deck_path),
                overlay_pptx=str(synced_pptx),
                replace_map={4: 4},
                total=5,
                section_tags={1: "OPENING", 2: "ARCHITECTURE", 3: "DATA", 4: "OVERVIEW", 5: "IMPACT"},
                out_pptx=str(merged_pptx),
            )
            self.assertEqual(
                audit_deck.audit_pptx(str(merged_pptx), 5, [], [], "Microsoft YaHei", None, True, True),
                0,
                "Merged 5-slide deck must pass full audit",
            )

    def test_04_contact_sheet_and_pillow_pdf_and_spoken_counter(self) -> None:
        with tempfile.TemporaryDirectory(prefix="idrl_aux_") as tmp:
            tmp_dir = Path(tmp)
            # Generate 4 dummy 16:9 PNG slides
            for i in range(1, 5):
                im = Image.new("RGB", (640, 360), (32 + i * 20, 54 + i * 15, 99 + i * 10))
                im.save(tmp_dir / f"slide-{i:02d}.png")

            cs = make_contact_sheet.build_contact_sheet(tmp_dir, tmp_dir / "contact.png", cols=2, thumb_w=320)
            self.assertTrue(cs.is_file() and cs.stat().st_size > 1000)

            pdf_out = tmp_dir / "pillow.pdf"
            export_pdf.export_with_pillow([tmp_dir / f"slide-{i:02d}.png" for i in range(1, 5)], pdf_out)
            self.assertTrue(pdf_out.is_file() and pdf_out.stat().st_size > 1000)

            # Test count_spoken_chars.py CLI
            md = tmp_dir / "script.md"
            md.write_text("# 讲稿\n> **元信息**：跳过\n#### P01｜开场\n> 各位领导好，今天汇报智能设计与数字化转型进展。\n", encoding="utf-8")
            res = subprocess.run(
                [sys.executable, str(SCRIPTS_DIR / "count_spoken_chars.py"), str(md), "--target-minutes", "1"],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertIn("Spoken chars :", res.stdout)

    def test_05_pure_python_offline_pack_html_builder(self) -> None:
        with tempfile.TemporaryDirectory(prefix="idrl_pack_") as tmp:
            res = subprocess.run(
                [sys.executable, str(SCRIPTS_DIR / "build_offline_pack.py"), "--out-dir", tmp, "--html-only"],
                capture_output=True,
                text=True,
                check=True,
            )
            html_file = Path(tmp) / "IDRL-离线图标速查器.html"
            self.assertTrue(html_file.is_file() and html_file.stat().st_size > 100_000, res.stdout)

    def test_06_logo_enforcement_and_font_floor_guardrails(self) -> None:
        with tempfile.TemporaryDirectory(prefix="idrl_guard_") as tmp:
            tmp_dir = Path(tmp)

            # A) Missing logo on P01 must FAIL audit_deck
            prs_no_logo = kit.open_blank_deck()
            s_no_logo = kit.add_blank_slide(prs_no_logo)
            kit.text(s_no_logo, "缺少品牌 Logo 的封面测试", 64, 120, 900, 50, size=kit.TYPE["title"], bold=True)
            p_no_logo = tmp_dir / "no-logo.pptx"
            kit.save_deck(prs_no_logo, p_no_logo)
            self.assertEqual(
                audit_deck.audit_pptx(str(p_no_logo), 1, [], [], "Microsoft YaHei", None, False, True),
                1,
                "Audit must FAIL when cover/slide is missing top-left brand logo",
            )

            # B) Microscopic text (8pt via raw bypass) must FAIL audit_deck
            prs_tiny = kit.open_blank_deck()
            s_tiny = kit.add_blank_slide(prs_tiny)
            kit.add_brand_logo(s_tiny, dark=False)
            kit.text(s_tiny, "这是一段过小的八号字测试内容", 64, 200, 600, 40, size_pt=8.0, allow_small=True)
            p_tiny = tmp_dir / "tiny-font.pptx"
            kit.save_deck(prs_tiny, p_tiny)
            self.assertEqual(
                audit_deck.audit_pptx(str(p_tiny), 1, [], [], "Microsoft YaHei", None, False, True),
                1,
                "Audit must FAIL when slide contains microscopic <10pt text",
            )

            # C) kit.text() auto-floors tiny size=10 up to 14px (10.5pt), size_pt=14 sets 14pt, and with logo PASSES
            prs_ok = kit.open_blank_deck()
            s_ok = kit.add_blank_slide(prs_ok)
            kit.add_brand_logo(s_ok, dark=True)
            tb_clamped = kit.text(s_ok, "自动兜底防过小字号测试", 64, 200, 600, 40, size=10.0)
            tb_direct_pt = kit.text(s_ok, "直接按 PowerPoint pt 传参测试", 64, 260, 600, 40, size_pt=14.0)
            self.assertGreaterEqual(tb_clamped.text_frame.paragraphs[0].runs[0].font.size.pt, 10.4)
            self.assertAlmostEqual(tb_direct_pt.text_frame.paragraphs[0].runs[0].font.size.pt, 14.0, places=1)
            p_ok = tmp_dir / "ok-guardrail.pptx"
            kit.save_deck(prs_ok, p_ok)
            self.assertEqual(
                audit_deck.audit_pptx(str(p_ok), 1, [], [], "Microsoft YaHei", None, False, True),
                0,
                "Slide with brand logo and floored readable fonts must PASS audit_deck",
            )

    def test_07_v14_all_eight_native_charts_and_builders(self) -> None:
        with tempfile.TemporaryDirectory(prefix="idrl_charts_") as tmp:
            deck_path = Path(tmp) / "charts-showcase.pptx"
            res = subprocess.run(
                [sys.executable, str(EXAMPLES_DIR / "sample_charts_showcase.py"), str(deck_path)],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertTrue(deck_path.is_file(), res.stdout + res.stderr)

            # Audit all 8 slides: 8/8 logos, >= 10 native charts, zero negative axIds, readable fonts
            code = audit_deck.audit_pptx(
                pptx_path=str(deck_path),
                expected_slides=8,
                expected_videos=[],
                forbid_terms=[],
                require_font="Microsoft YaHei",
                expect_placeholders=0,
                check_page_stamps=True,
                check_repo_urls=True,
                min_charts=10,
            )
            self.assertEqual(code, 0, "8-slide v1.4 native charts showcase must pass full audit with 0 issues")

            # Verify key OOXML chart tags across the 10 generated chart parts
            with zipfile.ZipFile(deck_path, "r") as zf:
                chart_xmls = [
                    zf.read(n).decode("utf-8")
                    for n in zf.namelist()
                    if n.startswith("ppt/charts/chart") and n.endswith(".xml")
                ]
                self.assertEqual(len(chart_xmls), 10)
                joined = "\n".join(chart_xmls)
                for expected_tag in (
                    "<c:barChart",
                    "<c:lineChart",
                    "<c:doughnutChart",
                    "<c:radarChart",
                    "<c:scatterChart",
                    "<c:bubbleChart",
                    "<c:areaChart",
                ):
                    self.assertIn(expected_tag, joined, f"Missing native OOXML chart tag: {expected_tag}")

    def test_08_v15_native_motion_transitions_and_video_coexistence(self) -> None:
        with tempfile.TemporaryDirectory(prefix="idrl_motion_") as tmp:
            tmp_dir = Path(tmp)

            # A) Verify Morph transition (<mc:AlternateContent> + Fade fallback) + entrance beats + MP4 video coexistence
            prs = kit.open_blank_deck()
            s = kit.add_blank_slide(prs)
            kit.style_slide(s, slide_num=1, total=1, section="VIDEO", title="动效与视频共存实测", sub="入场动效与点击播放 MP4 和平共处", motion="auto")
            kit.set_slide_transition(s, kind="morph", duration_ms=500)

            b0 = len(s.shapes)
            card = kit.panel(s, 64, 210, 480, 320, kit.C["pale"], kit.C["rule"], 12)
            kit.set_morph_tag(card, "demo_card")
            kit.text(s, "左侧要点在开页自动淡入", 88, 240, 430, 60, size=kit.TYPE["body"])
            card_shps = list(s.shapes)[b0:]

            # Poster image wide enough (> 4,500,000 EMU ~ 472px) for embed_video.py
            poster_path = tmp_dir / "poster.png"
            Image.new("RGB", (640, 360), (32, 54, 99)).save(poster_path)
            b1 = len(s.shapes)
            kit.add_image_contain(s, poster_path, 580, 210, 620, 348)
            poster_shps = list(s.shapes)[b1:]

            kit.apply_entrance_beats(
                s,
                [
                    {"shapes": card_shps, "effect": "float_up", "trigger": "auto"},
                    {"shapes": poster_shps, "effect": "fade", "trigger": "click"},
                ],
                mode="hybrid",
                transition="morph",
            )
            base_pptx = tmp_dir / "animated.pptx"
            kit.save_deck(prs, base_pptx)

            # Embed a dummy MP4 onto the ALREADY-animated slide
            fake_mp4 = tmp_dir / "demo.mp4"
            fake_mp4.write_bytes(b"\x00\x00\x00\x18ftypmp42" + b"\x00" * 1024)
            vid_pptx = tmp_dir / "animated-with-video.pptx"
            embed_video.embed_video_in_pptx(str(base_pptx), slide_num=1, video_path=str(fake_mp4), out_path=str(vid_pptx))

            # Must pass full audit INCLUDING expected_videos=[1], valid <p:sld> child order & zero dangling spids!
            self.assertEqual(
                audit_deck.audit_pptx(str(vid_pptx), 1, [1], [], "Microsoft YaHei", None, False, True),
                0,
                "Animated slide with embedded MP4 video must pass full OOXML + video + motion audit",
            )

            with zipfile.ZipFile(vid_pptx, "r") as zf:
                s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
                self.assertIn("p159:morph", s1)
                self.assertIn("mc:Fallback", s1)
                self.assertIn('nodeType="mainSeq"', s1)
                self.assertIn("<p:video>", s1)
                self.assertIn("!!demo_card", s1)

            # B) Verify audit_deck catches excessive click beats (> 5)
            prs_busy = kit.open_blank_deck()
            sb = kit.add_blank_slide(prs_busy)
            kit.style_slide(sb, slide_num=1, total=1, section="TEST", title="过度分拍测试", sub="校验单页点击拍数上限门禁", motion="none")
            many_beats = []
            for i in range(6):
                tb = kit.text(sb, f"第 {i + 1} 拍要点", 64, 210 + i * 50, 500, 36, size=kit.TYPE["body"])
                many_beats.append({"shapes": [tb], "effect": "fade", "trigger": "click"})
            kit.apply_entrance_beats(sb, many_beats, mode="click", transition="fade")
            busy_pptx = tmp_dir / "too-many-clicks.pptx"
            kit.save_deck(prs_busy, busy_pptx)
            self.assertEqual(
                audit_deck.audit_pptx(str(busy_pptx), 1, [], [], "Microsoft YaHei", None, False, True, max_click_beats=5),
                1,
                "Audit must FAIL when a slide exceeds max_click_beats",
            )

            # C) Verify audit_deck flags improper Chinese closing etiquette ('谢谢聆听')
            prs_et = kit.open_blank_deck()
            se = kit.add_blank_slide(prs_et)
            kit.style_slide(se, slide_num=1, total=1, section="CLOSING", title="汇报总结", sub="收尾页礼仪校验测试", motion="none")
            kit.text(se, "谢谢聆听！", 64, 240, 400, 48, size=kit.TYPE["title"])
            et_pptx = tmp_dir / "bad-etiquette.pptx"
            kit.save_deck(prs_et, et_pptx)
            self.assertEqual(
                audit_deck.audit_pptx(str(et_pptx), 1, [], [], "Microsoft YaHei", None, False, True),
                1,
                "Audit must FAIL when slide uses improper '谢谢聆听'",
            )

    def test_09_v16_four_engineering_builders_and_24_equipment_icons(self) -> None:
        cat = kit.load_icon_catalog()
        self.assertGreaterEqual(cat["count"], 211, "Icon catalog must include the 24 new 2px equipment icons (>=211)")
        for sample_id in ("hypersonic-vehicle", "flying-wing-uav", "space-station", "uav-swarm", "phased-array", "usv-boat"):
            svg = kit.load_icon(sample_id, kit.C["cyan"])
            png = kit._svg_fallback_png_bytes(svg)
            with Image.open(io.BytesIO(png)) as im:
                self.assertEqual(im.size, (128, 128))
                self.assertGreater(im.getchannel("A").getextrema()[1], 200, f"Mask blank for {sample_id}")

        with tempfile.TemporaryDirectory(prefix="idrl_v16_") as tmp:
            deck_path = Path(tmp) / "eng-showcase.pptx"
            res = subprocess.run(
                [sys.executable, str(EXAMPLES_DIR / "sample_engineering_diagrams.py"), str(deck_path)],
                capture_output=True,
                text=True,
                check=True,
            )
            self.assertTrue(deck_path.is_file(), res.stdout + res.stderr)
            code = audit_deck.audit_pptx(
                pptx_path=str(deck_path),
                expected_slides=6,
                expected_videos=[],
                forbid_terms=[],
                require_font="Microsoft YaHei",
                expect_placeholders=1,  # P02 intentional dark 16:9 media placeholder
                check_page_stamps=True,
                check_repo_urls=True,
            )
            self.assertEqual(code, 0, "6-slide v1.6 engineering diagram showcase must pass full audit with 0 issues")


if __name__ == "__main__":
    unittest.main()
