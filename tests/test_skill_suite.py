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


if __name__ == "__main__":
    unittest.main()
