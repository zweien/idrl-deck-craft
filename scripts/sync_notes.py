"""Bidirectional Markdown speaker script <-> PPTX notesSlides sync & drift checker (Python stdlib, zero deps).

Eliminates stale-terminology drift between your Markdown speaker script and embedded PPTX speaker notes.

Supported Markdown headings:
    #### P01｜封面：...
    #### P15–P16｜内网核心自研：...   (maps to P15; optionally repeats or skips range end)
Spoken text is extracted from blockquote lines (`> ...`) directly under each slide heading.

Usage:
    # Check drift between Markdown script and PPTX notes
    python scripts/sync_notes.py deck.pptx --script script.md --diff

    # Push Markdown script spoken blocks into PPTX speaker notes (atomic write)
    python scripts/sync_notes.py deck.pptx --script script.md --push [--out synced.pptx]

    # Export current PPTX speaker notes to Markdown
    python scripts/sync_notes.py deck.pptx --export notes-dump.md
"""

from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

for prefix, uri in [
    ("p", NS_P),
    ("a", NS_A),
    ("r", NS_R),
]:
    ET.register_namespace(prefix, uri)

HEADING_RE = re.compile(r"^#{2,4}\s+P(\d{1,2})(?:\s*[–\-~]\s*P?(\d{1,2}))?\s*[｜|：:\s]*(.*)$")
MD_CLEAN_RE = re.compile(r"\*\*([^*]+)\*\*|`([^`]+)`")


def to_xml(root: ET.Element, default_ns: str | None = None) -> bytes:
    if default_ns:
        ET.register_namespace("", default_ns)
    out = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    if default_ns:
        ET.register_namespace("", "")
    return out


def parse_markdown_script(md_path: Path) -> dict[int, str]:
    """Parse per-slide spoken text from a Markdown speaker script."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    slides: dict[int, list[str]] = {}
    current_nums: list[int] = []

    for line in lines:
        m = HEADING_RE.match(line.strip())
        if m:
            start = int(m.group(1))
            end = int(m.group(2)) if m.group(2) else start
            current_nums = list(range(start, end + 1))
            for n in current_nums:
                slides.setdefault(n, [])
            continue
        if line.strip().startswith("#") and not line.strip().startswith("####"):
            current_nums = []
            continue
        if current_nums and re.match(r"^\s*>\s+", line):
            body = re.sub(r"^\s*>\s+", "", line).strip()
            body = MD_CLEAN_RE.sub(lambda mm: mm.group(1) or mm.group(2), body)
            if body:
                slides[current_nums[0]].append(body)

    return {num: "\n".join(parts).strip() for num, parts in slides.items() if parts}


def get_ordered_slides(zf: zipfile.ZipFile) -> list[str]:
    pres = ET.fromstring(zf.read("ppt/presentation.xml"))
    rels = {el.attrib["Id"]: el.attrib["Target"] for el in ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))}
    ordered: list[str] = []
    for sld in pres.findall(f".//{{{NS_P}}}sldIdLst/{{{NS_P}}}sldId"):
        rid = sld.attrib[f"{{{NS_R}}}id"]
        target = rels[rid].lstrip("/")
        if not target.startswith("ppt/"):
            target = "ppt/" + target
        ordered.append(target)
    return ordered


def find_notes_path(zf: zipfile.ZipFile, slide_path: str) -> str | None:
    rels_path = slide_path.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
    if rels_path not in zf.namelist():
        return None
    for rel in ET.fromstring(zf.read(rels_path)):
        if rel.attrib.get("Type", "").endswith("/notesSlide"):
            nt = rel.attrib["Target"].lstrip("/")
            return "ppt/" + nt[3:] if nt.startswith("../") else (nt if nt.startswith("ppt/") else "ppt/" + nt)
    return None


def extract_notes_text(xml_bytes: bytes) -> str:
    root = ET.fromstring(xml_bytes)
    paras: list[str] = []
    for sp in root.findall(f".//{{{NS_P}}}sp"):
        ph = sp.find(f".//{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
        if ph is not None and ph.attrib.get("type") == "sldNum":
            continue
        tx = sp.find(f"{{{NS_P}}}txBody")
        if tx is None:
            continue
        for p in tx.findall(f"{{{NS_A}}}p"):
            txt = "".join(t.text or "" for t in p.findall(f".//{{{NS_A}}}t")).strip()
            if txt:
                paras.append(txt)
    return "\n".join(paras).strip()


def replace_notes_text(xml_bytes: bytes, new_text: str) -> bytes:
    root = ET.fromstring(xml_bytes)
    target_tx = None
    for sp in root.findall(f".//{{{NS_P}}}sp"):
        ph = sp.find(f".//{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
        if ph is not None and ph.attrib.get("type") == "body":
            target_tx = sp.find(f"{{{NS_P}}}txBody")
            break
    if target_tx is None:
        for sp in root.findall(f".//{{{NS_P}}}sp"):
            ph = sp.find(f".//{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
            if ph is not None and ph.attrib.get("type") == "sldNum":
                continue
            tx = sp.find(f"{{{NS_P}}}txBody")
            if tx is not None:
                target_tx = tx
                break
    if target_tx is None:
        return xml_bytes

    for old_p in list(target_tx.findall(f"{{{NS_A}}}p")):
        target_tx.remove(old_p)
    for line in (new_text.splitlines() or [""]):
        p = ET.SubElement(target_tx, f"{{{NS_A}}}p")
        r = ET.SubElement(p, f"{{{NS_A}}}r")
        ET.SubElement(r, f"{{{NS_A}}}rPr", {"lang": "zh-CN"})
        t = ET.SubElement(r, f"{{{NS_A}}}t")
        t.text = line
    return to_xml(root)


def cmd_export(pptx_path: Path, out_md: Path) -> None:
    lines = [f"# Exported PPTX Speaker Notes ({pptx_path.name})\n"]
    with zipfile.ZipFile(pptx_path, "r") as zf:
        slides = get_ordered_slides(zf)
        for idx, sp in enumerate(slides, 1):
            np = find_notes_path(zf, sp)
            note = extract_notes_text(zf.read(np)) if np and np in zf.namelist() else ""
            lines.append(f"#### P{idx:02d}｜Slide {idx:02d}")
            if note:
                for para in note.splitlines():
                    lines.append(f"> {para}")
            else:
                lines.append("> *(空备注)*")
            lines.append("")
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text("\n".join(lines), encoding="utf-8")
    print(f"Exported notes for {len(slides)} slides -> {out_md}")


def cmd_diff(pptx_path: Path, script_path: Path) -> int:
    md_notes = parse_markdown_script(script_path)
    drifts = 0
    matched = 0
    missing_in_pptx = 0
    with zipfile.ZipFile(pptx_path, "r") as zf:
        slides = get_ordered_slides(zf)
        for idx, sp in enumerate(slides, 1):
            if idx not in md_notes:
                continue
            np = find_notes_path(zf, sp)
            pptx_note = extract_notes_text(zf.read(np)) if np and np in zf.namelist() else ""
            md_norm = re.sub(r"\s+", "", md_notes[idx])
            px_norm = re.sub(r"\s+", "", pptx_note)
            if not px_norm:
                missing_in_pptx += 1
                print(f"[EMPTY ] P{idx:02d}: PPTX has no note; Markdown has {len(md_norm)} chars")
            elif md_norm == px_norm:
                matched += 1
            else:
                drifts += 1
                print(f"[DRIFT ] P{idx:02d}: PPTX ({len(px_norm)} chars) != Markdown ({len(md_norm)} chars)")
    print(f"NOTES DIFF SUMMARY: Matched={matched} Drifted={drifts} EmptyInPPTX={missing_in_pptx} (Markdown slides={len(md_notes)})")
    return 0 if (drifts == 0 and missing_in_pptx == 0) else 1


def cmd_push(pptx_path: Path, script_path: Path, out_path: Path | None) -> None:
    md_notes = parse_markdown_script(script_path)
    target_out = out_path or pptx_path
    out_dir = target_out.resolve().parent
    out_dir.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(suffix=".pptx", dir=str(out_dir))
    os.close(fd)

    updated = 0
    skipped_no_part = []
    try:
        with zipfile.ZipFile(pptx_path, "r") as zin:
            slides = get_ordered_slides(zin)
            overrides: dict[str, bytes] = {}
            for idx, sp in enumerate(slides, 1):
                if idx not in md_notes:
                    continue
                np = find_notes_path(zin, sp)
                if np and np in zin.namelist():
                    overrides[np] = replace_notes_text(zin.read(np), md_notes[idx])
                    updated += 1
                else:
                    skipped_no_part.append(idx)

            with zipfile.ZipFile(tmp_name, "w") as zout:
                for item in zin.infolist():
                    data = overrides.get(item.filename, zin.read(item.filename))
                    zout.writestr(item, data, compress_type=item.compress_type)

        shutil.copy2(tmp_name, target_out)
        print(f"Synced Markdown speaker script -> PPTX notes: updated={updated}, skipped_without_notesPart={skipped_no_part} -> {target_out}")
    finally:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path, help="Target PPTX file")
    parser.add_argument("--script", type=Path, default=None, help="Markdown speaker script path (required for --diff / --push)")
    parser.add_argument("--diff", action="store_true", help="Compare Markdown script against PPTX speaker notes")
    parser.add_argument("--push", action="store_true", help="Write Markdown script spoken blocks into PPTX notesSlides")
    parser.add_argument("--out", type=Path, default=None, help="Output PPTX path for --push (defaults to in-place)")
    parser.add_argument("--export", type=Path, default=None, help="Export PPTX speaker notes to a Markdown file")
    args = parser.parse_args()

    if args.export:
        cmd_export(args.pptx, args.export)
        return
    if not args.script:
        parser.error("--script is required for --diff or --push")
    if args.push:
        cmd_push(args.pptx, args.script, args.out)
    elif args.diff:
        sys.exit(cmd_diff(args.pptx, args.script))
    else:
        parser.error("Specify one of --diff, --push, or --export")


if __name__ == "__main__":
    main()
