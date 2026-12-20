"""Ingest any legacy/colleague PPTX into structured Markdown outline, JSON manifest, and extracted media.

Eliminates ad-hoc one-off unpacking scripts when restyling or merging existing decks into IDRL VI.
Pure Python 3 standard library (uses Pillow when installed to report exact image pixel dimensions).

Usage:
    python scripts/ingest_pptx.py legacy-deck.pptx --out-dir ./ingested
"""

from __future__ import annotations

import argparse
import io
import json
import posixpath
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def resolve_target(rels_path: str, target: str) -> str:
    base_dir = posixpath.dirname(posixpath.dirname(rels_path))
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, target))


def probe_image_size(data: bytes) -> tuple[int, int] | None:
    try:
        from PIL import Image

        with Image.open(io.BytesIO(data)) as im:
            return im.size
    except Exception:
        return None


def extract_slide_texts(root: ET.Element) -> tuple[str, list[str], list[list[list[str]]]]:
    """Return (title_guess, paragraphs, tables) from a slide XML root."""
    paragraphs: list[str] = []
    for sp in root.findall(".//p:sp", NS):
        lines = []
        for p in sp.findall(".//a:p", NS):
            txt = "".join(t.text or "" for t in p.findall(".//a:t", NS)).strip()
            if txt:
                lines.append(txt)
        if lines:
            paragraphs.append(" / ".join(lines))

    tables: list[list[list[str]]] = []
    for tbl in root.findall(".//a:tbl", NS):
        rows_out: list[list[str]] = []
        for tr in tbl.findall("a:tr", NS):
            cells = []
            for tc in tr.findall("a:tc", NS):
                c_txt = " ".join(t.text.strip() for t in tc.findall(".//a:t", NS) if t.text and t.text.strip())
                cells.append(c_txt)
            if any(cells):
                rows_out.append(cells)
        if rows_out:
            tables.append(rows_out)

    title = paragraphs[0] if paragraphs else ""
    return title, paragraphs, tables


def ingest_pptx(pptx_path: Path, out_dir: Path) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    media_dir = out_dir / "media"
    media_dir.mkdir(parents=True, exist_ok=True)

    slides_out: list[dict[str, Any]] = []
    md_lines: list[str] = [f"# Ingested PPTX Outline: {pptx_path.name}\n"]

    with zipfile.ZipFile(pptx_path, "r") as zf:
        all_names = set(zf.namelist())
        pres = ET.fromstring(zf.read("ppt/presentation.xml"))
        prels = {el.attrib["Id"]: el.attrib["Target"] for el in ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))}
        sld_ids = pres.findall(".//p:sldIdLst/p:sldId", NS)

        md_lines.append(f"> Source: `{pptx_path.name}` | Total slides: **{len(sld_ids)}**\n")

        for idx, sld in enumerate(sld_ids, 1):
            rid = sld.attrib[f"{{{NS['r']}}}id"]
            target = prels[rid].lstrip("/")
            if not target.startswith("ppt/"):
                target = "ppt/" + target
            root = ET.fromstring(zf.read(target))
            title, paras, tables = extract_slide_texts(root)

            notes_text = ""
            media_items: list[dict[str, Any]] = []
            rels_path = target.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            seen_media: set[str] = set()

            if rels_path in all_names:
                for rel in ET.fromstring(zf.read(rels_path)):
                    if rel.attrib.get("TargetMode") == "External":
                        continue
                    rtype = rel.attrib.get("Type", "")
                    resolved = resolve_target(rels_path, rel.attrib.get("Target", ""))
                    if resolved not in all_names:
                        continue
                    if rtype.endswith("/notesSlide"):
                        nroot = ET.fromstring(zf.read(resolved))
                        notes_text = "\n".join(
                            t.text.strip() for t in nroot.findall(".//a:t", NS) if t.text and t.text.strip()
                        )
                    elif "/media/" in resolved and resolved not in seen_media:
                        seen_media.add(resolved)
                        raw = zf.read(resolved)
                        base = posixpath.basename(resolved)
                        ext = Path(base).suffix.lower()
                        saved_name = f"p{idx:02d}_{base}"
                        (media_dir / saved_name).write_bytes(raw)
                        kind = "video" if ext in (".mp4", ".mov", ".avi", ".wmv") else "image"
                        info: dict[str, Any] = {
                            "file": f"media/{saved_name}",
                            "kind": kind,
                            "sizeBytes": len(raw),
                        }
                        if kind == "image" and ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"):
                            dims = probe_image_size(raw)
                            if dims:
                                info["width"], info["height"] = dims
                                info["aspectRatio"] = round(dims[0] / dims[1], 2) if dims[1] else None
                        media_items.append(info)

            entry = {
                "slide": idx,
                "title": title,
                "texts": paras,
                "tables": tables,
                "notes": notes_text,
                "media": media_items,
            }
            slides_out.append(entry)

            md_lines.append(f"## P{idx:02d}｜{title[:80] if title else '(Untitled)'}")
            for p_txt in paras[:12]:
                md_lines.append(f"- {p_txt}")
            if len(paras) > 12:
                md_lines.append(f"- *(+{len(paras) - 12} more text blocks in ingested-manifest.json)*")
            if tables:
                md_lines.append(f"- **Tables**: {len(tables)} native table(s)")
            if media_items:
                m_desc = []
                for mi in media_items:
                    dim_str = f" {mi['width']}x{mi['height']}" if "width" in mi else ""
                    m_desc.append(f"`{mi['file']}` ({mi['kind']}{dim_str}, {round(mi['sizeBytes']/1024, 1)} KB)")
                md_lines.append("- **Media**: " + ", ".join(m_desc))
            if notes_text:
                md_lines.append(f"- **Speaker Notes**: {notes_text[:180].replace(chr(10), ' ')}")
            md_lines.append("")

    manifest = {
        "source": str(pptx_path.name),
        "slideCount": len(slides_out),
        "slides": slides_out,
    }
    (out_dir / "ingested-manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    (out_dir / "ingested-outline.md").write_text("\n".join(md_lines), encoding="utf-8")
    total_media = sum(len(s["media"]) for s in slides_out)
    print(f"Ingested {pptx_path.name}: {len(slides_out)} slides, {total_media} media files -> {out_dir}")
    return manifest


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path, help="Input legacy PPTX file")
    parser.add_argument("--out-dir", required=True, type=Path, help="Output directory for outline, JSON, and media/")
    args = parser.parse_args()
    if not args.pptx.is_file():
        raise SystemExit(f"PPTX not found: {args.pptx}")
    ingest_pptx(args.pptx, args.out_dir)


if __name__ == "__main__":
    main()
