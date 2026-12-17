#!/usr/bin/env python3
"""Phase 0 forensic profiler for Academic PPT Template & Layout Adaptation (ppt-710fbc72).

Performs three integrated inspections in one pass:
  1. Snapshots /input/ read-only into <work-dir>/raw_snapshot/ + SHA-256.
  2. Deep-profiles target .pptx template (slide dimensions, slideMaster XML SHA-256,
     theme1.xml major/minor fonts & color scheme, WCAG contrast checks, every slide_layout
     & placeholder, master chrome / logo exclusion zones, and safe content boxes) -> template_profile.json.
  3. Losslessly decomposes any starting .pptx deck (all slides, bullets, native tables,
     speaker notes, and embedded images extracted with exact pixel dimensions & aspect ratio)
     -> source_deck_ir.json, AND indexes any accompanying PDF/Markdown paper -> paper_index.json.
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import io
import json
import os
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

from pptx import Presentation  # type: ignore

EMU_PER_INCH = 914400.0
CAPTION_RE = re.compile(
    r"(?im)^[ \t]*(?:#{1,4}\s*)?(?:\*\*)?(Figure|Fig\.?|Table|Tab\.?|Algorithm|Eq\.?|Equation)\s*(\(?\d+[A-Za-z]?\)?)\s*[:.\-\u2014]?\s*(.{0,220})"
)
INLINE_REF_RE = re.compile(r"\b(Figure|Fig\.?|Table|Tab\.?|Algorithm|Eq\.?|Equation)\s*(\(?\d+[A-Za-z]?\)?)")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def canonical_ref_id(kind: str, num: str) -> str:
    kl = kind.lower().rstrip(".")
    cn = num.strip("()")
    if kl in ("fig", "figure"):
        return f"Figure {cn}"
    if kl in ("tab", "table"):
        return f"Table {cn}"
    if kl in ("eq", "equation"):
        return f"Eq. ({cn})"
    return f"{kind} {cn}"


def _hex_to_rgb(hx: str) -> tuple[int, int, int]:
    s = hx.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def wcag_contrast_ratio(hex1: str, hex2: str) -> float:
    def rel_lum(hx: str) -> float:
        r, g, b = (c / 255.0 for c in _hex_to_rgb(hx))
        lin = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in (r, g, b)]
        return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]

    l1, l2 = rel_lum(hex1), rel_lum(hex2)
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def extract_zip_xml_fingerprints(pptx_path: Path) -> dict[str, Any]:
    out: dict[str, Any] = {
        "slide_master_sha256": None,
        "theme_xml_sha256": None,
        "major_font": None,
        "minor_font": None,
        "ea_font": None,
        "colors": {},
    }
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        masters = sorted(n for n in names if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml"))
        if masters:
            out["slide_master_sha256"] = sha256_bytes(zf.read(masters[0]))
        themes = sorted(n for n in names if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        if themes:
            tb = zf.read(themes[0])
            out["theme_xml_sha256"] = sha256_bytes(tb)
            root = ET.fromstring(tb)
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            maj = root.find(".//a:fontScheme/a:majorFont/a:latin", ns)
            mnr = root.find(".//a:fontScheme/a:minorFont/a:latin", ns)
            ea = root.find(".//a:fontScheme/a:minorFont/a:ea", ns)
            if maj is not None:
                out["major_font"] = maj.attrib.get("typeface")
            if mnr is not None:
                out["minor_font"] = mnr.attrib.get("typeface")
            if ea is not None and ea.attrib.get("typeface"):
                out["ea_font"] = ea.attrib.get("typeface")
            clr = root.find(".//a:clrScheme", ns)
            if clr is not None:
                for ch in clr:
                    tag = ch.tag.split("}")[-1]
                    srgb = ch.find("a:srgbClr", ns)
                    sysc = ch.find("a:sysClr", ns)
                    if srgb is not None and "val" in srgb.attrib:
                        out["colors"][tag] = "#" + srgb.attrib["val"].upper()
                    elif sysc is not None and "lastClr" in sysc.attrib:
                        out["colors"][tag] = "#" + sysc.attrib["lastClr"].upper()
    return out


def classify_layout(name: str, ph_types: list[str]) -> str:
    low = (name or "").lower()
    if "title slide" in low or "cover" in low or ("CENTER_TITLE" in " ".join(ph_types)):
        return "cover"
    if "section" in low:
        return "section_header"
    if "two content" in low or "comparison" in low:
        return "two_content"
    if "title only" in low:
        return "title_only"
    if "blank" in low or not ph_types:
        return "blank"
    if "picture" in low or "PICTURE" in " ".join(ph_types):
        return "picture_caption"
    return "title_and_content"


def profile_template(pptx_path: Path) -> dict[str, Any]:
    prs = Presentation(str(pptx_path))
    sw = round(float(prs.slide_width) / EMU_PER_INCH, 3)
    sh = round(float(prs.slide_height) / EMU_PER_INCH, 3)
    fp = extract_zip_xml_fingerprints(pptx_path)

    # Identify static master chrome / logo shapes as exclusion zones
    master_exclusions: list[dict[str, Any]] = []
    for master in prs.slide_masters:
        for shp in master.shapes:
            if shp.is_placeholder:
                continue
            l = round(float(shp.left) / EMU_PER_INCH, 3)
            t = round(float(shp.top) / EMU_PER_INCH, 3)
            w = round(float(shp.width) / EMU_PER_INCH, 3)
            h = round(float(shp.height) / EMU_PER_INCH, 3)
            # Full-canvas background shapes are not exclusions; logos/banners/bars are
            if w > sw * 0.85 and h > sh * 0.85:
                continue
            master_exclusions.append(
                {
                    "name": shp.name,
                    "bbox_in": [l, t, round(l + w, 3), round(t + h, 3)],
                    "kind": "master_chrome",
                }
            )

    layouts = []
    for idx, lyt in enumerate(prs.slide_layouts):
        phs = []
        ph_types = []
        title_bottom = 1.25
        footer_top = sh - 0.55
        for ph in lyt.placeholders:
            pt = str(ph.placeholder_format.type)
            ph_types.append(pt)
            l = round(float(ph.left) / EMU_PER_INCH, 3)
            t = round(float(ph.top) / EMU_PER_INCH, 3)
            w = round(float(ph.width) / EMU_PER_INCH, 3)
            h = round(float(ph.height) / EMU_PER_INCH, 3)
            if "TITLE" in pt and "SUBTITLE" not in pt:
                title_bottom = max(title_bottom, round(t + h + 0.14, 3))
            if any(k in pt for k in ("FOOTER", "SLIDE_NUMBER", "DATE")):
                footer_top = min(footer_top, round(t - 0.08, 3))
            phs.append(
                {
                    "idx": int(ph.placeholder_format.idx),
                    "name": ph.name,
                    "type": pt,
                    "bbox_in": [l, t, round(l + w, 3), round(t + h, 3)],
                }
            )

        # Keep clear of any top/bottom horizontal master banners
        safe_l, safe_r = 0.55, round(sw - 0.55, 3)
        safe_t, safe_b = title_bottom, footer_top
        for ex in master_exclusions:
            el, et, er, eb = ex["bbox_in"]
            ew, eh = er - el, eb - et
            if ew > sw * 0.5 and et < 1.2 and eb < sh * 0.25:
                safe_t = max(safe_t, round(eb + 0.12, 3))
            elif ew > sw * 0.5 and et > sh * 0.8:
                safe_b = min(safe_b, round(et - 0.08, 3))

        layouts.append(
            {
                "layout_index": idx,
                "name": lyt.name,
                "semantic_kind": classify_layout(lyt.name, ph_types),
                "placeholders": phs,
                "safe_content_box_in": [safe_l, safe_t, safe_r, max(safe_t + 2.0, safe_b)],
            }
        )

    bg_hex = fp["colors"].get("lt1", "#FFFFFF")
    dk1_hex = fp["colors"].get("dk1", "#111827")
    acc1_hex = fp["colors"].get("accent1", "#17375E")
    contrast_checks = {
        "dk1_on_lt1": wcag_contrast_ratio(dk1_hex, bg_hex),
        "white_on_accent1": wcag_contrast_ratio("#FFFFFF", acc1_hex),
        "dk1_on_accent1": wcag_contrast_ratio(dk1_hex, acc1_hex),
    }

    return {
        "schema_version": "1.0",
        "template_path": str(pptx_path.resolve()),
        "template_sha256": sha256_file(pptx_path),
        "slide_width_in": sw,
        "slide_height_in": sh,
        "aspect_ratio": round(sw / max(1e-6, sh), 3),
        "aspect_label": "16:9" if abs(sw / max(1e-6, sh) - 16 / 9) < 0.08 else ("4:3" if abs(sw / max(1e-6, sh) - 4 / 3) < 0.08 else "custom"),
        "master_and_theme": fp,
        "contrast_checks": contrast_checks,
        "master_exclusion_zones": master_exclusions,
        "existing_sample_slides": len(prs.slides),
        "slide_layouts": layouts,
    }


def decompose_source_deck(pptx_path: Path, media_dir: Path) -> dict[str, Any]:
    from PIL import Image  # type: ignore

    prs = Presentation(str(pptx_path))
    media_dir.mkdir(parents=True, exist_ok=True)
    sw = round(float(prs.slide_width) / EMU_PER_INCH, 3)
    sh = round(float(prs.slide_height) / EMU_PER_INCH, 3)

    slides_ir: list[dict[str, Any]] = []
    img_counter = 0

    for s_idx, slide in enumerate(prs.slides):
        title_txt = ""
        subtitle_txt = ""
        bullets: list[str] = []
        tables: list[dict[str, Any]] = []
        figures: list[dict[str, Any]] = []

        title_shape = slide.shapes.title
        if title_shape is not None:
            title_txt = " ".join((title_shape.text or "").split())

        for shp in slide.shapes:
            if shp == title_shape:
                continue
            if shp.shape_type == 13:  # PICTURE
                img_counter += 1
                blob = shp.image.blob
                ext = (shp.image.ext or "png").lstrip(".")
                out_img = media_dir / f"src_s{s_idx + 1}_img{img_counter}.{ext}"
                out_img.write_bytes(blob)
                with Image.open(io.BytesIO(blob)) as im:
                    pw, ph = im.size
                figures.append(
                    {
                        "path": str(out_img.resolve()),
                        "rel_name": out_img.name,
                        "sha256": sha256_bytes(blob),
                        "native_px": [pw, ph],
                        "native_aspect_ratio": round(pw / max(1.0, float(ph)), 4),
                        "source_bbox_in": [
                            round(float(shp.left) / EMU_PER_INCH, 3),
                            round(float(shp.top) / EMU_PER_INCH, 3),
                            round(float(shp.width) / EMU_PER_INCH, 3),
                            round(float(shp.height) / EMU_PER_INCH, 3),
                        ],
                    }
                )
            elif shp.has_table:
                tbl = shp.table
                raw_rows = [
                    [" ".join((cell.text or "").split()) for cell in row.cells]
                    for row in tbl.rows
                ]
                if raw_rows:
                    tables.append({"headers": raw_rows[0], "rows": raw_rows[1:]})
            elif shp.has_text_frame:
                txt = (shp.text_frame.text or "").strip()
                if not txt:
                    continue
                is_sub = False
                try:
                    if shp.is_placeholder and "SUBTITLE" in str(shp.placeholder_format.type):
                        is_sub = True
                except Exception:
                    pass
                if s_idx == 0 and (is_sub or not subtitle_txt):
                    subtitle_txt = " ".join(txt.split())
                else:
                    for para in shp.text_frame.paragraphs:
                        pt = " ".join((para.text or "").split()).lstrip("•-* ").strip()
                        if pt and pt != title_txt:
                            bullets.append(pt)

        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            notes_txt = (slide.notes_slide.notes_text_frame.text or "").strip()

        slides_ir.append(
            {
                "source_slide_index": s_idx,
                "source_layout_name": slide.slide_layout.name,
                "title": title_txt or f"Slide {s_idx + 1}",
                "subtitle": subtitle_txt,
                "bullets": bullets,
                "tables": tables,
                "figures": figures,
                "speaker_notes": notes_txt,
            }
        )

    return {
        "schema_version": "1.0",
        "source_deck_path": str(pptx_path.resolve()),
        "source_deck_sha256": sha256_file(pptx_path),
        "slide_width_in": sw,
        "slide_height_in": sh,
        "slide_count": len(slides_ir),
        "slides": slides_ir,
    }


def index_paper_files(paper_paths: list[Path], work_dir: Path) -> dict[str, Any]:
    docs = []
    fig_table_map: dict[str, dict[str, Any]] = {}
    full_chunks = []

    for p in paper_paths:
        pages_text: list[str] = []
        if p.suffix.lower() == ".pdf":
            if importlib.util.find_spec("fitz") is not None:
                import fitz  # type: ignore

                d = fitz.open(str(p))
                if not d.is_encrypted:
                    pages_text = [pg.get_text("text") or "" for pg in d]
                d.close()
            elif importlib.util.find_spec("pypdf") is not None:
                from pypdf import PdfReader  # type: ignore

                rd = PdfReader(str(p))
                if not rd.is_encrypted:
                    pages_text = [pg.extract_text() or "" for pg in rd.pages]
            elif shutil.which("pdftotext"):
                r = subprocess.run(["pdftotext", str(p), "-"], capture_output=True, text=True)
                if r.returncode == 0:
                    pages_text = [c for c in r.stdout.split("\x0c") if c.strip()]
        else:
            raw = p.read_text(encoding="utf-8", errors="replace")
            pages_text = [c for c in re.split(r"<!--\s*page\s+\d+\s*-->|\x0c|\\newpage", raw, flags=re.IGNORECASE) if c.strip()] or [raw]

        for p_idx, txt in enumerate(pages_text, start=1):
            full_chunks.append(f"\n===== {p.name} | PAGE {p_idx} =====\n{txt}")
            for m in CAPTION_RE.finditer(txt):
                cid = canonical_ref_id(m.group(1), m.group(2))
                cap = " ".join(m.group(3).split())
                if cid not in fig_table_map or len(cap) > len(fig_table_map[cid].get("caption", "")):
                    fig_table_map[cid] = {"id": cid, "source_file": p.name, "page_num": p_idx, "caption": cap}
            for m in INLINE_REF_RE.finditer(txt):
                cid = canonical_ref_id(m.group(1), m.group(2))
                fig_table_map.setdefault(cid, {"id": cid, "source_file": p.name, "page_num": p_idx, "caption": ""})

        docs.append({"file_name": p.name, "path": str(p.resolve()), "sha256": sha256_file(p), "page_count": len(pages_text)})

    ft_path = work_dir / "paper_fulltext.txt"
    ft_path.write_text("\n".join(full_chunks), encoding="utf-8")
    return {
        "schema_version": "1.0",
        "full_text_path": str(ft_path.resolve()),
        "documents": docs,
        "figures_and_tables": sorted(fig_table_map.values(), key=lambda x: (x["page_num"], x["id"])),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Profile target PPTX template, starting deck, and source paper.")
    parser.add_argument("--input-dir", required=True, help="Read-only input directory")
    parser.add_argument("--work-dir", required=True, help="Working directory")
    parser.add_argument("--case-json", default=None, help="Optional case.json path")
    parser.add_argument("--template-pptx", default=None, help="Explicit target template .pptx")
    parser.add_argument("--source-deck-pptx", default=None, help="Explicit starting deck .pptx")
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)
    snap_dir = work_dir / "raw_snapshot"
    snap_dir.mkdir(parents=True, exist_ok=True)

    pptx_files: list[Path] = []
    paper_files: list[Path] = []
    inventory = []

    for root, dirs, files in os.walk(input_dir):
        dirs.sort()
        files.sort()
        for fname in files:
            src = Path(root) / fname
            rel = src.relative_to(input_dir)
            if src.is_symlink():
                continue
            dst = snap_dir / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
            ext = src.suffix.lower()
            inventory.append({"rel_path": rel.as_posix(), "size_bytes": src.stat().st_size, "sha256": sha256_file(src)})
            if ext in (".pptx", ".potx"):
                pptx_files.append(src)
            elif ext in (".pdf", ".md", ".txt", ".tex") and fname.lower() not in ("task.md", "readme.md", "example_command.md", "expected_output_preview.md"):
                paper_files.append(src)

    tpl_path = Path(args.template_pptx) if args.template_pptx else None
    src_deck_path = Path(args.source_deck_pptx) if args.source_deck_pptx else None

    if tpl_path is None:
        for p in pptx_files:
            if any(k in p.name.lower() for k in ("template", "master", "target", "theme")):
                tpl_path = p
                break
        if tpl_path is None and len(pptx_files) == 1:
            tpl_path = pptx_files[0]

    if src_deck_path is None:
        for p in pptx_files:
            if p != tpl_path:
                src_deck_path = p
                break

    if tpl_path and tpl_path.is_file():
        tprof = profile_template(tpl_path)
        (work_dir / "template_profile.json").write_text(json.dumps(tprof, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        print(f"Profiled target template {tpl_path.name}: {tprof['slide_width_in']}x{tprof['slide_height_in']} in ({tprof['aspect_label']}), {len(tprof['slide_layouts'])} layouts")

    if src_deck_path and src_deck_path.is_file():
        sir = decompose_source_deck(src_deck_path, work_dir / "source_media")
        (work_dir / "source_deck_ir.json").write_text(json.dumps(sir, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        print(f"Decomposed starting deck {src_deck_path.name}: {sir['slide_count']} slides, media extracted to source_media/")

    pidx = index_paper_files(paper_files, work_dir)
    (work_dir / "paper_index.json").write_text(json.dumps(pidx, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    case_path = Path(args.case_json) if args.case_json else (input_dir / "case.json")
    case_summary: dict[str, Any] = {"found": False}
    if case_path.is_file():
        cd = json.loads(case_path.read_text(encoding="utf-8"))
        case_summary = {
            "found": True,
            "case_id": cd.get("case_id") or cd.get("id") if isinstance(cd, dict) else None,
            "output_contract": cd.get("output_contract") if isinstance(cd, dict) else None,
        }

    summary = {
        "schema_version": "1.0",
        "case_summary": case_summary,
        "target_template_detected": str(tpl_path.resolve()) if tpl_path else None,
        "source_deck_detected": str(src_deck_path.resolve()) if src_deck_path else None,
        "paper_documents_count": len(pidx["documents"]),
        "files_inventory": inventory,
    }
    (work_dir / "profile_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
