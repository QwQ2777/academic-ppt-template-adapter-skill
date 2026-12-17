#!/usr/bin/env python3
"""Phase 2 master-inheriting academic PPTX template migration & layout adapter (ppt-710fbc72).

Supports:
  - Plan-driven adaptation onto a real target .pptx template (`--template` + `--plan`)
  - Direct whole-deck migration from an existing starting .pptx (`--template` + `--source-deck`)

Preserves:
  - Exact target Slide Master XML, Theme XML, master logos, slide dimensions, and real Slide Layouts
  - Aspect-ratio-locked single and multi-figure placement avoiding master logo exclusion zones
  - Explainable typography ladder (>= min_body_font_pt floor) & WCAG 2.1 contrast (>= 4.5:1)
  - Whole-deck batch consistency across ALL slides 1..N (titles, footers, slide numbers, colors)
  - Native editable tables, speaker notes, and page-level paper evidence mapping
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation  # type: ignore
from pptx.dml.color import RGBColor  # type: ignore
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER  # type: ignore
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # type: ignore
from pptx.util import Inches, Pt  # type: ignore

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from profile_template_and_source import (  # noqa: E402
    EMU_PER_INCH,
    decompose_source_deck,
    profile_template,
    sha256_file,
    wcag_contrast_ratio,
)


def hex_to_rgb_tuple(hx: str) -> tuple[int, int, int]:
    s = (hx or "#17375E").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def best_text_on_bg(bg_hex: str) -> tuple[int, int, int]:
    cw = wcag_contrast_ratio("#FFFFFF", bg_hex)
    cd = wcag_contrast_ratio("#0F172A", bg_hex)
    return (255, 255, 255) if cw >= cd else (15, 23, 42)


def has_cjk(text: str) -> bool:
    return any(
        (0x4E00 <= ord(ch) <= 0x9FFF) or (0x3400 <= ord(ch) <= 0x4DBF) or (0x3000 <= ord(ch) <= 0x303F)
        for ch in (text or "")
    )


def pick_font(text: str, theme_font: str | None) -> str:
    if has_cjk(text):
        return "Microsoft YaHei" if sys.platform.startswith("win") else "Noto Sans CJK SC"
    return theme_font or "Calibri"


def delete_slide_safely(prs: Any, idx: int) -> None:
    xml_slides = prs.slides._sldIdLst
    items = list(xml_slides)
    if 0 <= idx < len(items):
        sld_id = items[idx]
        prs.part.drop_rel(sld_id.rId)
        xml_slides.remove(sld_id)


def resolve_path(p_str: str | None, search_dirs: list[Path]) -> Path | None:
    if not p_str:
        return None
    p = Path(p_str)
    if p.is_absolute() and p.is_file():
        return p
    for d in search_dirs:
        cand = d / p_str
        if cand.is_file():
            return cand
    return None


def pick_body_font_pt(bullets: list[str], w_in: float, h_in: float, min_pt: float = 11.0, max_pt: float = 16.0) -> tuple[float, bool]:
    if not bullets:
        return max_pt, False
    for pt in [16.0, 15.0, 14.0, 13.0, 12.0, 11.5, min_pt]:
        if pt < min_pt:
            continue
        cpl = max(14.0, (w_in * 72.0) / (pt * 0.56))
        lines = 0
        for b in bullets:
            eff = sum(1.75 if has_cjk(c) else 1.0 for c in b) + 3.0
            lines += max(1, math.ceil(eff / cpl))
        est_h = (lines * pt * 1.38 + len(bullets) * 6.0) / 72.0
        if est_h <= h_in * 0.94:
            return pt, False
    return min_pt, True


def select_target_layout(prs: Any, tprof: dict[str, Any], s_spec: dict[str, Any]) -> tuple[Any, dict[str, Any]]:
    layouts_meta = tprof["slide_layouts"]
    if s_spec.get("layout_index") is not None:
        idx = int(s_spec["layout_index"])
        if 0 <= idx < len(prs.slide_layouts):
            return prs.slide_layouts[idx], layouts_meta[idx]

    kind = s_spec.get("layout_kind", "bullets_only")
    desired_order = {
        "title_slide": ["cover", "section_header", "title_only", "title_and_content"],
        "bullets_only": ["title_and_content", "two_content", "title_only"],
        "figure_plus_bullets": ["two_content", "title_only", "title_and_content"],
        "multi_figure": ["title_only", "two_content", "title_and_content"],
        "table_slide": ["title_only", "title_and_content", "two_content"],
        "two_column": ["two_content", "title_only", "title_and_content"],
    }.get(kind, ["title_and_content", "title_only"])

    for sem in desired_order:
        for lm in layouts_meta:
            if lm["semantic_kind"] == sem:
                return prs.slide_layouts[lm["layout_index"]], lm
    return prs.slide_layouts[0], layouts_meta[0]


def find_ph(slide: Any, types: tuple[Any, ...]) -> Any | None:
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type in types:
                return ph
        except Exception:
            continue
    return None


def prune_empty_content_placeholders(slide: Any, keep_idxs: set[int]) -> None:
    for ph in list(slide.placeholders):
        try:
            idx = int(ph.placeholder_format.idx)
            ptype = ph.placeholder_format.type
            if idx in keep_idxs or ptype in (PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.DATE):
                continue
            if not (ph.has_text_frame and ph.text_frame.text.strip()):
                sp = ph._element
                sp.getparent().remove(sp)
        except Exception:
            continue


def write_bullets(tf: Any, bullets: list[str], pt_size: float, font_name: str, text_rgb: tuple[int, int, int]) -> None:
    tf.clear()
    tf.word_wrap = True
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(5.5)
        p.space_before = Pt(2)
        p.line_spacing = 1.18
        if ":" in b and len(b.split(":", 1)[0]) <= 34 and not b.startswith("http"):
            lead, rest = b.split(":", 1)
            r1 = p.add_run()
            r1.text = f"• {lead.strip()}: "
            r1.font.bold = True
            r1.font.size = Pt(pt_size)
            r1.font.name = pick_font(b, font_name)
            r1.font.color.rgb = RGBColor(*text_rgb)
            r2 = p.add_run()
            r2.text = rest.strip()
            r2.font.size = Pt(pt_size)
            r2.font.name = pick_font(b, font_name)
            r2.font.color.rgb = RGBColor(*text_rgb)
        else:
            r = p.add_run()
            r.text = f"• {b.strip()}"
            r.font.size = Pt(pt_size)
            r.font.name = pick_font(b, font_name)
            r.font.color.rgb = RGBColor(*text_rgb)


def place_picture_aspect_locked(slide: Any, img_path: Path, box_l: float, box_t: float, box_w: float, box_h: float) -> dict[str, Any]:
    from PIL import Image  # type: ignore

    with Image.open(img_path) as im:
        pw, ph = im.size
    nat_ar = pw / max(1.0, float(ph))
    box_ar = box_w / max(1e-6, box_h)
    if nat_ar >= box_ar:
        dw = box_w
        dh = box_w / nat_ar
    else:
        dh = box_h
        dw = box_h * nat_ar
    dl = box_l + (box_w - dw) / 2.0
    dt = box_t + (box_h - dh) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(dl), Inches(dt), width=Inches(dw), height=Inches(dh))
    eff_ppi = min(pw / max(1e-6, dw), ph / max(1e-6, dh))
    return {
        "image_file": img_path.name,
        "native_px": [pw, ph],
        "placed_in": [round(dw, 3), round(dh, 3)],
        "native_aspect_ratio": round(nat_ar, 4),
        "placed_aspect_ratio": round(dw / max(1e-6, dh), 4),
        "effective_ppi": round(eff_ppi, 1),
    }


def add_themed_table(
    slide: Any,
    tbl_spec: dict[str, Any],
    l: float,
    t: float,
    w: float,
    h: float,
    accent_hex: str,
    font_name: str,
) -> None:
    headers = tbl_spec.get("headers", [])
    rows = tbl_spec.get("rows", [])
    hl_row = tbl_spec.get("highlight_row")
    nr = 1 + len(rows)
    nc = max(1, len(headers))
    rh = min(0.48, h / max(1, nr))
    shp = slide.shapes.add_table(nr, nc, Inches(l), Inches(t), Inches(w), Inches(rh * nr))
    tbl = shp.table

    hdr_rgb = hex_to_rgb_tuple(accent_hex)
    hdr_txt_rgb = best_text_on_bg(accent_hex)
    f_pt = 12.0 if nr <= 5 and nc <= 5 else 11.0

    for ci, htxt in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(*hdr_rgb)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = str(htxt)
        r.font.bold = True
        r.font.size = Pt(f_pt)
        r.font.name = pick_font(str(htxt), font_name)
        r.font.color.rgb = RGBColor(*hdr_txt_rgb)

    for ri, rvals in enumerate(rows):
        is_hl = (hl_row is not None and ri == int(hl_row))
        bg = RGBColor(224, 242, 254) if is_hl else (RGBColor(248, 250, 252) if ri % 2 == 1 else RGBColor(255, 255, 255))
        for ci in range(nc):
            val = str(rvals[ci]) if ci < len(rvals) else ""
            cell = tbl.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            r.font.bold = is_hl or (ci == 0)
            r.font.size = Pt(f_pt)
            r.font.name = pick_font(val, font_name)
            r.font.color.rgb = RGBColor(15, 23, 42)


def format_notes(sn: Any) -> str:
    if isinstance(sn, str):
        return sn.strip()
    if isinstance(sn, dict):
        parts = []
        if sn.get("transition"):
            parts.append(f"[Transition] {sn['transition'].strip()}")
        if sn.get("emphasis"):
            parts.append(f"[Delivery & Emphasis] {sn['emphasis'].strip()}")
        if sn.get("qa_backup"):
            parts.append(f"[Q&A Evidence Backup] {sn['qa_backup'].strip()}")
        return "\n".join(parts)
    return ""


def auto_plan_from_source_ir(source_ir: dict[str, Any], template_path: Path) -> dict[str, Any]:
    slides_out = []
    for idx, s in enumerate(source_ir.get("slides", []), start=1):
        figs = s.get("figures", [])
        tbls = s.get("tables", [])
        if idx == 1:
            kind, stage = "title_slide", "title"
        elif len(figs) >= 2:
            kind, stage = "multi_figure", "evidence"
        elif len(figs) == 1:
            kind, stage = "figure_plus_bullets", "evidence"
        elif tbls:
            kind, stage = "table_slide", "comparison"
        else:
            kind, stage = "bullets_only", ("conclusion" if idx == len(source_ir["slides"]) else "method")

        slides_out.append(
            {
                "slide_number": idx,
                "source_slide_index": s["source_slide_index"],
                "narrative_stage": stage,
                "layout_kind": kind,
                "title": s["title"],
                "subtitle": s.get("subtitle", ""),
                "bullets": s.get("bullets", []),
                "figures": [{"path": f["path"], "caption": f"Migrated figure ({f['rel_name']})", "evidence_type": "experimental_data"} for f in figs],
                "table": tbls[0] if tbls else None,
                "footer_citation": f"Migrated from {Path(source_ir['source_deck_path']).name} (Slide {idx})",
                "speaker_notes": s.get("speaker_notes") or f"[Delivery & Emphasis] Present slide {idx} ({s['title']}) migrated cleanly into the target template.",
                "evidence": {
                    "section": f"Source Slide {idx}",
                    "pages": [idx],
                    "figures_tables": [],
                    "evidence_type": "experimental_data" if figs else ("table_data" if tbls else "text_quote"),
                },
            }
        )
    return {
        "schema_version": "1.0",
        "case_id": "auto-migrated-deck",
        "output_pptx_name": "adapted_presentation.pptx",
        "target_template_pptx": str(template_path),
        "batch_rules": {"lock_aspect_ratio": True, "min_body_font_pt": 11.0, "enforce_wcag_contrast": True},
        "slides": slides_out,
    }


def write_evidence_map_md(ev_map: dict[str, Any], out_md: Path) -> None:
    lines = [
        f"# Page-Level Evidence & Template Adaptation Map (`{ev_map.get('case_id')}`)",
        "",
        f"- **Total Slides**: {ev_map.get('total_slides')}",
        "",
        "| Slide | Stage | Target Layout | Assertion Title | Source Section & Pages | Figures / Tables | Evidence Type |",
        "|---|---|---|---|---|---|---|",
    ]
    for s in ev_map.get("slides", []):
        pgs = ", ".join(f"p.{p}" for p in s.get("pages", []))
        fts = ", ".join(s.get("figures_tables", [])) or "—"
        lines.append(
            f"| {s['slide_number']} | `{s['narrative_stage']}` | {s.get('target_layout_name', '')} | "
            f"{str(s.get('slide_title', '')).replace('|', '/')} | {s.get('section', '')} ({pgs}) | {fts} | `{s.get('evidence_type')}` |"
        )
    out_md.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Migrate/adapt academic presentation directly onto a target .pptx master template.")
    parser.add_argument("--template", required=True, help="Target organizer .pptx template")
    parser.add_argument("--plan", default=None, help="Path to adaptation_plan.json")
    parser.add_argument("--source-deck", default=None, help="Optional starting .pptx deck for direct auto-migration")
    parser.add_argument("--source-ir", default=None, help="Optional source_deck_ir.json")
    parser.add_argument("--paper-index", default=None, help="Optional paper_index.json")
    parser.add_argument("--out-dir", required=True, help="Output directory")
    parser.add_argument("--work-dir", default=None, help="Working directory")
    parser.add_argument("--asset-base-dir", default=None, help="Base dir to resolve relative media/figure paths")
    args = parser.parse_args()

    tpl_path = Path(args.template)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    work_dir = Path(args.work_dir) if args.work_dir else out_dir

    tprof = profile_template(tpl_path)
    paper_index = (
        json.loads(Path(args.paper_index).read_text(encoding="utf-8"))
        if args.paper_index and Path(args.paper_index).is_file()
        else {}
    )
    known_refs = {ft["id"].lower() for ft in paper_index.get("figures_and_tables", [])}

    source_ir = None
    if args.source_ir and Path(args.source_ir).is_file():
        source_ir = json.loads(Path(args.source_ir).read_text(encoding="utf-8"))
    elif args.source_deck and Path(args.source_deck).is_file():
        source_ir = decompose_source_deck(Path(args.source_deck), work_dir / "source_media")

    if args.plan and Path(args.plan).is_file():
        plan_path = Path(args.plan)
        plan = json.loads(plan_path.read_text(encoding="utf-8"))
    elif source_ir is not None:
        plan = auto_plan_from_source_ir(source_ir, tpl_path)
        plan_path = work_dir / "auto_adaptation_plan.json"
        plan_path.write_text(json.dumps(plan, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    else:
        print("ERROR: must provide either --plan or --source-deck/--source-ir", file=sys.stderr)
        return 2

    search_dirs: list[Path] = []
    if args.asset_base_dir:
        search_dirs.append(Path(args.asset_base_dir))
    search_dirs.extend([work_dir / "source_media", work_dir, plan_path.parent, tpl_path.parent, Path.cwd()])

    # Open target template DIRECTLY so Slide Master, Theme XML, and master logos are 100% inherited
    prs = Presentation(str(tpl_path))
    for i in range(len(prs.slides) - 1, -1, -1):
        delete_slide_safely(prs, i)

    sw = float(prs.slide_width) / EMU_PER_INCH
    sh = float(prs.slide_height) / EMU_PER_INCH
    theme = tprof["master_and_theme"]
    major_font = theme.get("major_font") or "Calibri"
    minor_font = theme.get("minor_font") or major_font
    colors = theme.get("colors") or {}
    bg_hex = colors.get("lt1", "#FFFFFF")
    dk1_hex = colors.get("dk1", "#0F172A")
    acc1_hex = colors.get("accent1", "#17375E")
    acc2_hex = colors.get("accent2", "#007A59")

    # Enforce WCAG 2.1 contrast (>= 4.5:1) for body text against slide background
    body_rgb = hex_to_rgb_tuple(dk1_hex) if wcag_contrast_ratio(dk1_hex, bg_hex) >= 4.5 else best_text_on_bg(bg_hex)
    rules = plan.get("batch_rules", {})
    min_body_pt = float(rules.get("min_body_font_pt", 11.0))

    deviations: list[dict[str, Any]] = []
    evidence_entries: list[dict[str, Any]] = []
    slide_records: list[dict[str, Any]] = []

    slides_plan = plan.get("slides", [])
    n_total = len(slides_plan)

    # Compute uniform batch title baseline across all content slides from target template
    std_title_l, std_title_t, std_title_w, std_title_h = 0.55, 0.35, sw - 1.10, 0.80
    for lm in tprof["slide_layouts"]:
        if lm["semantic_kind"] == "title_and_content":
            for ph in lm["placeholders"]:
                if "TITLE" in ph["type"] and "SUBTITLE" not in ph["type"]:
                    l, t, r, b = ph["bbox_in"]
                    std_title_l, std_title_t, std_title_w, std_title_h = l, t, r - l, b - t
                    break
            break

    for s_idx, s_spec in enumerate(slides_plan, start=1):
        kind = s_spec.get("layout_kind", "bullets_only")
        title_txt = (s_spec.get("title") or "").strip()
        bullets = [str(b) for b in s_spec.get("bullets", []) if str(b).strip()]
        figs_spec = list(s_spec.get("figures") or [])
        if s_spec.get("figure") and not figs_spec:
            figs_spec = [s_spec["figure"]]
        tbl_spec = s_spec.get("table")
        cols_spec = s_spec.get("columns")
        ev = s_spec.get("evidence") or {}

        layout, lmeta = select_target_layout(prs, tprof, s_spec)
        slide = prs.slides.add_slide(layout)
        used_phs: set[int] = set()

        safe_l, safe_t, safe_r, safe_b = lmeta["safe_content_box_in"]
        # Ensure content stays cleanly below uniform title baseline and above footer
        safe_t = max(safe_t, std_title_t + std_title_h + 0.14)
        footer_t = min(sh - 0.44, safe_b + 0.06)
        safe_b = min(safe_b, footer_t - 0.12)
        safe_w = max(4.0, safe_r - safe_l)
        safe_h = max(2.8, safe_b - safe_t)

        placed_figs_log: list[dict[str, Any]] = []
        used_body_pt = None

        if kind == "title_slide":
            t_ph = slide.shapes.title
            sub_ph = find_ph(slide, (PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY))
            t_pt = 28 if len(title_txt) <= 55 else (24 if len(title_txt) <= 85 else 21)
            if t_ph is not None:
                used_phs.add(int(t_ph.placeholder_format.idx))
                t_ph.text_frame.word_wrap = True
                t_ph.text = title_txt
                for p in t_ph.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.name = pick_font(title_txt, major_font)
                        r.font.bold = True
                        r.font.size = Pt(t_pt)
                        r.font.color.rgb = RGBColor(*body_rgb)
            else:
                tb = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(sw - 1.6), Inches(1.7))
                tb.text_frame.word_wrap = True
                r = tb.text_frame.paragraphs[0].add_run()
                r.text = title_txt
                r.font.name = pick_font(title_txt, major_font)
                r.font.bold = True
                r.font.size = Pt(t_pt)
                r.font.color.rgb = RGBColor(*body_rgb)

            sub_txt = (s_spec.get("subtitle") or "").strip()
            if sub_txt:
                if sub_ph is not None:
                    used_phs.add(int(sub_ph.placeholder_format.idx))
                    sub_ph.text_frame.word_wrap = True
                    sub_ph.text = sub_txt
                    for p in sub_ph.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.name = pick_font(sub_txt, minor_font)
                            r.font.size = Pt(14.5)
                            r.font.color.rgb = RGBColor(71, 85, 105)
                else:
                    sb = slide.shapes.add_textbox(Inches(0.8), Inches(3.8), Inches(sw - 1.6), Inches(1.1))
                    sb.text_frame.word_wrap = True
                    r = sb.text_frame.paragraphs[0].add_run()
                    r.text = sub_txt
                    r.font.name = pick_font(sub_txt, minor_font)
                    r.font.size = Pt(14.5)
                    r.font.color.rgb = RGBColor(71, 85, 105)
            prune_empty_content_placeholders(slide, used_phs)
        else:
            # Uniform batch title position and typography across ALL content slides
            t_pt = 21 if len(title_txt) <= 55 else (18.5 if len(title_txt) <= 82 else 17)
            if t_pt < 21:
                deviations.append({"slide_number": s_idx, "code": "long_title_step_down", "severity": "info", "detail": f"Stepped title font to {t_pt} pt for {len(title_txt)}-char title."})
            t_ph = slide.shapes.title
            if t_ph is not None:
                used_phs.add(int(t_ph.placeholder_format.idx))
                t_ph.left = Inches(std_title_l)
                t_ph.top = Inches(std_title_t)
                t_ph.width = Inches(std_title_w)
                t_ph.height = Inches(std_title_h)
                t_ph.text_frame.word_wrap = True
                t_ph.text = title_txt
                for p in t_ph.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.name = pick_font(title_txt, major_font)
                        r.font.bold = True
                        r.font.size = Pt(t_pt)
                        r.font.color.rgb = RGBColor(*body_rgb)
            else:
                deviations.append({"slide_number": s_idx, "code": "missing_title_placeholder", "severity": "warning", "detail": f"Layout '{layout.name}' lacked TITLE placeholder; aligned title textbox to batch baseline."})
                tb = slide.shapes.add_textbox(Inches(std_title_l), Inches(std_title_t), Inches(std_title_w), Inches(std_title_h))
                tb.text_frame.word_wrap = True
                r = tb.text_frame.paragraphs[0].add_run()
                r.text = title_txt
                r.font.name = pick_font(title_txt, major_font)
                r.font.bold = True
                r.font.size = Pt(t_pt)
                r.font.color.rgb = RGBColor(*body_rgb)

            if kind == "multi_figure" and len(figs_spec) >= 2:
                prune_empty_content_placeholders(slide, used_phs)
                n_figs = min(3, len(figs_spec))
                gap = 0.24
                slot_w = (safe_w - gap * (n_figs - 1)) / n_figs
                fig_h = safe_h * (0.66 if bullets else 0.84)
                cap_h = 0.42
                for fi, fsp in enumerate(figs_spec[:n_figs]):
                    sl = safe_l + fi * (slot_w + gap)
                    fpath = resolve_path(fsp.get("path"), search_dirs)
                    if fpath and fpath.is_file():
                        placed_figs_log.append(place_picture_aspect_locked(slide, fpath, sl, safe_t, slot_w, fig_h))
                    else:
                        deviations.append({"slide_number": s_idx, "code": "missing_figure_asset", "severity": "warning", "detail": f"Missing figure: {fsp.get('path')}"})
                    cap = (fsp.get("caption") or "").strip()
                    if cap:
                        cb = slide.shapes.add_textbox(Inches(sl), Inches(safe_t + fig_h + 0.04), Inches(slot_w), Inches(cap_h))
                        cb.text_frame.word_wrap = True
                        cr = cb.text_frame.paragraphs[0].add_run()
                        cr.text = cap
                        cr.font.size = Pt(9.5)
                        cr.font.italic = True
                        cr.font.name = pick_font(cap, minor_font)
                        cr.font.color.rgb = RGBColor(71, 85, 105)
                if bullets:
                    bt = safe_t + fig_h + cap_h + 0.10
                    bh = max(0.85, safe_b - bt)
                    bb = slide.shapes.add_textbox(Inches(safe_l), Inches(bt), Inches(safe_w), Inches(bh))
                    used_body_pt, ov = pick_body_font_pt(bullets, safe_w, bh, min_pt=min_body_pt, max_pt=13.5)
                    write_bullets(bb.text_frame, bullets, used_body_pt, minor_font, body_rgb)
                    if ov:
                        deviations.append({"slide_number": s_idx, "code": "tight_bullet_area", "severity": "warning", "detail": "Bullets hit min_body_font_pt under multi-figure layout."})

            elif kind == "figure_plus_bullets" and figs_spec:
                prune_empty_content_placeholders(slide, used_phs)
                left_w = safe_w * 0.43
                gap = 0.30
                right_l = safe_l + left_w + gap
                right_w = safe_w - left_w - gap

                bb = slide.shapes.add_textbox(Inches(safe_l), Inches(safe_t), Inches(left_w), Inches(safe_h))
                used_body_pt, ov = pick_body_font_pt(bullets, left_w, safe_h, min_pt=min_body_pt, max_pt=15.0)
                write_bullets(bb.text_frame, bullets, used_body_pt, minor_font, body_rgb)
                if ov:
                    deviations.append({"slide_number": s_idx, "code": "tight_bullet_area", "severity": "warning", "detail": "Bullets hit min_body_font_pt on figure+bullets slide."})

                fsp = figs_spec[0]
                cap_h = 0.50
                img_h = max(2.2, safe_h - cap_h - 0.08)
                fpath = resolve_path(fsp.get("path"), search_dirs)
                if fpath and fpath.is_file():
                    placed_figs_log.append(place_picture_aspect_locked(slide, fpath, right_l, safe_t, right_w, img_h))
                else:
                    deviations.append({"slide_number": s_idx, "code": "missing_figure_asset", "severity": "warning", "detail": f"Missing figure: {fsp.get('path')}"})
                    phb = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(right_l), Inches(safe_t), Inches(right_w), Inches(img_h))
                    phb.fill.solid()
                    phb.fill.fore_color.rgb = RGBColor(241, 245, 249)
                    phb.text_frame.text = f"[Missing Figure: {fsp.get('figure_id', fsp.get('path'))}]"
                cap = (fsp.get("caption") or "").strip()
                if cap:
                    cb = slide.shapes.add_textbox(Inches(right_l), Inches(safe_t + img_h + 0.06), Inches(right_w), Inches(cap_h))
                    cb.text_frame.word_wrap = True
                    cr = cb.text_frame.paragraphs[0].add_run()
                    cr.text = cap
                    cr.font.size = Pt(9.5)
                    cr.font.italic = True
                    cr.font.name = pick_font(cap, minor_font)
                    cr.font.color.rgb = RGBColor(71, 85, 105)

            elif kind == "table_slide" and tbl_spec:
                prune_empty_content_placeholders(slide, used_phs)
                th = min(safe_h * 0.56, 2.8)
                add_themed_table(slide, tbl_spec, safe_l, safe_t, safe_w, th, acc1_hex, minor_font)
                if bullets:
                    bt = safe_t + th + 0.18
                    bh = max(1.0, safe_b - bt)
                    bb = slide.shapes.add_textbox(Inches(safe_l), Inches(bt), Inches(safe_w), Inches(bh))
                    used_body_pt, _ = pick_body_font_pt(bullets, safe_w, bh, min_pt=min_body_pt, max_pt=14.0)
                    write_bullets(bb.text_frame, bullets, used_body_pt, minor_font, body_rgb)

            elif kind == "two_column" and isinstance(cols_spec, list) and len(cols_spec) >= 2:
                prune_empty_content_placeholders(slide, used_phs)
                gap = 0.34
                cw = (safe_w - gap) / 2.0
                for ci, col in enumerate(cols_spec[:2]):
                    cl = safe_l + ci * (cw + gap)
                    bar_hex = acc1_hex if ci == 0 else acc2_hex
                    hdr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cl), Inches(safe_t), Inches(cw), Inches(0.40))
                    hdr.fill.solid()
                    hdr.fill.fore_color.rgb = RGBColor(*hex_to_rgb_tuple(bar_hex))
                    hdr.line.fill.background()
                    hr = hdr.text_frame.paragraphs[0].add_run()
                    hr.text = str(col.get("heading", f"Column {ci + 1}"))
                    hr.font.bold = True
                    hr.font.size = Pt(13)
                    hr.font.name = pick_font(hr.text, major_font)
                    hr.font.color.rgb = RGBColor(*best_text_on_bg(bar_hex))

                    c_items = [str(x) for x in col.get("bullets", []) if str(x).strip()]
                    cb = slide.shapes.add_textbox(Inches(cl), Inches(safe_t + 0.48), Inches(cw), Inches(safe_h - 0.50))
                    pt_c, _ = pick_body_font_pt(c_items, cw, safe_h - 0.50, min_pt=min_body_pt, max_pt=14.5)
                    used_body_pt = pt_c if used_body_pt is None else min(used_body_pt, pt_c)
                    write_bullets(cb.text_frame, c_items, pt_c, minor_font, body_rgb)

            else:
                # Prefer real template BODY/OBJECT placeholder
                body_ph = find_ph(slide, (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT))
                if body_ph is not None:
                    used_phs.add(int(body_ph.placeholder_format.idx))
                    body_ph.left = Inches(safe_l)
                    body_ph.top = Inches(safe_t)
                    body_ph.width = Inches(safe_w)
                    body_ph.height = Inches(safe_h)
                    used_body_pt, ov = pick_body_font_pt(bullets, safe_w, safe_h, min_pt=min_body_pt, max_pt=16.0)
                    write_bullets(body_ph.text_frame, bullets, used_body_pt, minor_font, body_rgb)
                else:
                    deviations.append({"slide_number": s_idx, "code": "placeholder_fallback_safe_zone", "severity": "info", "detail": f"Layout '{layout.name}' lacked BODY placeholder; placed textbox inside safe content zone."})
                    bb = slide.shapes.add_textbox(Inches(safe_l), Inches(safe_t), Inches(safe_w), Inches(safe_h))
                    used_body_pt, ov = pick_body_font_pt(bullets, safe_w, safe_h, min_pt=min_body_pt, max_pt=16.0)
                    write_bullets(bb.text_frame, bullets, used_body_pt, minor_font, body_rgb)
                if ov:
                    deviations.append({"slide_number": s_idx, "code": "text_density_overflow_risk", "severity": "warning", "detail": "Bullets hit min_body_font_pt floor."})
                prune_empty_content_placeholders(slide, used_phs)

        # Uniform batch footer & slide number across ALL slides
        ftxt = (s_spec.get("footer_citation") or "").strip()
        if not ftxt and ev:
            pgs = ", ".join(f"p.{p}" for p in ev.get("pages", []))
            ftxt = f"Source: {ev.get('section', '')} ({pgs})"
        f_ph = find_ph(slide, (PP_PLACEHOLDER.FOOTER,))
        if ftxt:
            if f_ph is not None:
                f_ph.text = ftxt
            else:
                fb = slide.shapes.add_textbox(Inches(safe_l), Inches(footer_t), Inches(safe_w - 0.9), Inches(0.30))
                fr = fb.text_frame.paragraphs[0].add_run()
                fr.text = ftxt
                fr.font.size = Pt(9.5)
                fr.font.name = pick_font(ftxt, minor_font)
                fr.font.color.rgb = RGBColor(100, 116, 139)

        sn_ph = find_ph(slide, (PP_PLACEHOLDER.SLIDE_NUMBER,))
        if sn_ph is None:
            nb = slide.shapes.add_textbox(Inches(safe_r - 0.8), Inches(footer_t), Inches(0.8), Inches(0.30))
            np_p = nb.text_frame.paragraphs[0]
            np_p.alignment = PP_ALIGN.RIGHT
            nr = np_p.add_run()
            nr.text = f"{s_idx} / {n_total}"
            nr.font.size = Pt(9.5)
            nr.font.name = minor_font
            nr.font.color.rgb = RGBColor(100, 116, 139)

        # Preserve / populate speaker notes
        n_txt = format_notes(s_spec.get("speaker_notes"))
        if n_txt:
            slide.notes_slide.notes_text_frame.text = n_txt

        cited_fts = [str(x) for x in ev.get("figures_tables", [])]
        unverified = [r for r in cited_fts if known_refs and r.lower() not in known_refs]
        evidence_entries.append(
            {
                "slide_number": s_idx,
                "narrative_stage": s_spec.get("narrative_stage", "content"),
                "target_layout_name": layout.name,
                "slide_title": title_txt,
                "section": ev.get("section", ""),
                "pages": ev.get("pages", []),
                "figures_tables": cited_fts,
                "evidence_type": ev.get("evidence_type", "text_quote"),
                "verbatim_quotes": ev.get("verbatim_quotes", []),
                "verified_metrics": ev.get("verified_metrics", []),
                "grounded_in_paper_index": len(unverified) == 0,
            }
        )
        slide_records.append(
            {
                "slide_number": s_idx,
                "layout_kind": kind,
                "target_layout_index": lmeta["layout_index"],
                "target_layout_name": layout.name,
                "body_font_pt": used_body_pt,
                "placed_figures": placed_figs_log,
            }
        )

    out_pptx = out_dir / (plan.get("output_pptx_name") or "adapted_presentation.pptx")
    prs.save(str(out_pptx))

    ev_map = {
        "schema_version": "1.0",
        "case_id": plan.get("case_id"),
        "total_slides": len(evidence_entries),
        "slides": evidence_entries,
    }
    ev_json = out_dir / "evidence_map.json"
    ev_md = out_dir / "evidence_map.md"
    ev_json.write_text(json.dumps(ev_map, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    write_evidence_map_md(ev_map, ev_md)

    dev_path = out_dir / "deviation_report.json"
    dev_path.write_text(
        json.dumps({"schema_version": "1.0", "case_id": plan.get("case_id"), "total_slides": n_total, "deviations": deviations}, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )

    manifest = {
        "schema_version": "1.0",
        "case_id": plan.get("case_id"),
        "target_template_path": str(tpl_path.resolve()),
        "target_template_sha256": sha256_file(tpl_path),
        "target_slide_master_sha256": theme.get("slide_master_sha256"),
        "target_theme_xml_sha256": theme.get("theme_xml_sha256"),
        "source_deck_path": source_ir.get("source_deck_path") if source_ir else None,
        "source_deck_sha256": source_ir.get("source_deck_sha256") if source_ir else None,
        "presentation_pptx": out_pptx.name,
        "presentation_path": str(out_pptx.resolve()),
        "presentation_sha256": sha256_file(out_pptx),
        "slide_count": len(prs.slides),
        "slide_width_in": round(sw, 3),
        "slide_height_in": round(sh, 3),
        "evidence_map_json_sha256": sha256_file(ev_json),
        "evidence_map_md_sha256": sha256_file(ev_md),
        "slides": slide_records,
    }
    (out_dir / "adaptation_manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    print(
        f"Adapted {len(prs.slides)} slides onto template '{tpl_path.name}' ({round(sw, 2)}x{round(sh, 2)} in) "
        f"-> {out_pptx.name} ({len(deviations)} logged deviations)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
