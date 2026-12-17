#!/usr/bin/env python3
"""Independent 10-invariant (A1-A10) template adaptation & batch-consistency auditor (ppt-710fbc72).

Renders real PDF/PNG previews (LibreOffice soffice + pdftoppm when installed, else
faithful Python OOXML preview renderer recorded honestly in render_report.json) and audits:
  A1  Editable OOXML .pptx structural integrity & native editable runs/tables
  A2  True Slide Master, Theme (fonts/colors), master chrome & slide dimension inheritance
  A3  Whole-deck batch consistency across ALL content slides 2..N (title alignment, footers)
  A4  Safe canvas bounds, master logo avoidance & zero content-box overlap collisions
  A5  Zero figure aspect-ratio distortion (<= 2% vs native pixel ratio) & intact media
  A6  Typography legibility floor (>= min_body_pt), WCAG 2.1 contrast & system font audit
  A7  Source content, tables, figures & non-empty speaker notes preservation
  A8  Page-level evidence_map.json/.md completeness & paper_index grounding
  A9  Non-blank rendered PDF/PNG previews & result.json output_contract compliance
  A10 SHA-256 provenance consistency across adaptation_manifest.json and on-disk deliverables
"""

from __future__ import annotations

import argparse
import io
import json
import re
import shutil
import subprocess
import sys
import textwrap
import zipfile
from pathlib import Path
from typing import Any

from pptx import Presentation  # type: ignore

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from profile_template_and_source import (  # noqa: E402
    EMU_PER_INCH,
    profile_template,
    sha256_file,
    wcag_contrast_ratio,
)


def boxes_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float], tol: float = 0.04) -> bool:
    return not (
        a[2] - tol <= b[0]
        or b[2] - tol <= a[0]
        or a[3] - tol <= b[1]
        or b[3] - tol <= a[1]
    )


def discover_installed_fonts() -> set[str]:
    names: set[str] = set()
    if shutil.which("fc-list"):
        res = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True)
        if res.returncode == 0:
            for ln in res.stdout.splitlines():
                for p in ln.split(","):
                    if p.strip():
                        names.add(p.strip().lower())
    try:
        from matplotlib import font_manager  # type: ignore

        for f in font_manager.fontManager.ttflist:
            names.add(f.name.strip().lower())
    except Exception:
        pass
    return names


def render_previews_python_fallback(pptx_path: Path, pdf_out: Path, png_dir: Path) -> list[Path]:
    import matplotlib  # type: ignore

    matplotlib.use("Agg")
    import matplotlib.patches as patches  # type: ignore
    import matplotlib.pyplot as plt  # type: ignore
    from matplotlib.backends.backend_pdf import PdfPages  # type: ignore
    from matplotlib import font_manager  # type: ignore
    from PIL import Image  # type: ignore

    prs = Presentation(str(pptx_path))
    sw = float(prs.slide_width) / EMU_PER_INCH
    sh = float(prs.slide_height) / EMU_PER_INCH
    png_dir.mkdir(parents=True, exist_ok=True)
    pdf_out.parent.mkdir(parents=True, exist_ok=True)

    inst = {f.name for f in font_manager.fontManager.ttflist}
    cjk = next((f for f in ("Noto Sans CJK SC", "Microsoft YaHei", "SimHei", "WenQuanYi Micro Hei") if f in inst), None)
    matplotlib.rcParams["font.sans-serif"] = ([cjk] if cjk else []) + ["DejaVu Sans", "Arial"]

    saved: list[Path] = []
    with PdfPages(str(pdf_out)) as pdf:
        for s_idx, slide in enumerate(prs.slides, start=1):
            fig = plt.figure(figsize=(sw, sh), dpi=130, facecolor="#FFFFFF")
            ax = fig.add_axes([0.0, 0.0, 1.0, 1.0], facecolor="#FFFFFF")
            ax.set_xlim(0.0, sw)
            ax.set_ylim(sh, 0.0)
            ax.axis("off")

            # Draw master static chrome bars/logos first so preview reflects inherited master!
            for mshp in slide.slide_layout.slide_master.shapes:
                if mshp.is_placeholder:
                    continue
                ml = float(mshp.left) / EMU_PER_INCH
                mt = float(mshp.top) / EMU_PER_INCH
                mw = float(mshp.width) / EMU_PER_INCH
                mh = float(mshp.height) / EMU_PER_INCH
                try:
                    if mshp.fill.type == 1:
                        ax.add_patch(patches.Rectangle((ml, mt), mw, mh, facecolor=f"#{mshp.fill.fore_color.rgb}", edgecolor="none", zorder=0.5))
                except Exception:
                    pass
                if mshp.has_text_frame and (mshp.text_frame.text or "").strip():
                    ax.text(ml + mw / 2, mt + mh / 2, (mshp.text_frame.text or "").strip(), fontsize=7.5, fontweight="bold", color="#FFFFFF", ha="center", va="center", zorder=0.8)

            for shp in slide.shapes:
                l = float(shp.left) / EMU_PER_INCH
                t = float(shp.top) / EMU_PER_INCH
                w = float(shp.width) / EMU_PER_INCH
                h = float(shp.height) / EMU_PER_INCH

                if shp.shape_type == 13:
                    try:
                        im = Image.open(io.BytesIO(shp.image.blob)).convert("RGB")
                        ax.imshow(im, extent=(l, l + w, t + h, t), zorder=3)
                    except Exception:
                        pass
                    continue

                if shp.has_table:
                    tbl = shp.table
                    nr, nc = len(tbl.rows), len(tbl.columns)
                    rh, cw = h / max(1, nr), w / max(1, nc)
                    for ri in range(nr):
                        for ci in range(nc):
                            cell = tbl.cell(ri, ci)
                            fc = "#17375E" if ri == 0 else ("#F8FAFC" if ri % 2 == 1 else "#FFFFFF")
                            tc = "#FFFFFF" if ri == 0 else "#0F172A"
                            ax.add_patch(patches.Rectangle((l + ci * cw, t + ri * rh), cw, rh, facecolor=fc, edgecolor="#CBD5E1", linewidth=0.7, zorder=3))
                            ax.text(l + ci * cw + cw * 0.06, t + ri * rh + rh * 0.52, " ".join((cell.text or "").split())[:30], fontsize=8.0, fontweight="bold" if ri == 0 else "normal", color=tc, ha="left", va="center", zorder=4)
                    continue

                try:
                    if shp.fill.type == 1:
                        ax.add_patch(patches.Rectangle((l, t), w, h, facecolor=f"#{shp.fill.fore_color.rgb}", edgecolor="none", zorder=1))
                except Exception:
                    pass

                if shp.has_text_frame:
                    y_cur = t + 0.12
                    for para in shp.text_frame.paragraphs:
                        ptxt = (para.text or "").strip()
                        if not ptxt:
                            continue
                        fs, fw, col = 12.0, "normal", "#0F172A"
                        if para.runs:
                            r0 = para.runs[0]
                            if r0.font.size is not None:
                                fs = float(r0.font.size.pt)
                            if r0.font.bold:
                                fw = "bold"
                            try:
                                if r0.font.color and r0.font.color.rgb:
                                    col = f"#{r0.font.color.rgb}"
                            except Exception:
                                pass
                        max_c = max(16, int((w * 72.0) / max(6.0, fs * 0.54)))
                        for wl in textwrap.wrap(ptxt, width=max_c, break_long_words=False) or [ptxt]:
                            if y_cur <= t + h + 0.15:
                                ax.text(l + 0.05, y_cur, wl, fontsize=fs * 0.78, fontweight=fw, color=col, ha="left", va="top", zorder=5)
                            y_cur += (fs * 1.32) / 72.0
                        y_cur += 0.05

            pp = png_dir / f"slide_{s_idx:02d}.png"
            fig.savefig(pp, dpi=130, facecolor="#FFFFFF")
            pdf.savefig(fig, facecolor="#FFFFFF")
            plt.close(fig)
            saved.append(pp)
    return saved


def render_previews(pptx_path: Path, out_dir: Path) -> dict[str, Any]:
    prev_root = out_dir / "previews"
    slides_dir = prev_root / "slides"
    prev_root.mkdir(parents=True, exist_ok=True)
    slides_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = prev_root / f"{pptx_path.stem}.pdf"

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    rep: dict[str, Any] = {"libreoffice_executed": False, "renderer": None, "pdf_path": None, "slide_pngs": [], "warnings": []}

    if soffice:
        r1 = subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(prev_root), str(pptx_path)], capture_output=True, text=True)
        if r1.returncode == 0 and pdf_path.is_file():
            rep["libreoffice_executed"] = True
            rep["renderer"] = "libreoffice_headless"
            rep["pdf_path"] = str(pdf_path.resolve())
            if pdftoppm:
                r2 = subprocess.run([pdftoppm, "-png", "-r", "150", str(pdf_path), str(slides_dir / "slide")], capture_output=True)
                if r2.returncode == 0:
                    rep["slide_pngs"] = [str(p.resolve()) for p in sorted(slides_dir.glob("slide*.png"))]
                    return rep
        else:
            rep["warnings"].append(f"LibreOffice error: {r1.stderr[:200]}")

    pngs = render_previews_python_fallback(pptx_path, pdf_path, slides_dir)
    rep["renderer"] = "python_pptx_matplotlib_fallback"
    rep["pdf_path"] = str(pdf_path.resolve()) if pdf_path.is_file() else None
    rep["slide_pngs"] = [str(p.resolve()) for p in pngs]
    if not soffice:
        rep["warnings"].append("LibreOffice (soffice) unavailable; previews rendered via Python OOXML fallback.")
    return rep


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify 10 hard invariants (A1-A10) on template-adapted academic PPTX.")
    parser.add_argument("--template", required=True, help="Path to target organizer .pptx template")
    parser.add_argument("--plan", required=True, help="Path to adaptation_plan.json")
    parser.add_argument("--output-dir", required=True, help="Output directory")
    parser.add_argument("--paper-index", default=None, help="Optional paper_index.json")
    parser.add_argument("--source-ir", default=None, help="Optional source_deck_ir.json")
    parser.add_argument("--case-json", default=None, help="Optional case.json")
    parser.add_argument("--require-result-json", action="store_true", help="Require valid result.json")
    parser.add_argument("--strict", action="store_true", help="Exit 1 if any invariant fails")
    args = parser.parse_args()

    tpl_path = Path(args.template)
    plan = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    out_dir = Path(args.output_dir)

    pptx_path = out_dir / (plan.get("output_pptx_name") or "adapted_presentation.pptx")
    ev_json = out_dir / "evidence_map.json"
    ev_md = out_dir / "evidence_map.md"
    manifest_path = out_dir / "adaptation_manifest.json"
    result_path = out_dir / "result.json"

    tpl_prof = profile_template(tpl_path)
    paper_index = json.loads(Path(args.paper_index).read_text(encoding="utf-8")) if args.paper_index and Path(args.paper_index).is_file() else {}
    source_ir = json.loads(Path(args.source_ir).read_text(encoding="utf-8")) if args.source_ir and Path(args.source_ir).is_file() else None
    case_data = json.loads(Path(args.case_json).read_text(encoding="utf-8")) if args.case_json and Path(args.case_json).is_file() else None
    manifest = json.loads(manifest_path.read_text(encoding="utf-8")) if manifest_path.is_file() else {}
    ev_map = json.loads(ev_json.read_text(encoding="utf-8")) if ev_json.is_file() else {}

    checks: list[dict[str, Any]] = []

    def add_check(cid: str, name: str, passed: bool, details: Any) -> None:
        checks.append({"id": cid, "name": name, "status": "PASS" if passed else "FAIL", "details": details})

    # A1: PPTX editability & ZIP integrity
    a1_issues: list[str] = []
    prs = None
    out_prof = None
    runs_cnt = 0
    if not pptx_path.is_file() or not zipfile.is_zipfile(pptx_path):
        a1_issues.append(f"Missing or invalid .pptx archive: {pptx_path}")
    else:
        try:
            prs = Presentation(str(pptx_path))
            out_prof = profile_template(pptx_path)
            for s in prs.slides:
                for shp in s.shapes:
                    if shp.has_text_frame:
                        runs_cnt += sum(1 for p in shp.text_frame.paragraphs for r in p.runs if (r.text or "").strip())
                    if shp.has_table:
                        runs_cnt += 1
            if runs_cnt < len(prs.slides):
                a1_issues.append(f"Insufficient editable text runs ({runs_cnt}) for {len(prs.slides)} slides")
        except Exception as exc:
            a1_issues.append(f"Open error: {exc}")
    add_check("A1", "pptx_editability_and_zip_integrity", len(a1_issues) == 0, {"editable_runs": runs_cnt, "issues": a1_issues})

    # A2: True Slide Master, Theme & Dimension inheritance
    a2_issues: list[str] = []
    if out_prof is not None and prs is not None:
        if abs(out_prof["slide_width_in"] - tpl_prof["slide_width_in"]) > 0.02 or abs(out_prof["slide_height_in"] - tpl_prof["slide_height_in"]) > 0.02:
            a2_issues.append(
                f"Slide dimensions drifted: template={tpl_prof['slide_width_in']}x{tpl_prof['slide_height_in']} vs output={out_prof['slide_width_in']}x{out_prof['slide_height_in']}"
            )
        t_mt = tpl_prof["master_and_theme"]
        o_mt = out_prof["master_and_theme"]
        if t_mt.get("major_font") != o_mt.get("major_font") or t_mt.get("minor_font") != o_mt.get("minor_font"):
            a2_issues.append(f"Theme fontScheme mismatch: template=({t_mt.get('major_font')},{t_mt.get('minor_font')}) vs output=({o_mt.get('major_font')},{o_mt.get('minor_font')})")
        for ck in ("dk1", "lt1", "accent1", "accent2"):
            if t_mt.get("colors", {}).get(ck) != o_mt.get("colors", {}).get(ck):
                a2_issues.append(f"Theme color '{ck}' mismatch: template={t_mt.get('colors', {}).get(ck)} vs output={o_mt.get('colors', {}).get(ck)}")
        t_chrome = {z["name"] for z in tpl_prof.get("master_exclusion_zones", [])}
        o_chrome = {z["name"] for z in out_prof.get("master_exclusion_zones", [])}
        missing_chrome = sorted(t_chrome - o_chrome)
        if missing_chrome:
            a2_issues.append(f"Template master chrome/logos missing in output deck: {missing_chrome}")
        t_lyt_names = {l["name"] for l in tpl_prof["slide_layouts"]}
        for s_i, slide in enumerate(prs.slides, start=1):
            if slide.slide_layout.name not in t_lyt_names:
                a2_issues.append(f"Slide {s_i} uses non-template layout '{slide.slide_layout.name}'")
    else:
        a2_issues.append("Output deck unavailable for master inheritance check")
    add_check("A2", "true_master_and_theme_inheritance", len(a2_issues) == 0, {"issues": a2_issues})

    # A3: Whole-deck batch consistency across ALL content slides 2..N
    a3_issues: list[str] = []
    title_tops: list[float] = []
    title_lefts: list[float] = []
    if prs is not None and len(prs.slides) >= 2:
        for s_i, slide in enumerate(list(prs.slides)[1:], start=2):
            tshp = slide.shapes.title
            if tshp is None:
                # Look for top-most textbox as title
                tbs = [sh for sh in slide.shapes if sh.has_text_frame and (sh.text_frame.text or "").strip()]
                tshp = min(tbs, key=lambda x: float(x.top)) if tbs else None
            if tshp is not None:
                title_tops.append(round(float(tshp.top) / EMU_PER_INCH, 3))
                title_lefts.append(round(float(tshp.left) / EMU_PER_INCH, 3))
            else:
                a3_issues.append(f"Slide {s_i}: missing title shape")
        if title_tops and (max(title_tops) - min(title_tops) > 0.16):
            a3_issues.append(f"Inconsistent title vertical baseline across content slides: {title_tops}")
        if title_lefts and (max(title_lefts) - min(title_lefts) > 0.16):
            a3_issues.append(f"Inconsistent title left alignment across content slides: {title_lefts}")
    add_check("A3", "whole_deck_batch_consistency", len(a3_issues) == 0, {"content_title_tops_in": title_tops, "content_title_lefts_in": title_lefts, "issues": a3_issues})

    # A4: Safe bounds, master exclusion avoidance & zero overlap
    a4_issues: list[str] = []
    exclusions = [tuple(z["bbox_in"]) for z in tpl_prof.get("master_exclusion_zones", [])]
    if prs is not None:
        sw = float(prs.slide_width) / EMU_PER_INCH
        sh = float(prs.slide_height) / EMU_PER_INCH
        for s_i, slide in enumerate(prs.slides, start=1):
            cboxes: list[tuple[str, tuple[float, float, float, float]]] = []
            for shp in slide.shapes:
                l = float(shp.left) / EMU_PER_INCH
                t = float(shp.top) / EMU_PER_INCH
                w = float(shp.width) / EMU_PER_INCH
                h = float(shp.height) / EMU_PER_INCH
                if l < -0.05 or t < -0.05 or l + w > sw + 0.08 or t + h > sh + 0.08:
                    a4_issues.append(f"Slide {s_i}: shape '{shp.name}' exceeds slide bounds")
                has_c = shp.has_table or shp.shape_type == 13 or (shp.has_text_frame and bool((shp.text_frame.text or "").strip()))
                if has_c:
                    box = (l, t, l + w, t + h)
                    cboxes.append((shp.name, box))
                    # Verify non-footer/non-title content does not overlap small master logo exclusion boxes
                    is_footer_or_title = (t < 1.25) or (t > sh - 0.55)
                    if not is_footer_or_title:
                        for ex_b in exclusions:
                            ew, eh = ex_b[2] - ex_b[0], ex_b[3] - ex_b[1]
                            if ew < sw * 0.45 and eh < sh * 0.45 and boxes_overlap(box, ex_b, tol=0.04):
                                a4_issues.append(f"Slide {s_i}: '{shp.name}' collides with master branding zone {ex_b}")
            for i in range(len(cboxes)):
                for j in range(i + 1, len(cboxes)):
                    if boxes_overlap(cboxes[i][1], cboxes[j][1], tol=0.05):
                        a4_issues.append(f"Slide {s_i}: overlap between '{cboxes[i][0]}' and '{cboxes[j][0]}'")
    add_check("A4", "safe_bounds_and_zero_overlap", len(a4_issues) == 0, {"issues": a4_issues})

    # A5: Zero figure aspect-ratio distortion (<= 2%) & media integrity
    a5_issues: list[str] = []
    fig_audits: list[dict[str, Any]] = []
    if prs is not None:
        from PIL import Image  # type: ignore

        for s_i, slide in enumerate(prs.slides, start=1):
            for shp in slide.shapes:
                if shp.shape_type != 13:
                    continue
                try:
                    with Image.open(io.BytesIO(shp.image.blob)) as im:
                        pw, ph = im.size
                    nat_ar = pw / max(1.0, float(ph))
                    pl_ar = float(shp.width) / max(1.0, float(shp.height))
                    rel_err = abs(pl_ar - nat_ar) / max(1e-6, nat_ar)
                    fig_audits.append({"slide": s_i, "native_ar": round(nat_ar, 4), "placed_ar": round(pl_ar, 4), "rel_err": round(rel_err, 4)})
                    if rel_err > 0.02:
                        a5_issues.append(f"Slide {s_i}: figure stretched/distorted (native AR={nat_ar:.3f}, placed AR={pl_ar:.3f}, err={rel_err*100:.1f}%)")
                except Exception as exc:
                    a5_issues.append(f"Slide {s_i}: broken embedded image blob ({exc})")
    add_check("A5", "figure_aspect_ratio_and_media_integrity", len(a5_issues) == 0, {"figures_checked": len(fig_audits), "details": fig_audits, "issues": a5_issues})

    # A6: Typography legibility floor, WCAG contrast & system font audit
    a6_issues: list[str] = []
    min_body_pt = float((plan.get("batch_rules") or {}).get("min_body_font_pt", 11.0))
    fonts_used: set[str] = set()
    bg_hex = tpl_prof["master_and_theme"].get("colors", {}).get("lt1", "#FFFFFF")
    if prs is not None:
        sh = float(prs.slide_height) / EMU_PER_INCH
        for s_i, slide in enumerate(prs.slides, start=1):
            for shp in slide.shapes:
                if not shp.has_text_frame or not (shp.text_frame.text or "").strip():
                    continue
                t_in = float(shp.top) / EMU_PER_INCH
                h_in = float(shp.height) / EMU_PER_INCH
                is_small_meta = (t_in > sh - 0.62) or (h_in < 0.56)
                shape_bg = bg_hex
                try:
                    if shp.fill.type == 1:
                        shape_bg = f"#{shp.fill.fore_color.rgb}"
                except Exception:
                    pass
                for para in shp.text_frame.paragraphs:
                    for r in para.runs:
                        if not (r.text or "").strip():
                            continue
                        if r.font.name:
                            fonts_used.add(r.font.name)
                        if not is_small_meta and r.font.size is not None and float(r.font.size.pt) < min_body_pt - 0.1:
                            a6_issues.append(f"Slide {s_i}: body font {r.font.size.pt}pt < min {min_body_pt}pt")
                        try:
                            if r.font.color and r.font.color.rgb:
                                fg_hex = f"#{r.font.color.rgb}"
                                cr = wcag_contrast_ratio(fg_hex, shape_bg)
                                req_cr = 3.0 if is_small_meta else 4.5
                                if cr < req_cr:
                                    a6_issues.append(f"Slide {s_i}: low WCAG contrast {cr}:1 ({fg_hex} on {shape_bg})")
                        except Exception:
                            pass
    installed = discover_installed_fonts()
    missing_fonts = sorted(f for f in fonts_used if f.lower() not in installed)
    add_check("A6", "typography_contrast_and_legibility", len(a6_issues) == 0, {"fonts_used": sorted(fonts_used), "missing_system_fonts": missing_fonts, "issues": a6_issues})

    # A7: Source content, tables, figures & speaker notes preservation
    a7_issues: list[str] = []
    if prs is not None:
        if source_ir is not None:
            src_slides = source_ir.get("slides", [])
            if len(prs.slides) < len(src_slides):
                a7_issues.append(f"Slides dropped during migration: source={len(src_slides)} vs output={len(prs.slides)}")
            src_tbls = sum(len(s.get("tables", [])) for s in src_slides)
            out_tbls = sum(1 for sl in prs.slides for sh in sl.shapes if sh.has_table)
            if out_tbls < src_tbls:
                a7_issues.append(f"Native tables dropped during migration: source={src_tbls} vs output={out_tbls}")
            src_imgs = sum(len(s.get("figures", [])) for s in src_slides)
            out_imgs = sum(1 for sl in prs.slides for sh in sl.shapes if sh.shape_type == 13)
            if out_imgs < src_imgs:
                a7_issues.append(f"Embedded figures dropped during migration: source={src_imgs} vs output={out_imgs}")
        for s_i, slide in enumerate(prs.slides, start=1):
            nt = ""
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                nt = (slide.notes_slide.notes_text_frame.text or "").strip()
            if len(nt) < 20:
                a7_issues.append(f"Slide {s_i}: missing or truncated speaker notes")
    add_check("A7", "content_and_speaker_notes_preservation", len(a7_issues) == 0, {"issues": a7_issues})

    # A8: Page-level evidence_map completeness & paper grounding
    a8_issues: list[str] = []
    known_refs = {ft["id"].lower() for ft in paper_index.get("figures_and_tables", [])}
    if not ev_json.is_file() or not ev_md.is_file():
        a8_issues.append("Missing evidence_map.json or evidence_map.md")
    else:
        ev_slides = ev_map.get("slides", [])
        if prs is not None and len(ev_slides) != len(prs.slides):
            a8_issues.append(f"evidence_map slide count {len(ev_slides)} != deck {len(prs.slides)}")
        for es in ev_slides:
            for ref in es.get("figures_tables", []):
                if known_refs and str(ref).lower() not in known_refs:
                    a8_issues.append(f"Slide {es.get('slide_number')}: unverified reference '{ref}' not in paper_index.json")
    add_check("A8", "evidence_map_and_grounding", len(a8_issues) == 0, {"issues": a8_issues})

    # A9: Rendered previews & result.json contract
    a9_issues: list[str] = []
    rrep: dict[str, Any] = {}
    if prs is not None:
        rrep = render_previews(pptx_path, out_dir)
        rrep["fonts_used"] = sorted(fonts_used)
        rrep["missing_system_fonts"] = missing_fonts
        (out_dir / "render_report.json").write_text(json.dumps(rrep, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        pngs = [Path(p) for p in rrep.get("slide_pngs", [])]
        if len(pngs) != len(prs.slides):
            a9_issues.append(f"Expected {len(prs.slides)} slide PNG previews, found {len(pngs)}")
        for pp in pngs:
            if not pp.is_file() or pp.stat().st_size < 2048 or pp.read_bytes()[:8] != b"\x89PNG\r\n\x1a\n":
                a9_issues.append(f"Invalid PNG preview: {pp}")
        if not rrep.get("pdf_path") or not Path(rrep["pdf_path"]).is_file():
            a9_issues.append("Missing rendered preview PDF")

    if args.require_result_json:
        if not result_path.is_file():
            a9_issues.append("Missing required result.json")
        else:
            rj = json.loads(result_path.read_text(encoding="utf-8"))
            if not rj.get("case_id"):
                a9_issues.append("result.json missing case_id")
            if isinstance(case_data, dict):
                exp_cid = case_data.get("case_id") or case_data.get("id")
                if exp_cid and rj.get("case_id") != exp_cid:
                    a9_issues.append(f"result.json case_id mismatch: {rj.get('case_id')} != {exp_cid}")
                oc = case_data.get("output_contract")
                req_keys = (
                    oc.get("required_fields")
                    if isinstance(oc, dict) and isinstance(oc.get("required_fields"), list)
                    else (list(oc.keys()) if isinstance(oc, dict) else (oc if isinstance(oc, list) else []))
                )
                for k in req_keys:
                    if isinstance(k, str) and k not in rj:
                        a9_issues.append(f"result.json missing output_contract key '{k}'")
    add_check("A9", "rendered_preview_and_contract", len(a9_issues) == 0, {"renderer": rrep.get("renderer"), "issues": a9_issues})

    # A10: SHA-256 provenance integrity
    a10_issues: list[str] = []
    if not manifest_path.is_file():
        a10_issues.append("Missing adaptation_manifest.json")
    else:
        if manifest.get("target_template_sha256") != sha256_file(tpl_path):
            a10_issues.append("target_template_sha256 mismatch")
        if pptx_path.is_file() and manifest.get("presentation_sha256") != sha256_file(pptx_path):
            a10_issues.append("presentation_sha256 mismatch")
        if ev_json.is_file() and manifest.get("evidence_map_json_sha256") != sha256_file(ev_json):
            a10_issues.append("evidence_map_json_sha256 mismatch")
    add_check("A10", "provenance_and_reproducibility", len(a10_issues) == 0, {"issues": a10_issues})

    passed = sum(1 for c in checks if c["status"] == "PASS")
    total = len(checks)
    overall = "PASS" if passed == total else "FAIL"

    vrep = {
        "schema_version": "1.0",
        "overall_status": overall,
        "passed_checks": passed,
        "total_checks": total,
        "presentation_pptx": str(pptx_path),
        "checks": checks,
    }
    vrep_path = out_dir / "verification_report.json"
    vrep_path.write_text(json.dumps(vrep, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    print(f"Template adaptation verification: {overall} ({passed}/{total} invariants passed) -> {vrep_path}")
    for c in checks:
        print(f"  [{c['status']}] {c['id']} {c['name']}")
        if c["status"] != "PASS":
            for iss in (c["details"].get("issues") or [])[:5]:
                print(f"         - {iss}")

    if args.strict and overall != "PASS":
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
