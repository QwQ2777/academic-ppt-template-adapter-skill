#!/usr/bin/env python3
"""Offline self-test suite for academic-ppt-template-adapter (ppt-710fbc72).

Runs entirely in an isolated temporary directory on synthetic data only:
  1. Real 4:3 starting deck -> Branded 16:9 Master Template direct migration + result.json (10/10 PASS).
  2. Plan-driven multi-figure + native table adaptation onto branded 16:9 template with paper grounding (10/10 PASS).
  3. Reverse aspect-ratio adaptation (16:9 -> compact 4:3 conference template) (10/10 PASS).
  4. Missing figure graceful deviation logging.
  5. Adversarial defect detection catching A2 (fake master), A3 (partial batch drift),
     A5 (stretched figure), A6 (7.5pt body collapse), and A10 (SHA-256 drift).
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def run_py(script: Path, args: list[str], expect_ok: bool = True) -> subprocess.CompletedProcess[str]:
    cmd = [sys.executable, "-B", str(script), *args]
    proc = subprocess.run(cmd, capture_output=True, text=True)
    if expect_ok and proc.returncode != 0:
        raise AssertionError(
            f"Command failed (rc={proc.returncode}): {' '.join(cmd)}\n"
            f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def make_synthetic_figures(fig_dir: Path) -> None:
    import matplotlib  # type: ignore

    matplotlib.use("Agg")
    import matplotlib.patches as patches  # type: ignore
    import matplotlib.pyplot as plt  # type: ignore
    import numpy as np  # type: ignore

    # Figure 1: Dual-wavelength schematic
    fig, ax = plt.subplots(figsize=(4.8, 3.0), dpi=180, facecolor="#FFFFFF")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 4.5)
    ax.axis("off")
    ax.add_patch(patches.FancyBboxPatch((0.5, 2.5), 3.6, 1.2, boxstyle="round,pad=0.06,rounding_size=0.18", facecolor="#E8F1FA", edgecolor="#0072B2", lw=1.6))
    ax.text(2.3, 3.1, "Sample Channel\n(450 nm)", ha="center", va="center", fontsize=9.5, fontweight="bold", color="#0F172A")
    ax.add_patch(patches.FancyBboxPatch((0.5, 0.7), 3.6, 1.2, boxstyle="round,pad=0.06,rounding_size=0.18", facecolor="#FEF3E2", edgecolor="#D97706", lw=1.6))
    ax.text(2.3, 1.3, "Internal Ref\n(620 nm)", ha="center", va="center", fontsize=9.5, fontweight="bold", color="#0F172A")
    ax.add_patch(patches.FancyBboxPatch((5.5, 1.5), 3.8, 1.5, boxstyle="round,pad=0.06,rounding_size=0.18", facecolor="#E6F5F0", edgecolor="#009E73", lw=1.6))
    ax.text(7.4, 2.25, "Ratio Calibration\nCV: 8.4% -> 1.9%", ha="center", va="center", fontsize=9.5, fontweight="bold", color="#0F172A")
    ax.annotate("", xy=(5.42, 2.5), xytext=(4.2, 3.1), arrowprops={"arrowstyle": "-|>", "color": "#334155", "lw": 1.6})
    ax.annotate("", xy=(5.42, 2.0), xytext=(4.2, 1.3), arrowprops={"arrowstyle": "-|>", "color": "#334155", "lw": 1.6})
    ax.set_title("Dual-Wavelength Cartridge Schematic", fontsize=10.5, fontweight="bold")
    fig.savefig(fig_dir / "fig1_cartridge.png", dpi=180, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)

    # Figure 2: Calibration curve
    fig, ax = plt.subplots(figsize=(4.8, 3.0), dpi=180, facecolor="#FFFFFF")
    conc = np.array([10, 50, 100, 200, 350, 500], dtype=float)
    y_dual = 0.0018 * conc + 0.04
    y_raw = 0.0016 * conc + 0.09 + np.array([0.02, -0.04, 0.05, -0.06, 0.07, -0.03])
    ax.errorbar(conc, y_dual, yerr=0.015, fmt="-o", color="#0072B2", capsize=3, lw=2, label="Dual-Ref (CV 1.9%)")
    ax.errorbar(conc, y_raw, yerr=0.06, fmt="--s", color="#D55E00", capsize=3, lw=1.5, label="Raw (CV 8.4%)")
    ax.set_xlabel("Analyte Concentration (μM)", fontsize=9)
    ax.set_ylabel("Calibrated Signal (a.u.)", fontsize=9)
    ax.set_title("Calibration Reproducibility (n = 36)", fontsize=10, fontweight="bold")
    ax.legend(fontsize=8, loc="upper left")
    ax.grid(alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig.savefig(fig_dir / "fig2_calibration.png", dpi=180, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)


def make_branded_template(path: Path, width_in: float = 13.333, height_in: float = 7.5, brand_text: str = "SCI-CONF 2026") -> None:
    from copy import deepcopy
    from pptx import Presentation  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    master = prs.slide_masters[0]

    # Build static master branding shapes via a temporary slide and embed their XML into slideMaster1.xml
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    top_bar = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(width_in), Inches(0.14))
    top_bar.name = "MasterTopRibbon"
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = RGBColor(23, 55, 94)
    top_bar.line.fill.background()

    logo = s0.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(width_in - 1.65), Inches(0.22), Inches(1.45), Inches(0.36))
    logo.name = "MasterBrandLogo"
    logo.fill.solid()
    logo.fill.fore_color.rgb = RGBColor(0, 122, 89)
    logo.line.fill.background()
    r = logo.text_frame.paragraphs[0].add_run()
    r.text = brand_text
    r.font.bold = True
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGBColor(255, 255, 255)

    master.shapes._spTree.append(deepcopy(top_bar._element))
    master.shapes._spTree.append(deepcopy(logo._element))
    s0.shapes._spTree.remove(top_bar._element)
    s0.shapes._spTree.remove(logo._element)

    if s0.shapes.title:
        s0.shapes.title.text = "TEMPLATE SAMPLE PLACEHOLDER SLIDE"
    prs.save(str(path))


def make_old_4x3_source_deck(path: Path, fig_dir: Path) -> None:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(7.5)

    # Slide 1: Cover
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Hybrid Spectrophotometric Calibration for Microfluidic Biosensors"
    s1.placeholders[1].text = "D. Wu, E. Park | Legacy 4:3 Draft Deck"
    s1.notes_slide.notes_text_frame.text = "[Transition] Introduce the biosensor calibration challenge and headline CV improvement."

    # Slide 2: Motivation bullets
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Cartridge Path-Length Drift Limits Point-of-Care Accuracy"
    s2.placeholders[1].text = "Disposable cartridges show 8.4% optical CV.\nSingle-reference correction fails under turbidity drift.\nGoal: sub-2% reproducibility without per-chip calibration."
    s2.notes_slide.notes_text_frame.text = "[Delivery & Emphasis] Emphasize clinical accuracy requirements and why single-wavelength references drift."

    # Slide 3: Single figure + bullets
    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "Dual-Wavelength Cartridge Eliminates Turbidity Drift"
    tb = s3.shapes.add_textbox(Inches(0.6), Inches(1.6), Inches(4.0), Inches(4.0))
    tb.text_frame.text = "450 nm analyte channel paired with 620 nm reference.\nReal-time ratio normalization cancels path-length drift."
    s3.shapes.add_picture(str(fig_dir / "fig1_cartridge.png"), Inches(4.8), Inches(1.8), width=Inches(4.6))
    s3.notes_slide.notes_text_frame.text = "[Delivery & Emphasis] Walk through the dual-wavelength optical path shown in Figure 1."

    # Slide 4: Native Table
    s4 = prs.slides.add_slide(prs.slide_layouts[5])
    s4.shapes.title.text = "Benchmark Table Confirms R^2 = 0.996 and 2.4 μM LoD"
    tbl = s4.shapes.add_table(4, 4, Inches(0.8), Inches(1.8), Inches(8.4), Inches(2.4)).table
    rows = [
        ["Method", "Linearity R^2", "CV (%)", "LoD (μM)"],
        ["Raw Absorbance", "0.941", "8.4", "14.2"],
        ["Single-Ref", "0.972", "4.6", "7.8"],
        ["Dual-Ref (Ours)", "0.996", "1.9", "2.4"],
    ]
    for ri, rv in enumerate(rows):
        for ci, val in enumerate(rv):
            tbl.cell(ri, ci).text = val
    s4.notes_slide.notes_text_frame.text = "[Q&A Evidence Backup] All 36 cartridges tested at 25 °C across 10-500 μM."

    # Slide 5: Multi-figure (2 figures)
    s5 = prs.slides.add_slide(prs.slide_layouts[5])
    s5.shapes.title.text = "Side-by-Side Architecture and Calibration Curves"
    s5.shapes.add_picture(str(fig_dir / "fig1_cartridge.png"), Inches(0.6), Inches(1.8), width=Inches(4.2))
    s5.shapes.add_picture(str(fig_dir / "fig2_calibration.png"), Inches(5.1), Inches(1.8), width=Inches(4.2))
    s5.notes_slide.notes_text_frame.text = "[Transition] Summarize both cartridge hardware and n=36 experimental validation."

    prs.save(str(path))


def main() -> int:
    parser = argparse.ArgumentParser(description="Run offline self-tests for academic-ppt-template-adapter.")
    parser.add_argument("--keep-demo-dir", default=None, help="Optional dir outside submission/ for visual preview PNGs.")
    args = parser.parse_args()

    skill_dir = Path(__file__).resolve().parent.parent
    scripts_dir = skill_dir / "scripts"
    example_dir = skill_dir / "examples" / "synthetic_template_case"

    profile_py = scripts_dir / "profile_template_and_source.py"
    migrate_py = scripts_dir / "migrate_and_adapt_deck.py"
    verify_py = scripts_dir / "verify_adaptation.py"

    with tempfile.TemporaryDirectory(prefix="ppt_710fbc72_selftest_") as tmp:
        root = Path(tmp)
        in_dir = root / "input"
        shutil.copytree(example_dir, in_dir)
        make_synthetic_figures(in_dir)

        tpl_16x9 = in_dir / "target_16x9_template.pptx"
        src_4x3 = in_dir / "legacy_4x3_source.pptx"
        make_branded_template(tpl_16x9, 13.333, 7.5, "SCI-CONF 2026")
        make_old_4x3_source_deck(src_4x3, in_dir)

        case_json = in_dir / "case.json"
        case_payload = {
            "case_id": "synthetic-tpl-adapt-001",
            "output_contract": {
                "required_fields": [
                    "case_id",
                    "status",
                    "presentation_pptx",
                    "evidence_map_json",
                    "adaptation_manifest_json",
                    "deviation_report_json",
                ]
            },
        }
        case_json.write_text(json.dumps(case_payload, indent=2), encoding="utf-8")

        # ------------------------------------------------------------------
        # Test 1: Direct 4:3 -> 16:9 Branded Template Auto-Migration
        # ------------------------------------------------------------------
        w1, o1 = root / "work1", root / "out_auto_migrate"
        run_py(
            profile_py,
            [
                "--input-dir", str(in_dir),
                "--work-dir", str(w1),
                "--case-json", str(case_json),
                "--template-pptx", str(tpl_16x9),
                "--source-deck-pptx", str(src_4x3),
            ],
        )
        run_py(
            migrate_py,
            [
                "--template", str(tpl_16x9),
                "--source-ir", str(w1 / "source_deck_ir.json"),
                "--paper-index", str(w1 / "paper_index.json"),
                "--out-dir", str(o1),
                "--work-dir", str(w1),
            ],
        )
        # Update auto plan case_id to match case.json for result contract check
        auto_plan = w1 / "auto_adaptation_plan.json"
        ap_data = json.loads(auto_plan.read_text(encoding="utf-8"))
        ap_data["case_id"] = "synthetic-tpl-adapt-001"
        auto_plan.write_text(json.dumps(ap_data, indent=2), encoding="utf-8")

        res1 = {
            "case_id": "synthetic-tpl-adapt-001",
            "status": "completed",
            "presentation_pptx": str(o1 / "adapted_presentation.pptx"),
            "evidence_map_json": str(o1 / "evidence_map.json"),
            "adaptation_manifest_json": str(o1 / "adaptation_manifest.json"),
            "deviation_report_json": str(o1 / "deviation_report.json"),
        }
        (o1 / "result.json").write_text(json.dumps(res1, indent=2), encoding="utf-8")

        run_py(
            verify_py,
            [
                "--template", str(tpl_16x9),
                "--plan", str(auto_plan),
                "--source-ir", str(w1 / "source_deck_ir.json"),
                "--paper-index", str(w1 / "paper_index.json"),
                "--output-dir", str(o1),
                "--case-json", str(case_json),
                "--require-result-json",
                "--strict",
            ],
        )
        print("[PASS] Test 1: Direct 4:3 -> 16:9 branded template auto-migration + result.json (10/10 PASS)")

        if args.keep_demo_dir:
            demo = Path(args.keep_demo_dir)
            if demo.exists():
                shutil.rmtree(demo)
            shutil.copytree(o1 / "previews" / "slides", demo)
            print(f"Saved migrated 16:9 slide previews to: {demo}")

        # ------------------------------------------------------------------
        # Test 2: Plan-driven adaptation with multi-figure + paper grounding
        # ------------------------------------------------------------------
        o2 = root / "out_plan_16x9"
        run_py(
            migrate_py,
            [
                "--template", str(tpl_16x9),
                "--plan", str(in_dir / "adaptation_plan_example.json"),
                "--paper-index", str(w1 / "paper_index.json"),
                "--out-dir", str(o2),
                "--work-dir", str(w1),
                "--asset-base-dir", str(in_dir),
            ],
        )
        run_py(
            verify_py,
            [
                "--template", str(tpl_16x9),
                "--plan", str(in_dir / "adaptation_plan_example.json"),
                "--paper-index", str(w1 / "paper_index.json"),
                "--output-dir", str(o2),
                "--strict",
            ],
        )
        print("[PASS] Test 2: Plan-driven 16:9 branded adaptation with multi-figure & paper grounding (10/10 PASS)")

        # ------------------------------------------------------------------
        # Test 3: Reverse aspect-ratio adaptation (compact 4:3 template)
        # ------------------------------------------------------------------
        tpl_4x3 = root / "target_4x3_template.pptx"
        make_branded_template(tpl_4x3, 10.0, 7.5, "SYMP 4:3")
        o3 = root / "out_plan_4x3"
        run_py(
            migrate_py,
            [
                "--template", str(tpl_4x3),
                "--plan", str(in_dir / "adaptation_plan_example.json"),
                "--paper-index", str(w1 / "paper_index.json"),
                "--out-dir", str(o3),
                "--work-dir", str(w1),
                "--asset-base-dir", str(in_dir),
            ],
        )
        run_py(
            verify_py,
            [
                "--template", str(tpl_4x3),
                "--plan", str(in_dir / "adaptation_plan_example.json"),
                "--paper-index", str(w1 / "paper_index.json"),
                "--output-dir", str(o3),
                "--strict",
            ],
        )
        print("[PASS] Test 3: Compact 4:3 template reflow verified with zero clipping/stretching (10/10 PASS)")

        # ------------------------------------------------------------------
        # Test 4: Missing figure graceful deviation logging
        # ------------------------------------------------------------------
        o4 = root / "out_missing_fig"
        mplan = json.loads((in_dir / "adaptation_plan_example.json").read_text(encoding="utf-8"))
        mplan["slides"][2]["figures"][0]["path"] = "does_not_exist.png"
        mplan_path = root / "missing_fig_plan.json"
        mplan_path.write_text(json.dumps(mplan, indent=2), encoding="utf-8")
        run_py(
            migrate_py,
            [
                "--template", str(tpl_16x9),
                "--plan", str(mplan_path),
                "--out-dir", str(o4),
                "--asset-base-dir", str(in_dir),
            ],
        )
        devs = json.loads((o4 / "deviation_report.json").read_text(encoding="utf-8"))["deviations"]
        assert any(d.get("code") == "missing_figure_asset" for d in devs)
        print("[PASS] Test 4: Missing figure graceful deviation logging verified")

        # ------------------------------------------------------------------
        # Test 5: Adversarial template fraud, stretch, drift & font collapse catch
        # ------------------------------------------------------------------
        from pptx import Presentation  # type: ignore
        from pptx.util import Inches, Pt  # type: ignore

        o5 = root / "out_tamper"
        shutil.copytree(o2, o5)
        pptx_t = o5 / "adapted_biosensor_talk.pptx"
        prs_t = Presentation(str(pptx_t))
        # 1) Stretch first picture on Slide 3 by 1.45x horizontally -> A5 FAIL
        for sh in prs_t.slides[2].shapes:
            if sh.shape_type == 13:
                sh.width = int(sh.width * 1.45)
                break
        # 2) Shift Slide 4 title downward by 0.8 in (partial batch drift) -> A3 FAIL
        if prs_t.slides[3].shapes.title:
            prs_t.slides[3].shapes.title.top += Inches(0.8)
        # 3) Collapse Slide 2 body font to 7.5 pt -> A6 FAIL
        for sh in prs_t.slides[1].shapes:
            if sh.has_text_frame and sh != prs_t.slides[1].shapes.title and (sh.text_frame.text or "").strip():
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        r.font.size = Pt(7.5)
                break
        prs_t.save(str(pptx_t))

        t_proc = run_py(
            verify_py,
            [
                "--template", str(tpl_16x9),
                "--plan", str(in_dir / "adaptation_plan_example.json"),
                "--paper-index", str(w1 / "paper_index.json"),
                "--output-dir", str(o5),
                "--strict",
            ],
            expect_ok=False,
        )
        assert t_proc.returncode != 0
        trep = json.loads((o5 / "verification_report.json").read_text(encoding="utf-8"))
        st = {c["id"]: c["status"] for c in trep["checks"]}
        for expected_fail in ("A3", "A5", "A6", "A10"):
            assert st[expected_fail] == "FAIL", f"Expected {expected_fail} FAIL on tampered deck, got {st}"

        # Also test fake master (blank Presentation instead of target template) -> A2 FAIL
        o5b = root / "out_fake_master"
        shutil.copytree(o2, o5b)
        fake_prs = Presentation()
        fake_prs.slide_width = Inches(10.0)
        fake_prs.slide_height = Inches(7.5)
        fake_prs.slides.add_slide(fake_prs.slide_layouts[0]).shapes.title.text = "Fake Non-Template Slide"
        fake_prs.save(str(o5b / "adapted_biosensor_talk.pptx"))
        run_py(
            verify_py,
            [
                "--template", str(tpl_16x9),
                "--plan", str(in_dir / "adaptation_plan_example.json"),
                "--output-dir", str(o5b),
                "--strict",
            ],
            expect_ok=False,
        )
        st2 = {c["id"]: c["status"] for c in json.loads((o5b / "verification_report.json").read_text(encoding="utf-8"))["checks"]}
        assert st2["A2"] == "FAIL", f"Expected A2 FAIL on fake master deck, got {st2}"
        print("[PASS] Test 5: Adversarial detection caught A2 (fake master), A3 (batch drift), A5 (stretched fig), A6 (7.5pt), A10 (SHA-256)")

    print("\nALL 5 TEMPLATE-ADAPTER SELF-TESTS PASSED SUCCESSFULLY.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
