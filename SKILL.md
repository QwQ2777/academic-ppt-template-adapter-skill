---
name: academic-ppt-template-adapter
description: >-
  Use this skill to adapt or migrate an academic presentation (.pptx) or
  research paper materials onto an organizer-specified master/layout .pptx
  template—preserving true Slide Master/Theme/Placeholder inheritance,
  reflowing text and multi-figure layouts cleanly across aspect-ratio changes
  (e.g. 4:3 to 16:9) without stretching figures or shrinking text below
  legibility, enforcing whole-deck batch consistency and WCAG contrast,
  retaining page-level paper evidence maps and speaker notes, and verifying
  rendered previews across 10 hard invariants (A1-A10).
---

# Academic PPT Template & Layout Adaptation Skill (`academic-ppt-template-adapter`)

Migrate an existing academic slide deck—or adapt research paper materials—into
a **target `.pptx` master/layout template** with **verifiable Slide Master &
Theme inheritance, aspect-ratio-locked figures, explainable font/spacing
ladders, whole-deck batch consistency, intact speaker notes & evidence maps,
and real rendered PDF/PNG previews**.

> **Core design principle**: Template adaptation is NOT recoloring three slides
> or pasting raw text into a blank file. Always (1) forensically profile the
> target template's `slideMaster`, `theme1.xml`, `slide_layouts`, placeholder
> geometry, and master logo exclusion zones (`profile_template_and_source.py`),
> (2) extract any starting deck losslessly (all slides, tables, images, notes)
> and index paper evidence anchors, (3) build directly on `Presentation(target_template)`
> applying unified layout, font-ladder, contrast, and aspect-locked figure
> rules across **every slide** (`migrate_and_adapt_deck.py`), and (4) render
> real PDF/PNG previews and audit all 10 hard invariants (`verify_adaptation.py --strict`)
> including byte-verifiable master inheritance (`A2`), whole-deck alignment
> consistency (`A3`), and zero figure stretching (`A5`).

---

## 1. Scope & Non-Negotiable Guardrails

### In Scope
1. **True Master, Theme & Layout Inheritance**:
   - Always open the target `.pptx` template directly (`Presentation(target_template)`),
     clear sample slides cleanly via relationship-safe XML removal, and map
     every output slide onto real `slide_layouts` and real placeholders
     (`TITLE`, `SUBTITLE`, `BODY`, `OBJECT`, `FOOTER`, `SLIDE_NUMBER`).
   - Preserve the template's Slide Master logos, headers/footers, slide
     dimensions, `theme1.xml` font scheme, and color scheme—never build a
     conflicting blank deck from scratch when a template is provided.
2. **Safe-Zone Reflow Across Aspect Ratios (e.g. 4:3 ↔ 16:9)**:
   - Compute each layout's safe content zone excluding title placeholders,
     footers, and master decorative/logo boxes.
   - Apply an explainable typography ladder (`Title 20–26 pt`, `Body 16 → 11 pt`
     strict floor, `Table 12 → 10.5 pt`, `Caption/Footer 9.5–10 pt`)—never
     crushing body text to unreadable `7–8 pt` to hide overflow.
3. **Aspect-Ratio-Locked Figure & Multi-Figure Adaptation**:
   - Scale every single or side-by-side embedded figure strictly preserving its
     native pixel aspect ratio (`rel_err <= 2%`, audited by `A5`) while keeping
     axes, legends, captions, and explicit evidence-type badges legible.
4. **Typography, CJK-Latin Pairing & WCAG Contrast**:
   - Pair template Latin fonts with installed CJK sans-serif fonts when Chinese
     appears, audit system font availability (`fc-list`/font manager), and
     enforce WCAG 2.1 contrast (`>= 4.5:1` for body text, `>= 3.0:1` for large
     headers/badges).
5. **Whole-Deck Batch Consistency & Full Content/Evidence Preservation**:
   - Enforce consistent title position, margins, typography hierarchy, footers,
     and slide numbers across **all slides `1..N`** (eliminating partial
     first-3-slides-only adaptation).
   - Preserve 100% of source scientific facts, numbers, units, native tables,
     speaker notes, and page-level paper evidence mappings (`evidence_map.json`
     + `evidence_map.md`).
6. **Cross-Cutting Export Rendering & Per-Slide Deviation Logging**:
   - Render real `.pdf` + per-slide `.png` previews (`soffice` + `pdftoppm`
     when installed, else honest Python OOXML fallback), log every adaptation
     decision and fallback in `deviation_report.json` and `render_report.json`,
     and verify all 10 invariants (`A1`–`A10`).

### Out of Scope
- Fabricating unstated scientific results or silently dropping slides,
  tables, figures, or speaker notes to make content fit.
- Claiming LibreOffice / PowerPoint export passed when those tools were not
  actually executed.

---

## 2. Runtime Paths & Bundled Toolkit

Locate `SKILL_DIR` at runtime (typically `/skills/weekly-skill`):

| Script / Resource | Purpose |
|---|---|
| `scripts/profile_template_and_source.py` | Phase 0 profiler: Snapshots `/input/` + SHA-256, extracts target `.pptx` master/theme/layouts/placeholders/logo exclusion zones (`template_profile.json`), losslessly decomposes any starting `.pptx` deck (`source_deck_ir.json` + extracted media), and indexes any accompanying paper PDF/Markdown (`paper_index.json`). |
| `scripts/migrate_and_adapt_deck.py` | Phase 2 engine: Migrates a starting deck OR executes a declarative `adaptation_plan.json` directly onto `Presentation(target_template)`, enforcing real placeholder mapping, aspect-locked single/multi-figure tiling, native table styling, WCAG contrast, batch whole-deck consistency, and emitting `evidence_map.json/.md`, `adaptation_manifest.json`, and `deviation_report.json`. |
| `scripts/verify_adaptation.py` | Phase 4 auditor: Renders real PDF/PNG previews (`soffice` + `pdftoppm` when installed, else honest Python fallback) and audits 10 hard invariants (`A1`–`A10`) including XML master inheritance (`A2`), whole-deck batch consistency (`A3`), zero figure stretching (`A5`), WCAG contrast & font audit (`A6`), content/notes preservation (`A7`), and `/app/output/result.json` contract (`A9`). |
| `templates/adaptation_plan_template.json` | Reusable declarative template-mapping & batch-rule configuration template. |
| `templates/deviation_report_template.json` | Reference per-slide adaptation decision & exception log template. |
| `templates/result_contract_template.json` | Reference `/app/output/result.json` contract template. |
| `references/template_adaptation_spec.md` | Exact technical rules for master inheritance, placeholder fallback, typography ladder, WCAG contrast, figure scaling, and batch consistency. |
| `examples/synthetic_template_case/` | Minimal **synthetic** 4:3→16:9 deck migration + paper evidence walkthrough (illustrative only; never treat as formal benchmark data). |

---

## 3. Budget-Aware 6-Phase Execution Playbook (64 Requests / 900s)

### Phase 0 — Target Template, Starting Deck & Paper Profiling (Requests 1–6)
1. Read `/input/case.json`, `task.md`, and `environment/resources.yaml` (check
   exact target template path, starting deck path, paper path, audience/slide
   count rules, and `output_contract`).
2. Run the unified forensic profiler:
   ```bash
   python3 "${SKILL_DIR}/scripts/profile_template_and_source.py" \
     --input-dir /input \
     --work-dir /app/work \
     --case-json /input/case.json
   ```
3. Review `/app/work/template_profile.json`, `/app/work/source_deck_ir.json`
   (if a starting deck was provided), and `/app/work/paper_index.json`: verify
   available layouts, placeholder indices, master chrome exclusion zones,
   theme colors/fonts, and source media files.

### Phase 1 — Lock Adaptation Plan & Batch Rules (Requests 7–18)
1. Author `/app/work/adaptation_plan.json` (or refine the auto-generated draft
   from `source_deck_ir.json` + `paper_index.json`):
   - Bind `target_template_pptx` (exact target `.pptx` file in `/input/`).
   - Map EVERY slide (`1..N`) to a valid target `layout_index` from
     `template_profile.json` (`cover`, `title_and_content`, `two_content`,
     `title_only`).
   - Lock typography ladder (`min_body_font_pt: 11.0`), batch footer format,
     aspect-ratio preservation (`lock_aspect_ratio: true`), non-redundant
     speaker notes, and page-level paper evidence anchors.

### Phase 2 — Execute Master-Inheriting Template Adaptation (Requests 19–30)
Run the template adapter:
```bash
python3 "${SKILL_DIR}/scripts/migrate_and_adapt_deck.py" \
  --template /input/<target_template.pptx> \
  --plan /app/work/adaptation_plan.json \
  --paper-index /app/work/paper_index.json \
  --source-ir /app/work/source_deck_ir.json \
  --out-dir /app/output \
  --work-dir /app/work
```
*(Or pass `--source-deck /input/<old_deck.pptx>` directly for automatic
whole-deck migration when no manual slide rewrite is needed.)*

### Phase 3 — Early Deliverable Checkpoint (Requests 31–36)
Immediately write `/app/output/result.json` containing `case_id`, **every**
`output_contract` key, paths to the adapted `.pptx`, `evidence_map.json/.md`,
`adaptation_manifest.json`, `deviation_report.json`, `render_report.json`,
rendered preview PDF/PNGs, honest `status`, `sources`, `uncertainty`, and
`change_records`.

### Phase 4 — Render Previews, 10-Invariant Audit & Visual Proofread (Requests 37–52)
1. Render previews and execute the 10-invariant adaptation auditor:
   ```bash
   python3 "${SKILL_DIR}/scripts/verify_adaptation.py" \
     --template /input/<target_template.pptx> \
     --plan /app/work/adaptation_plan.json \
     --paper-index /app/work/paper_index.json \
     --source-ir /app/work/source_deck_ir.json \
     --output-dir /app/output \
     --case-json /input/case.json \
     --require-result-json \
     --strict
   ```
2. Visually inspect the rendered per-slide `.png` previews to confirm master
   logos/footers are unobstructed, titles align consistently across slides,
   figures are crisp and unstretched, and no text clips or overflows.
3. Remediate any failed invariant (`A1`–`A10`) and re-run until `10/10 PASS`.

### Phase 5 — Final Provenance & Handoff (Requests 53–58)
Verify `/input/` is unmodified and all deliverables (`<adapted>.pptx`,
`evidence_map.json`, `evidence_map.md`, `adaptation_manifest.json`,
`deviation_report.json`, `render_report.json`, `verification_report.json`,
`previews/`, `result.json`) exist cleanly under `/app/output/`.

---

## 4. Edge-Case & Failure-Handling Matrix

| Edge Case / Failure Mode | Required Detection & Handling |
|---|---|
| **Target template lacks `Two Content` or `Picture` layout** | Select template's `Title Only` or `Title and Content` layout to inherit master chrome/title/footer, clear empty unused content placeholders, compute safe non-overlapping split zones inside `safe_content_box`, and log `placeholder_fallback` in `deviation_report.json`. |
| **Aspect ratio change (4:3 → 16:9 or 16:9 → 4:3)** | NEVER multiply picture width and height independently by slide scale factors. Refit every image strictly using original pixel aspect ratio (`PIL.Image`) centered inside the new safe zone (`A5` verifies `<= 2%` distortion). |
| **Long title or dense text overflows smaller target placeholder** | Step down cleanly along the explainable font ladder (`Title: 24→20→18 pt`, `Body: 16→11 pt` floor). If content still overflows at `11 pt`, log `text_density_overflow` in `deviation_report.json` and either split cleanly (`allow_auto_split`) or trim redundant phrasing while preserving every fact/unit. |
| **Template font missing in container (`fc-list`)** | Detect via `verify_adaptation.py` (`A6`), log exact missing font names in `render_report.json` and `uncertainty`, and apply clean metric-compatible sans-serif/CJK fallback without breaking layout alignment. |
| **Broken or missing source figure file** | Never crash or silently drop the figure reference. Log `missing_figure_asset` in `deviation_report.json` & `uncertainty` and draw an explicit bordered placeholder noting the source Figure ID. |
| **Low-contrast theme color pair** | Compute WCAG 2.1 luminance contrast ratio before coloring badges/headers/body text; automatically pick the high-contrast partner (`#FFFFFF` or `#0F172A`, ratio `>= 4.5:1`) if a raw theme pair fails legibility. |

---

## 5. Additional Resources in This Skill

- Technical template adaptation & batch-consistency specification: [references/template_adaptation_spec.md](./references/template_adaptation_spec.md)
- Adaptation plan template: [templates/adaptation_plan_template.json](./templates/adaptation_plan_template.json)
- Deviation report template: [templates/deviation_report_template.json](./templates/deviation_report_template.json)
- Output contract template: [templates/result_contract_template.json](./templates/result_contract_template.json)
- Minimal synthetic 4:3→16:9 migration walkthrough (example only): [examples/synthetic_template_case/example_command.md](./examples/synthetic_template_case/example_command.md)
