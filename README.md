# Academic PPT Template & Layout Adapter Skill (`academic-ppt-template-adapter`)

A reusable Agentic Science Skill for **migrating and adapting academic presentations (`.pptx`) or research paper materials onto an organizer-provided master/layout `.pptx` template**—with byte-verifiable Slide Master & Theme inheritance, aspect-ratio-locked single/multi-figure reflow (e.g., 4:3 ↔ 16:9), explainable typography ladders (`>= 11 pt` floor), WCAG 2.1 contrast enforcement, whole-deck batch consistency across all slides `1..N`, intact speaker notes & page-level paper evidence maps, rendered PDF/PNG previews, and an independent 10-invariant audit (`A1`–`A10`).

## Key Capabilities

- **Deep Target-Template & Starting-Deck Profiler (`scripts/profile_template_and_source.py`)**: Extracts target `.pptx` `slideMaster` XML & `theme1.xml` fonts/colors, WCAG contrast ratios, all `slide_layouts` & placeholder geometry, master logo/chrome exclusion zones, safe content boxes, lossless starting-deck IR + extracted media (`source_deck_ir.json`), and paper figure/table anchors (`paper_index.json`).
- **Master-Inheriting Migration & Batch-Consistency Engine (`scripts/migrate_and_adapt_deck.py`)**: Instantiates `Presentation(target_template)` directly (preserving Slide Master, Theme, and branding chrome), cleanly supports both direct whole-deck migration (`--source-deck` / `--source-ir`) and plan-driven adaptation (`--plan`), enforces uniform title alignment, footers, slide numbering, aspect-ratio-locked single & multi-figure tiling, and emits `evidence_map.json/.md`, `adaptation_manifest.json`, and `deviation_report.json`.
- **Preview Renderer & Independent 10-Invariant Auditor (`scripts/verify_adaptation.py`)**: Renders real PDF & per-slide PNG previews (`soffice` + `pdftoppm` when installed, else transparent Python OOXML fallback recorded in `render_report.json`) and audits `A1`–`A10` directly against on-disk `.pptx`, template `.pptx`, evidence map, previews, and `/app/output/result.json`.

## Directory Structure

```text
.
├── SKILL.md                               # Main Skill specification & 6-phase playbook
├── SUBMISSION.md                          # Submission overview (好任务 / 好作品 / 好效果)
├── README.md                              # Project documentation
├── GITHUB_URL.txt                         # Public GitHub repository URL
├── scripts/
│   ├── profile_template_and_source.py     # Phase 0 target template, starting deck & paper profiler
│   ├── migrate_and_adapt_deck.py          # Phase 2 master-inheriting migration & batch adapter
│   ├── verify_adaptation.py               # Phase 4 preview renderer & 10-invariant auditor (A1-A10)
│   └── run_self_test.py                   # Offline synthetic 5-suite self-test runner
├── templates/
│   ├── adaptation_plan_template.json      # Declarative slide-to-template mapping template
│   ├── deviation_report_template.json     # Per-slide deviation & fallback log template
│   └── result_contract_template.json      # /app/output/result.json contract template
├── references/
│   └── template_adaptation_spec.md        # Master inheritance, font ladder, WCAG & figure rules
└── examples/
    └── synthetic_template_case/           # Minimal synthetic 4:3->16:9 adaptation walkthrough
```

## Quick Offline Self-Test

```bash
python3 -B scripts/run_self_test.py
```

Requires Python 3.10+ with `python-pptx`, `pillow`, `matplotlib`, `numpy`, and optionally LibreOffice (`soffice`) + `pdftoppm`.
