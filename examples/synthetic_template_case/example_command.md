# Synthetic PPT Template Adaptation Walkthrough (Illustrative Example Only)

> **Disclaimer**: `synthetic_paper.md` and `adaptation_plan_example.json` are **minimal synthetic examples** for offline verification and usage demonstration only—not official evaluation data.

## 1. Profile Target Template, Starting Deck & Paper

```bash
python3 ../../scripts/profile_template_and_source.py \
  --input-dir /input \
  --work-dir /tmp/tpl_demo_work
```

## 2. Migrate / Adapt Deck Directly onto Target Master Template

```bash
python3 ../../scripts/migrate_and_adapt_deck.py \
  --template /input/target_template.pptx \
  --plan adaptation_plan_example.json \
  --paper-index /tmp/tpl_demo_work/paper_index.json \
  --out-dir /tmp/tpl_demo_out \
  --work-dir /tmp/tpl_demo_work
```

*(For direct whole-deck migration from an old `.pptx` without a manual plan, pass `--source-deck /input/old_deck.pptx` instead of `--plan`.)*

## 3. Render Previews & Run 10-Invariant Audit (`A1`–`A10`)

```bash
python3 ../../scripts/verify_adaptation.py \
  --template /input/target_template.pptx \
  --plan adaptation_plan_example.json \
  --paper-index /tmp/tpl_demo_work/paper_index.json \
  --output-dir /tmp/tpl_demo_out \
  --strict
```
