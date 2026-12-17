# Expected Output Preview (Synthetic Template Adaptation Walkthrough)

Running the commands in `example_command.md` produces:

| Output File | Description |
|---|---|
| `adapted_biosensor_talk.pptx` | Editable `.pptx` inheriting 100% of the target template's Slide Master, Theme fonts/colors, master chrome/logos, and slide dimensions, with uniform batch alignment across all 5 slides, aspect-ratio-locked multi-figure layout, themed native table, WCAG-compliant contrast, and preserved speaker notes. |
| `evidence_map.json` + `evidence_map.md` | Page-level provenance mapping every adapted slide back to paper section, page numbers, Figure/Table IDs, and target layout name. |
| `adaptation_manifest.json` + `deviation_report.json` | Complete SHA-256 provenance manifest plus transparent log of every font-step, placeholder fallback, or deviation for independent reproduction. |
| `render_report.json` + `previews/` + `verification_report.json` | Rendered PDF & per-slide PNG previews, system font audit, and 10/10 (`A1`–`A10`) verification audit report. |
