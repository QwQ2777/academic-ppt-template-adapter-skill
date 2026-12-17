# Academic PPT Template Inheritance, Layout Reflow & Batch Consistency Specification

This reference specifies the engineering rules enforced by
`academic-ppt-template-adapter` (`ppt-710fbc72`).

---

## 1. True Slide Master & Theme Inheritance Verification

A valid template adaptation MUST inherit the organizer's actual `.pptx` master
rather than mimicking its colors on a blank presentation:

1. **Master Preservation**: Instantiate `Presentation(target_template.pptx)`,
   delete template example slides via XML `sldIdLst` + `drop_rel`, and never
   overwrite `ppt/slideMasters/slideMaster1.xml` or `ppt/theme/theme1.xml`.
2. **Real Layout & Placeholder Binding**:
   - Cover slide → target `Title Slide` (`layout_index` with `CENTER_TITLE`/`TITLE` + `SUBTITLE`).
   - Bullet slides → target `Title and Content` (writing into real `TITLE` and `BODY`/`OBJECT` placeholders).
   - Figure+Text / Multi-Figure / Table slides → target `Two Content` or `Title Only` (inheriting title, master logos, theme colors, and footers while positioning visual panels cleanly inside the layout's computed `safe_content_box`).
3. **Master Chrome Exclusion Zones**:
   - `profile_template_and_source.py` extracts static shapes on `slideMaster` and each `slideLayout` (e.g., university logo in top-right or bottom-left, vertical accent strip) as `exclusion_zones` so content boxes never collide with template branding!

---

## 2. Explainable Font-Size Ladder & WCAG 2.1 Contrast Rules

1. **Typography Ladder** (never shrink body text below `11 pt` to hide overflow):
   - Cover Title: `28 pt` (≤ 55 chars) → `24 pt` (≤ 85 chars) → `21 pt` (> 85 chars).
   - Content Title: inherited template title size (or `22 pt` ≤ 55 chars → `19 pt` ≤ 80 chars → `17 pt` > 80 chars).
   - Body Bullets: step cleanly `16 → 15 → 14 → 13 → 12 → 11.5 → 11.0 pt` strictly bounded inside placeholder height/width.
   - Native Tables: `12 pt` (≤ 5 rows × 5 cols) → `11 pt` → `10.5 pt`.
   - Captions & Footers: `9.5–10 pt` muted ink.
2. **WCAG 2.1 Contrast Ratio**:
   - Relative luminance $L = 0.2126 R + 0.7152 G + 0.0722 B$ (linearized sRGB).
   - Contrast ratio $CR = (L_{\max} + 0.05) / (L_{\min} + 0.05)$.
   - Body text on slide/card background: $CR \ge 4.5$.
   - Header banners / badges / table header cells: $CR \ge 4.5$ (auto-selecting `#FFFFFF` or `#0F172A` foreground against the template's `accent1`/`dk1` fill).

---

## 3. Aspect-Ratio-Locked Figure & Multi-Figure Adaptation

- **Single figure**: Measure native pixel size $(w_p, h_p)$ via Pillow; fit inside safe zone $(W, H)$ with scale $s = \min(W / w_p, H / h_p)$ so placed ratio equals native ratio within `<= 2%` tolerance (verified by `A5`).
- **Multi-figure side-by-side (`2` or `3` panels)**: Divide available width evenly with `0.24 in` inter-panel gutter, align top/bottom captions on a single horizontal baseline, and aspect-fit each figure independently inside its slot.

---

## 4. Whole-Deck Batch Consistency Rules

Every content slide `2..N` must satisfy uniform deck-wide invariants (verified by `A3`):
1. Identical slide width & height matching the target template.
2. Consistent title horizontal (`left`) and vertical (`top`) baseline across content slides (`std / max-min <= 0.15 in`).
3. Uniform theme palette (derived from `theme1.xml` `dk1`, `accent1`, `accent2`) and uniform font family hierarchy (Latin + CJK pair).
4. Consistent provenance footer & slide numbering across the entire deck—never leaving slides 4..N unadapted!
