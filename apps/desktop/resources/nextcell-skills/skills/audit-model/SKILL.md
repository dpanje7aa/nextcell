---
name: audit-model
description: Audit a spreadsheet model for hard-coded numbers inside formulas, formulas that break the pattern across a row or column, broken or external references, and recalculation parity gaps. Use when the user asks to audit, review or sanity-check a model.
---

# Audit a model

Use only the workbook tools. Report findings with exact cell addresses; do not change cells unless the user asks.

## 1. Scope
`inspect_workbook`, `get_parity_report`, `get_vba_inventory`. Work sheet by sheet, calculations and outputs first; skip pure input sheets except for step 4.

## 2. Hard-coded numbers in formulas
`read_range` with `mode: formulas` over calculation blocks (narrow ranges). Flag formulas containing numeric literals other than 0, 1, -1, 100, 12, 365, 1000 used as unit conversions, e.g. `=B5*1.08` or `=C10+250000`. Each finding: address, formula, the literal, and the input cell it should probably reference.

## 3. Inconsistent formulas across a row or column
In a time-series row, each cell's formula should be the same pattern shifted by one column. Compare neighbours in relative (R1C1-like) terms: flag a cell whose references differ in shape from both neighbours, a constant in the middle of a formula row, or a formula row that switches to a different range partway. Use `trace` on a suspect cell to confirm its precedents.

## 4. Broken and external references
`find_cells` for `#REF!`, `#NAME?`, `#VALUE!`, `#DIV/0!`, `#N/A`, `[` (external workbook links) and `INDIRECT`/`OFFSET` (fragile, volatile). Parity statuses `external-link`, `unsupported-fn` and `volatile` from the parity report belong here too.

## 5. Parity gaps
From `get_parity_report`: mismatches (saved value vs recomputed) with their root cause where given, unsupported functions, sheets not evaluated. Separate genuine model problems from app limitations; say which is which.

## 6. Output
- A `section` "Model audit" and a `text` component (tone `warning` if anything is material) with findings grouped by the four categories, at most 6 per group, each with the address.
- KPIs bound to the model's key outputs that depend on flagged cells, so the user can watch them.
- In the report: counts per category, the 5 findings most likely to change a key output, and what you did not check because of read limits. Never describe the model as verified or correct.
