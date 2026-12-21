---
name: reconcile-holdings
description: Reconcile two versions of a holdings sheet (two sheets, or two blocks in one sheet such as "prior" vs "current", or fund admin vs internal book) and show breaks. Use when the user asks to compare holdings, find breaks or reconcile positions.
---

# Reconcile two holdings sheets

Use only the workbook tools. You cannot open a second file: both versions must be inside the open workbook (two sheets or two ranges). If they are not, say so and stop.

## 1. Identify the two sides
- `inspect_workbook`; name the two ranges explicitly (e.g. `Admin!A1:F120` vs `Book!A1:G118`). Ask the user if more than two candidates exist.
- `read_range` each header row; map columns between sides: identifier (ISIN/CUSIP/ticker, else name), quantity, price, market value, currency.

## 2. Compare
- Read both sides in narrow column slices (identifier + one measure at a time) to stay within read limits; page through long tables by row blocks.
- Match on identifier, normalising case and surrounding spaces. Never match on row position.
- Classify each identifier: matched, quantity break, price break, value break, only in A, only in B.
- Tolerances: quantity exact; price and value relative 1e-6 unless the user gives one. State the tolerance you used.
- Count totals per class and the net value difference. Check that side totals tie to any total cells in the workbook (`trace` them).

## 3. Show it
- If the workbook already has a reconciliation/difference column or sheet, bind a `table` and KPIs to it.
- Otherwise do not invent a results table in text. Bind side-by-side `table`s of the two source ranges, KPIs for each side's total cell, and write a short `text` note (tone `note`) listing at most 10 largest breaks by identifier with their cell addresses. Offer to write difference formulas with `set_cell` only if the user asks.

## 4. Report
Breaks by class with counts, the largest breaks with addresses on both sides, identifiers you could not match, and any rows you skipped because of read limits.
