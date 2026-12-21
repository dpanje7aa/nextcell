---
name: risk-dashboard
description: Build a portfolio risk and exposure dashboard (gross/net exposure, concentration, sector/region/currency splits, top positions, P&L drivers) from a holdings workbook. Use when the user asks for a risk view, exposure breakdown or concentration check.
---

# Portfolio risk and exposure dashboard

Use only the workbook tools. Every number on the dashboard must be bound to a cell or range; never type a figure into text.

## 1. Find the holdings table
- `inspect_workbook`, then `find_cells` for: "market value", "MV", "notional", "weight", "quantity", "price", "sector", "country", "region", "currency", "beta", "delta".
- `read_range` the header row plus 5 rows to confirm columns. Note the row count with the used range.
- Identify: position name/ticker, market value (or quantity × price), side (long/short or sign of MV), and any classification columns.

## 2. Check what the workbook already computes
Prefer existing totals and splits (look for SUM/SUMIF/SUMPRODUCT outputs near the table or on a summary sheet, use `trace` on candidates). Only bind to what exists. If a measure the PM needs is missing (for example net exposure or top-10 weight), say so in the report and propose the formula; do not call `set_cell` unless the user asks.

## 3. Layout (12-column grid)
1. `section` "Exposure".
2. KPI tiles (one cell each): Gross exposure, Net exposure, Long, Short, Number of positions, Largest position weight. Use `format: percent` for weights, `currency` for money. Use `compareTo` only for a real comparison already in the workbook (prior period, limit).
3. `chart` bar, horizontal: exposure by sector (or region); bind labels and values side by side with an array binding.
4. `chart` pie only for a long-only composition with ≤ 8 slices; otherwise bar.
5. `table` of the top positions range (sorted as in the workbook; do not re-sort in text).
6. `section` "Concentration and limits" with KPIs for limit cells if the workbook has them (e.g. max single-name weight vs limit). Set `goodWhen: down` for risk measures.
7. `parityBadge`.

## 4. Report
List: which sheet/range is the holdings source, the measures bound, measures missing from the workbook, any short positions treated with sign conventions you inferred, and parity gaps affecting these numbers.
