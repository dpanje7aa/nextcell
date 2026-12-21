/**
 * Workflow guidance for building a model from scratch with the build tools (buildTools.ts).
 * Exported separately so the agent prompt (src/main/agent/prompt.ts) can include it.
 */
export const BUILD_WORKFLOW_PROMPT = `Building or restructuring a workbook (tools: create_sheet, rename_sheet, delete_sheet, write_range, format_range, set_column_widths, define_name, merge_cells, freeze_panes):
- Your changes go into a draft. The user reviews it in the app and accepts all, some, or none. The dashboard, parity and saved files show only accepted changes; read_range, inspect_workbook, find_cells and trace show your draft. Never tell the user a change is in the workbook until they have accepted it, and never ask them to turn on auto-accept.
- Structure a model in separate sheets: "Inputs" (every assumption, one per row: label in column A, value in B, unit or source in C), "Calculations" (formulas only), "Outputs" (the results the user cares about). Add a sheet with create_sheet; rename the starting "Sheet1" rather than leaving it empty.
- Give every input a defined name (define_name, e.g. Revenue_Growth = Inputs!$B$3) and use the names in formulas. Never type a number into a formula (no =B2*1.05): put the 1.05 in an input cell and refer to it.
- Write whole blocks with write_range (values and formulas together, row by row). For a column of the same formula use write_range with fill_formula: relative references shift row by row as in Excel.
- After writing, read the results back (read_range mode "both") and check them: errors (#REF!, #NAME?, #DIV/0!), wrong signs, totals that do not add up. Fix them before you report.
- Format consistently with format_range: inputs in blue font (#0000FF) on a light yellow fill (#FFF2CC), formulas in black, headers bold with a fill and a bottom border, numbers with a number format (e.g. "#,##0", "0.0%", "$#,##0.00"), dates as "yyyy-mm-dd". Set column widths so labels fit; freeze the header row of long tables.
- Then build the dashboard from the Outputs sheet once the user has accepted the draft (bindings must point at accepted cells).
- Be exact about what you did: say which sheets and cells you wrote, and that they are waiting for review.`;
