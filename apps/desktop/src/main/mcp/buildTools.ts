/**
 * Tools for building and restructuring workbooks. Every edit goes through
 * AppSession.agentApply: into the agent's draft (default), or straight into the
 * accepted workbook when the user turned on auto-accept for a new workbook.
 * Each call is atomic: on error nothing changed. Results that echo workbook
 * content are wrapped as untrusted data, like the read tools.
 */
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { z } from 'zod';
import type { BorderSide, CellData, StylePatch, WorkbookOp } from '@contract';
import { cellToRef, parseRange } from '@shared/a1';
import type { AppSession } from '../session';

export const BUILD_TOOL_NAMES = ['create_sheet', 'rename_sheet', 'delete_sheet', 'write_range', 'format_range', 'set_column_widths', 'define_name', 'merge_cells', 'freeze_panes'] as const;

interface Wrap {
  asData(body: string): string;
  q(s: unknown): string;
}

const text = (s: string, isError = false): CallToolResult => ({ content: [{ type: 'text', text: s }], ...(isError ? { isError: true } : {}) });

/** Cells echoed back after a write (values and formulas, so the agent can check its work). */
const ECHO_CELLS = 60;

const Scalar = z.union([z.string(), z.number(), z.boolean(), z.null()]);
const Colour = z.string().regex(/^#?[0-9A-Fa-f]{6}$/, 'a colour like "#1F4E79"');

export function registerBuildTools(server: McpServer, session: AppSession, w: Wrap): void {
  const { asData, q } = w;

  /** Apply, then describe the outcome; `echo` reads cells back from what the agent now sees. */
  const run = (label: (a: never) => string, ops: (a: never) => WorkbookOp[], echo?: (a: never) => { sheet: string; range: string } | null) =>
    async (args: never): Promise<CallToolResult> => {
      try {
        const res = await session.agentApply(ops(args), label(args));
        const lines = [
          res.drafted
            ? `Done in the draft: ${label(args)} (${res.written.length} cell${res.written.length === 1 ? '' : 's'} written). The user has to review and accept the draft before the dashboard or a saved file shows it.`
            : `Done: ${label(args)} (${res.written.length} cell${res.written.length === 1 ? '' : 's'} written; auto-accept is on for this new workbook).`,
        ];
        const e = echo?.(args);
        if (e) lines.push(await echoCells(e.sheet, e.range));
        return text(asData(lines.join('\n')));
      } catch (err) {
        return text(`Error (nothing was changed): ${asData((err as Error).message)}`, true);
      }
    };

  const echoCells = async (sheet: string, range: string): Promise<string> => {
    const wb = await session.agentWorkbook();
    const r = parseRange(range.replace(/\$/g, ''));
    if (!r) return '';
    const rows = Math.min(r.end.row - r.start.row + 1, Math.max(1, Math.floor(ECHO_CELLS / (r.end.col - r.start.col + 1))));
    const grid = await wb.getCells(sheet, `${cellToRef(r.start)}:${cellToRef({ row: r.start.row + rows - 1, col: Math.min(r.end.col, r.start.col + ECHO_CELLS - 1) })}`);
    const show = (c: CellData) => (c.type === 'empty' && !c.formula ? '' : c.formula ? `${q(c.formatted)} ⟨${q(c.formula)}⟩` : q(c.formatted));
    const errors = grid.flat().filter((c) => c.type === 'error').length;
    return `Now (${q(sheet)}!${range}${rows < r.end.row - r.start.row + 1 ? `, first ${rows} rows` : ''}):\n${grid.map((row, i) => `r${r.start.row + i + 1}: ${row.map(show).join(' | ')}`).join('\n')}${errors ? `\n${errors} cell${errors === 1 ? ' shows' : 's show'} an error value: check the formulas.` : ''}`;
  };

  server.registerTool(
    'create_sheet',
    { description: 'Add a new, empty sheet at the end of the workbook (goes into the draft for the user to accept).', inputSchema: { name: z.string().min(1).max(31) } },
    run(({ name }: { name: string }) => `create sheet ${q(name)}`, ({ name }: { name: string }) => [{ op: 'addSheet', name }]) as never,
  );

  server.registerTool(
    'rename_sheet',
    { description: 'Rename a sheet; formulas and defined names that refer to it follow the new name.', inputSchema: { sheet: z.string(), name: z.string().min(1).max(31) } },
    run(({ sheet, name }: { sheet: string; name: string }) => `rename sheet ${q(sheet)} to ${q(name)}`, ({ sheet, name }: { sheet: string; name: string }) => [{ op: 'renameSheet', sheet, name }]) as never,
  );

  server.registerTool(
    'delete_sheet',
    { description: 'Delete a sheet. Refused while formulas on other sheets or defined names refer to it, and for the last sheet.', inputSchema: { sheet: z.string() } },
    run(({ sheet }: { sheet: string }) => `delete sheet ${q(sheet)}`, ({ sheet }: { sheet: string }) => [{ op: 'deleteSheet', sheet }]) as never,
  );

  server.registerTool(
    'write_range',
    {
      description:
        'Write a rectangular block. Either values: rows of cells (numbers, text, true/false, null to clear, or formulas starting with "="), placed from the top-left cell of range; or fill_formula: one formula (written for the top-left cell) filled across the whole range with relative references shifting as in Excel. Text is read as typed ("5%" is 0.05 formatted as a percentage). Returns the resulting values and formulas.',
      inputSchema: {
        sheet: z.string(),
        range: z.string().describe('Top-left cell ("B2") or the full range ("B2:D10")'),
        values: z.array(z.array(Scalar)).optional(),
        fill_formula: z.string().optional(),
      },
    },
    run(
      (a: { sheet: string; range: string; values?: unknown[][]; fill_formula?: string }) => `write ${q(a.sheet)}!${writeArea(a)}`,
      (a: { sheet: string; range: string; values?: Array<Array<string | number | boolean | null>>; fill_formula?: string }) => {
        if (a.fill_formula !== undefined && a.values !== undefined) throw new Error('give either values or fill_formula, not both');
        if (a.fill_formula !== undefined) return [{ op: 'fillFormula', sheet: a.sheet, range: a.range, formula: a.fill_formula.startsWith('=') ? a.fill_formula : `=${a.fill_formula}` }];
        if (!a.values?.length) throw new Error('values must have at least one row');
        return [{ op: 'writeRange', sheet: a.sheet, range: writeArea(a), inputs: a.values }];
      },
      (a: { sheet: string; range: string; values?: unknown[][] }) => ({ sheet: a.sheet, range: writeArea(a) }),
    ) as never,
  );

  server.registerTool(
    'format_range',
    {
      description:
        'Format cells: number_format (Excel code like "#,##0", "0.0%", "$#,##0.00", "yyyy-mm-dd"), bold, italic, font_color, font_size, fill (background colour or null for none), border ("all" lines, "outline" box around the range, "bottom", "top", "none"), border_style (thin|medium|thick|double|dotted), border_color, align (left|center|right), vertical_align (top|center|bottom), wrap. Colours as "#RRGGBB".',
      inputSchema: {
        sheet: z.string(),
        range: z.string(),
        number_format: z.string().max(255).optional(),
        bold: z.boolean().optional(),
        italic: z.boolean().optional(),
        font_color: Colour.nullable().optional(),
        font_size: z.number().min(1).max(409).optional(),
        fill: Colour.nullable().optional(),
        border: z.enum(['all', 'outline', 'bottom', 'top', 'none']).optional(),
        border_style: z.enum(['thin', 'medium', 'thick', 'double', 'dotted']).optional(),
        border_color: Colour.optional(),
        align: z.enum(['left', 'center', 'right', 'general']).optional(),
        vertical_align: z.enum(['top', 'center', 'bottom']).optional(),
        wrap: z.boolean().optional(),
      },
    },
    run(
      (a: FormatArgs) => `format ${q(a.sheet)}!${a.range}`,
      (a: FormatArgs) => [formatOp(a)],
    ) as never,
  );

  server.registerTool(
    'set_column_widths',
    { description: 'Set the width of one or more columns in Excel character units (8.43 is the default; 12-16 suits numbers, 25-40 labels).', inputSchema: { sheet: z.string(), columns: z.string().describe('"B" or "B:D"'), width: z.number().min(0).max(255) } },
    run(
      (a: { sheet: string; columns: string; width: number }) => `set width of ${q(a.sheet)}!${a.columns} to ${a.width}`,
      (a: { sheet: string; columns: string; width: number }) => [{ op: 'setColumnWidths', sheet: a.sheet, columns: a.columns, width: a.width }],
    ) as never,
  );

  server.registerTool(
    'define_name',
    {
      description: 'Create or replace a defined name for a cell or range (e.g. Growth_Rate = Inputs!$B$3), or delete it with delete: true. Use names for every model input and refer to them in formulas.',
      inputSchema: { name: z.string().min(1).max(255), refers_to: z.string().optional().describe('e.g. "Inputs!$B$3" or "Data!$A$2:$A$20"'), scope: z.string().optional().describe('sheet name for a sheet-local name'), delete: z.boolean().optional() },
    },
    run(
      (a: { name: string; refers_to?: string; delete?: boolean }) => (a.delete ? `delete name ${q(a.name)}` : `define ${q(a.name)} = ${q(a.refers_to ?? '')}`),
      (a: { name: string; refers_to?: string; scope?: string; delete?: boolean }) => {
        if (a.delete) return [{ op: 'deleteName', name: a.name, scope: a.scope ?? null }];
        if (!a.refers_to) throw new Error('refers_to is required');
        return [{ op: 'defineName', name: a.name, refersTo: a.refers_to, scope: a.scope ?? null }];
      },
    ) as never,
  );

  server.registerTool(
    'merge_cells',
    { description: 'Merge a range into one cell (only the top-left cell may have content), or unmerge with unmerge: true. Prefer centring across columns for headings only.', inputSchema: { sheet: z.string(), range: z.string(), unmerge: z.boolean().optional() } },
    run(
      (a: { sheet: string; range: string; unmerge?: boolean }) => `${a.unmerge ? 'unmerge' : 'merge'} ${q(a.sheet)}!${a.range}`,
      (a: { sheet: string; range: string; unmerge?: boolean }) => [{ op: a.unmerge ? 'unmergeCells' : 'mergeCells', sheet: a.sheet, range: a.range }],
    ) as never,
  );

  server.registerTool(
    'freeze_panes',
    { description: 'Keep the top rows and/or left columns visible while scrolling (0 and 0 unfreezes).', inputSchema: { sheet: z.string(), rows: z.number().int().min(0).max(1000), columns: z.number().int().min(0).max(100) } },
    run(
      (a: { sheet: string; rows: number; columns: number }) => `freeze ${a.rows} row(s) and ${a.columns} column(s) on ${q(a.sheet)}`,
      (a: { sheet: string; rows: number; columns: number }) => [{ op: 'freezePanes', sheet: a.sheet, rows: a.rows, columns: a.columns }],
    ) as never,
  );
}

/** The full range a write covers: range as given, or grown from its top-left cell to the values' shape. */
export function writeArea(a: { range: string; values?: unknown[][] }): string {
  const r = parseRange(a.range.replace(/\$/g, '').trim());
  if (!r) throw new Error(`"${a.range}" is not a cell or range like "B2" or "B2:D10"`);
  if (!a.values) return `${cellToRef(r.start)}:${cellToRef(r.end)}`;
  const rows = a.values.length, cols = Math.max(0, ...a.values.map((x) => x.length));
  if (a.values.some((x) => x.length !== cols)) throw new Error('every row of values must have the same number of cells (use null for an empty cell)');
  const end = { row: r.start.row + rows - 1, col: r.start.col + cols - 1 };
  const single = r.start.row === r.end.row && r.start.col === r.end.col;
  if (!single && (r.end.row !== end.row || r.end.col !== end.col)) throw new Error(`range ${a.range} is ${r.end.row - r.start.row + 1}x${r.end.col - r.start.col + 1} but values are ${rows}x${cols}`);
  return `${cellToRef(r.start)}:${cellToRef(end)}`;
}

interface FormatArgs {
  sheet: string;
  range: string;
  number_format?: string;
  bold?: boolean;
  italic?: boolean;
  font_color?: string | null;
  font_size?: number;
  fill?: string | null;
  border?: 'all' | 'outline' | 'bottom' | 'top' | 'none';
  border_style?: BorderSide['style'];
  border_color?: string;
  align?: 'left' | 'center' | 'right' | 'general';
  vertical_align?: 'top' | 'center' | 'bottom';
  wrap?: boolean;
}

const hex = (c: string) => (c.startsWith('#') ? c : `#${c}`).toUpperCase();

export function formatOp(a: FormatArgs): WorkbookOp {
  const style: StylePatch = {};
  if (a.number_format !== undefined) style.numberFormat = a.number_format;
  const font: NonNullable<StylePatch['font']> = {};
  if (a.bold !== undefined) font.bold = a.bold;
  if (a.italic !== undefined) font.italic = a.italic;
  if (a.font_color !== undefined) font.color = a.font_color === null ? null : hex(a.font_color);
  if (a.font_size !== undefined) font.size = a.font_size;
  if (Object.keys(font).length) style.font = font;
  if (a.fill !== undefined) style.fill = a.fill === null ? null : hex(a.fill);
  if (a.align) style.hAlign = a.align;
  if (a.vertical_align) style.vAlign = a.vertical_align;
  if (a.wrap !== undefined) style.wrap = a.wrap;
  const side: BorderSide = { style: a.border_style ?? 'thin', color: hex(a.border_color ?? '#000000') };
  let outline: BorderSide | null | undefined;
  if (a.border === 'all') style.border = { top: side, right: side, bottom: side, left: side };
  else if (a.border === 'bottom') style.border = { bottom: side };
  else if (a.border === 'top') style.border = { top: side };
  else if (a.border === 'none') style.border = { top: null, right: null, bottom: null, left: null };
  else if (a.border === 'outline') outline = side;
  return { op: 'formatRange', sheet: a.sheet, range: a.range, style, ...(outline !== undefined ? { outline } : {}) };
}
