/**
 * Live conditional formatting. Rules decided by a formula (expression, cell value, text,
 * blanks, errors, dates) are evaluated by the calculation engine: each (rule, cell) pair is
 * a formula in a hidden scratch sheet that the host installs once, so every recalculation
 * after an edit updates them with the workbook. Rules decided by the whole range (top/bottom,
 * average, duplicates, colour scales, data bars, icon sets) are computed here from the
 * engine's current values, cached per recalculation.
 */
import type { ConditionalCellFormat, FormattingIssue } from '../contract.js';
import type { EngineValue } from '../engine/engine.js';
import { formatArea, formatCell, type Area } from '../refs.js';
import type { CfRuleDef, Cfvo, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule, StatRule } from '../xlsx/cf.js';

export interface CfHost {
  /** Current value of a loaded sheet's cell. */
  value(sheet: number, row: number, col: number): EngineValue;
  /** Last populated row and column of a sheet (merges included); 0 when empty. */
  extent(sheet: number): { maxRow: number; maxCol: number };
  /**
   * Install formulas (text without "=", written for `anchor`; relative references are shifted to
   * each target cell) for the given cells. Returns a reader per cell index, or a reason it cannot.
   */
  install(sheet: number, anchor: { row: number; col: number }, template: string, cells: Array<[number, number]>): { read(i: number): EngineValue } | { error: string };
  /** Increases on every recalculation. */
  epoch(): number;
}

/** Maximum number of (rule, cell) formulas installed per workbook. */
export const CF_MAX_FORMULA_CELLS = 250_000;

interface InstalledFormula {
  rule: FormulaRule;
  /** Clipped areas and the index of each area's first cell in the installed list. */
  areas: Array<{ a: Area; base: number }>;
  read(i: number): EngineValue;
}

interface CfvoSlot {
  read(): EngineValue;
}

interface SheetRules {
  sheet: number;
  name: string;
  /** All usable rules by priority (lowest number first). */
  rules: CfRuleDef[];
  formulas: Map<number, InstalledFormula>;
  cfvoSlots: Map<string, CfvoSlot>;
  skipped: Set<number>;
}

const isTrue = (v: EngineValue) => (v.type === 'boolean' ? v.value === true : v.type === 'number' ? v.value !== 0 : false);

function inAreas(areas: Area[], r: number, c: number): boolean {
  for (const a of areas) if (r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2) return true;
  return false;
}

function clip(a: Area, maxRow: number, maxCol: number): Area | null {
  const r2 = Math.min(a.r2, maxRow), c2 = Math.min(a.c2, maxCol);
  return r2 < a.r1 || c2 < a.c1 ? null : { r1: a.r1, c1: a.c1, r2, c2 };
}

/** Excel PERCENTILE.INC over sorted values. */
function percentileInc(sorted: number[], p: number): number {
  if (!sorted.length) return NaN;
  const k = Math.max(0, Math.min(1, p)) * (sorted.length - 1);
  const lo = Math.floor(k), hi = Math.ceil(k);
  return sorted[lo]! + (sorted[hi]! - sorted[lo]!) * (k - lo);
}

const hexToRgb = (h: string) => [parseInt(h.slice(1, 3), 16), parseInt(h.slice(3, 5), 16), parseInt(h.slice(5, 7), 16)] as const;
const rgbToHex = (r: number, g: number, b: number) => '#' + [r, g, b].map((x) => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, '0').toUpperCase()).join('');
function lerpColor(a: string, b: string, t: number): string {
  const x = hexToRgb(a), y = hexToRgb(b);
  return rgbToHex(x[0] + (y[0] - x[0]) * t, x[1] + (y[1] - x[1]) * t, x[2] + (y[2] - x[2]) * t);
}

interface RangeStats {
  /** Numeric values of the rule's range, sorted ascending. */
  nums: number[];
  /** Value key → count, for duplicates (text compared case-insensitively). */
  counts?: Map<string, number>;
}

function valueKey(v: EngineValue): string | null {
  switch (v.type) {
    case 'number': return `n:${v.value}`;
    case 'string': return v.value === '' ? null : `s:${String(v.value).toLowerCase()}`;
    case 'boolean': return `b:${v.value}`;
    default: return null;
  }
}

export class ConditionalFormats {
  private sheets = new Map<number, SheetRules>();
  private stats = new Map<string, { epoch: number; s: RangeStats }>();
  private installedCells = 0;
  readonly issues: FormattingIssue[] = [];

  /** `dxfHasFill(id)`: whether that differential style sets a fill (a colour scale yields to a higher-priority one). */
  constructor(private host: CfHost, private dxfHasFill: (id: number) => boolean = () => true) {}

  /** Register a sheet's rules and install their formulas (call once per sheet, before evaluating). */
  addSheet(sheet: number, name: string, rules: CfRuleDef[]): void {
    const usable: CfRuleDef[] = [];
    const sr: SheetRules = { sheet, name, rules: usable, formulas: new Map(), cfvoSlots: new Map(), skipped: new Set() };
    const ext = this.host.extent(sheet);
    const issue = (r: CfRuleDef, reason: string) => this.issues.push({ sheet: name, range: r.sqrefText, what: `conditional format: ${r.type || 'unknown'}`, reason });
    for (const r of [...rules].sort((a, b) => a.priority - b.priority || a.index - b.index)) {
      if (r.kind === 'unsupported') {
        issue(r, r.reason);
        continue;
      }
      if (r.kind === 'formula') {
        const areas: Array<{ a: Area; base: number }> = [];
        const cells: Array<[number, number]> = [];
        for (const a0 of r.sqref) {
          const a = clip(a0, ext.maxRow, ext.maxCol);
          if (!a) continue;
          areas.push({ a, base: cells.length });
          for (let row = a.r1; row <= a.r2; row++) for (let col = a.c1; col <= a.c2; col++) cells.push([row, col]);
        }
        if (!cells.length) continue;
        if (this.installedCells + cells.length > CF_MAX_FORMULA_CELLS) {
          issue(r, `not evaluated: ${cells.length.toLocaleString('en-US')} cells would exceed NextCell's limit of ${CF_MAX_FORMULA_CELLS.toLocaleString('en-US')} conditional-format formula cells per workbook`);
          continue;
        }
        const first = r.sqref[0]!;
        const res = this.host.install(sheet, { row: first.r1, col: first.c1 }, r.template.replace(/\{cell\}/g, formatCell(first.r1, first.c1)), cells);
        if ('error' in res) {
          issue(r, `skipped: ${res.error}`);
          continue;
        }
        this.installedCells += cells.length;
        sr.formulas.set(r.index, { rule: r, areas, read: res.read });
      }
      if (r.kind === 'colorScale' || r.kind === 'dataBar' || r.kind === 'iconSet') {
        let bad: string | null = null;
        r.cfvos.forEach((v, i) => {
          if (bad || !(v.type === 'num' || v.type === 'percent' || v.type === 'percentile' || v.type === 'formula')) return;
          const text = (v.val ?? '').trim();
          if (text !== '' && Number.isFinite(Number(text))) return;
          if (text === '') {
            bad = `threshold ${i + 1} has no value`;
            return;
          }
          const first = r.sqref[0]!;
          const res = this.host.install(sheet, { row: first.r1, col: first.c1 }, text.replace(/^=/, ''), [[first.r1, first.c1]]);
          if ('error' in res) bad = `threshold formula "${text}": ${res.error}`;
          else sr.cfvoSlots.set(`${r.index}:${i}`, { read: () => res.read(0) });
        });
        if (bad) {
          issue(r, `skipped: ${bad}`);
          continue;
        }
        if (r.kind === 'dataBar' && r.extNotes.length) issue(r, `approximated: ${r.extNotes.join('; ')}`);
      }
      usable.push(r);
    }
    this.sheets.set(sheet, sr);
  }

  /** Rules whose formula gave an error for every cell (e.g. #NAME?): reported once, after the first evaluation. */
  checkErrors(): void {
    for (const sr of this.sheets.values()) {
      for (const f of sr.formulas.values()) {
        const n = f.areas.reduce((k, x) => k + (x.a.r2 - x.a.r1 + 1) * (x.a.c2 - x.a.c1 + 1), 0);
        let firstErr: string | null = null;
        let allErr = n > 0;
        for (let i = 0; i < n; i++) {
          const v = f.read(i);
          if (v.type !== 'error') {
            allErr = false;
            break;
          }
          firstErr ??= String(v.value);
        }
        if (allErr) {
          sr.skipped.add(f.rule.index);
          this.issues.push({ sheet: sr.name, range: f.rule.sqrefText, what: `conditional format: ${f.rule.type}`, reason: `skipped: its formula returns ${firstErr} for every cell here, so NextCell cannot tell where Excel would apply it` });
        }
      }
    }
  }

  private formulaResult(f: InstalledFormula, r: number, c: number): boolean {
    for (const { a, base } of f.areas) {
      if (r < a.r1 || r > a.r2 || c < a.c1 || c > a.c2) continue;
      return isTrue(f.read(base + (r - a.r1) * (a.c2 - a.c1 + 1) + (c - a.c1)));
    }
    return false;
  }

  private rangeStats(sr: SheetRules, rule: CfRuleDef, needCounts: boolean): RangeStats {
    const key = `${sr.sheet}:${rule.index}`;
    const epoch = this.host.epoch();
    const hit = this.stats.get(key);
    if (hit && hit.epoch === epoch) return hit.s;
    const ext = this.host.extent(sr.sheet);
    const nums: number[] = [];
    const counts = needCounts ? new Map<string, number>() : undefined;
    for (const a0 of rule.sqref) {
      const a = clip(a0, ext.maxRow, ext.maxCol);
      if (!a) continue;
      for (let r = a.r1; r <= a.r2; r++)
        for (let c = a.c1; c <= a.c2; c++) {
          const v = this.host.value(sr.sheet, r, c);
          if (v.type === 'number' && Number.isFinite(v.value as number)) nums.push(v.value as number);
          if (counts) {
            const k = valueKey(v);
            if (k) counts.set(k, (counts.get(k) ?? 0) + 1);
          }
        }
    }
    nums.sort((x, y) => x - y);
    const s = { nums, counts };
    this.stats.set(key, { epoch, s });
    return s;
  }

  private cfvoValue(sr: SheetRules, rule: ColorScaleRule | DataBarRule | IconSetRule, i: number, nums: number[]): number {
    const v: Cfvo = rule.cfvos[i]!;
    const min = nums[0]!, max = nums[nums.length - 1]!;
    const raw = (): number => {
      const slot = sr.cfvoSlots.get(`${rule.index}:${i}`);
      if (slot) {
        const x = slot.read();
        return x.type === 'number' ? (x.value as number) : NaN;
      }
      return Number(v.val);
    };
    switch (v.type) {
      case 'min': case 'autoMin': return min;
      case 'max': case 'autoMax': return max;
      case 'num': case 'formula': return raw();
      case 'percent': return min + ((max - min) * raw()) / 100;
      case 'percentile': return percentileInc(nums, raw() / 100);
    }
  }

  private statMatch(sr: SheetRules, rule: StatRule, v: EngineValue): boolean {
    if (rule.kind === 'duplicateValues' || rule.kind === 'uniqueValues') {
      const k = valueKey(v);
      if (!k) return false;
      const n = this.rangeStats(sr, rule, true).counts!.get(k) ?? 0;
      return rule.kind === 'duplicateValues' ? n > 1 : n === 1;
    }
    if (v.type !== 'number') return false;
    const x = v.value as number;
    const { nums } = this.rangeStats(sr, rule, false);
    if (!nums.length) return false;
    if (rule.kind === 'aboveAverage') {
      const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
      if (rule.aboveAverage) return rule.equalAverage ? x >= avg : x > avg;
      return rule.equalAverage ? x <= avg : x < avg;
    }
    // top10: ties with the last included value are included.
    const n = rule.percent ? Math.max(1, Math.floor((nums.length * (rule.rank ?? 10)) / 100)) : Math.min(nums.length, rule.rank ?? 10);
    if (n <= 0) return false;
    return rule.bottom ? x <= nums[n - 1]! : x >= nums[nums.length - n]!;
  }

  /** Conditional formats of the cells in `area` that some rule currently applies to. */
  evaluate(sheet: number, area: Area): ConditionalCellFormat[] {
    const sr = this.sheets.get(sheet);
    if (!sr || !sr.rules.length) return [];
    const relevant = sr.rules.filter((r) => !sr.skipped.has(r.index) && r.sqref.some((a) => a.r1 <= area.r2 && a.r2 >= area.r1 && a.c1 <= area.c2 && a.c2 >= area.c1));
    if (!relevant.length) return [];
    const out: ConditionalCellFormat[] = [];
    for (let r = area.r1; r <= area.r2; r++) {
      for (let c = area.c1; c <= area.c2; c++) {
        let dxfs: number[] | undefined;
        let fill: string | undefined;
        let fillTaken = false;
        let dataBar: ConditionalCellFormat['dataBar'];
        let icon: ConditionalCellFormat['icon'];
        let value: EngineValue | undefined;
        const val = () => (value ??= this.host.value(sheet, r, c));
        for (const rule of relevant) {
          if (!inAreas(rule.sqref, r, c)) continue;
          let hit = false;
          if (rule.kind === 'formula') {
            const f = sr.formulas.get(rule.index);
            hit = !!f && this.formulaResult(f, r, c);
          } else if (rule.kind === 'top10' || rule.kind === 'aboveAverage' || rule.kind === 'duplicateValues' || rule.kind === 'uniqueValues') {
            hit = this.statMatch(sr, rule, val());
          } else if (rule.kind === 'colorScale' || rule.kind === 'dataBar' || rule.kind === 'iconSet') {
            const v = val();
            if (v.type !== 'number' || !Number.isFinite(v.value as number)) continue;
            const x = v.value as number;
            const { nums } = this.rangeStats(sr, rule, false);
            if (!nums.length) continue;
            const t = rule.cfvos.map((_, i) => this.cfvoValue(sr, rule, i, nums));
            if (t.some((y) => !Number.isFinite(y))) continue;
            if (rule.kind === 'colorScale') {
              if (!fillTaken) {
                fill = scaleColor(rule.colors, t, x);
                fillTaken = true;
              }
            } else if (rule.kind === 'dataBar') {
              if (!dataBar) {
                const [lo, hi] = [t[0]!, t[1]!];
                const p = hi > lo ? Math.max(0, Math.min(1, (x - lo) / (hi - lo))) : 1;
                const fraction = (rule.minLength + p * (rule.maxLength - rule.minLength)) / 100;
                dataBar = { fraction: Math.max(0, Math.min(1, fraction)), color: rule.color, gradient: rule.gradient, showValue: rule.showValue };
              }
            } else if (!icon) {
              let idx = 0;
              for (let i = 1; i < t.length; i++) if (rule.cfvos[i]!.gte ? x >= t[i]! : x > t[i]!) idx = i;
              if (rule.reverse) idx = t.length - 1 - idx;
              icon = { set: rule.set, index: idx, showValue: rule.showValue };
            }
            continue;
          }
          if (!hit) continue;
          if ('dxfId' in rule && rule.dxfId !== undefined) {
            (dxfs ??= []).push(rule.dxfId);
            if (this.dxfHasFill(rule.dxfId)) fillTaken = true;
          }
          if (rule.stopIfTrue) break;
        }
        if (!dxfs && !fill && !dataBar && !icon) continue;
        const cf: ConditionalCellFormat = { ref: formatCell(r, c) };
        // Collected highest priority first; the contract lays later ids over earlier ones.
        if (dxfs) cf.dxfs = dxfs.reverse();
        if (fill) cf.fill = fill;
        if (dataBar) cf.dataBar = dataBar;
        if (icon) cf.icon = icon;
        out.push(cf);
      }
    }
    return out;
  }

  /** For tests and diagnostics. */
  ruleCount(sheet: number): number {
    return this.sheets.get(sheet)?.rules.length ?? 0;
  }
}

function scaleColor(colors: string[], t: number[], x: number): string {
  if (colors.length === 2) {
    const [lo, hi] = [t[0]!, t[1]!];
    const p = hi > lo ? Math.max(0, Math.min(1, (x - lo) / (hi - lo))) : x >= hi ? 1 : 0;
    return lerpColor(colors[0]!, colors[1]!, p);
  }
  const [lo, mid, hi] = [t[0]!, t[1]!, t[2]!];
  if (x <= mid) {
    const p = mid > lo ? Math.max(0, Math.min(1, (x - lo) / (mid - lo))) : 1;
    return lerpColor(colors[0]!, colors[1]!, p);
  }
  const p = hi > mid ? Math.max(0, Math.min(1, (x - mid) / (hi - mid))) : 1;
  return lerpColor(colors[1]!, colors[2]!, p);
}

export { formatArea };
