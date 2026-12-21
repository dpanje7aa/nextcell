/**
 * Conditional-format rules as saved in a worksheet (<conditionalFormatting>/<cfRule>),
 * parsed into plain definitions. Evaluation lives in styles/conditional.ts.
 */
import type { IconSetName } from '../contract.js';
import { parseArea, type Area } from '../refs.js';
import { child, children, type XmlElement } from './xml.js';
import { resolveColor, type ColorContext } from './styles.js';

export type CfvoType = 'min' | 'max' | 'num' | 'percent' | 'percentile' | 'formula' | 'autoMin' | 'autoMax';
export interface Cfvo {
  type: CfvoType;
  /** Formula text (often a constant such as "50") without "=". */
  val?: string;
  /** Icon sets: threshold is ">=" (default) rather than ">". */
  gte: boolean;
}

interface RuleBase {
  /** Position in the sheet, for stable ids and messages. */
  index: number;
  sqref: Area[];
  sqrefText: string;
  priority: number;
  stopIfTrue: boolean;
}

/** Rules decided by a formula evaluated for each cell (by the engine). */
export interface FormulaRule extends RuleBase {
  kind: 'formula';
  type: string;
  dxfId?: number;
  /**
   * Formula per cell, written for the top-left cell of the first sqref range; `{cell}`
   * stands for the cell itself (cellIs rules compare the cell's value).
   */
  template: string;
}

export interface StatRule extends RuleBase {
  kind: 'top10' | 'aboveAverage' | 'duplicateValues' | 'uniqueValues';
  type: string;
  dxfId?: number;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  equalAverage?: boolean;
}

export interface ColorScaleRule extends RuleBase {
  kind: 'colorScale';
  type: 'colorScale';
  cfvos: Cfvo[];
  colors: string[];
}

export interface DataBarRule extends RuleBase {
  kind: 'dataBar';
  type: 'dataBar';
  cfvos: [Cfvo, Cfvo];
  color: string;
  /** Bar length range in percent of the cell width (Excel 2007: 10..90; Excel 2010 extension: often 0..100). */
  minLength: number;
  maxLength: number;
  gradient: boolean;
  showValue: boolean;
  /** Excel 2010 extension attributes NextCell does not draw (negative bar colour, axis). */
  extNotes: string[];
}

export interface IconSetRule extends RuleBase {
  kind: 'iconSet';
  type: 'iconSet';
  set: IconSetName;
  cfvos: Cfvo[];
  reverse: boolean;
  showValue: boolean;
}

export interface UnsupportedRule extends RuleBase {
  kind: 'unsupported';
  type: string;
  reason: string;
}

export type CfRuleDef = FormulaRule | StatRule | ColorScaleRule | DataBarRule | IconSetRule | UnsupportedRule;

const ICON_SETS = new Set<IconSetName>([
  '3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2',
  '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters',
]);

const truthy = (v: string | undefined, dflt: boolean) => (v === undefined ? dflt : /^(1|true)$/i.test(v));

/** Formula of a text-type rule when the file has none (Excel always writes one). */
function textTemplate(type: string, text: string): string | null {
  const t = `"${text.replace(/"/g, '""')}"`;
  switch (type) {
    case 'containsText': return `NOT(ISERROR(SEARCH(${t},{cell})))`;
    case 'notContainsText': return `ISERROR(SEARCH(${t},{cell}))`;
    case 'beginsWith': return `LEFT({cell},LEN(${t}))=${t}`;
    case 'endsWith': return `RIGHT({cell},LEN(${t}))=${t}`;
    default: return null;
  }
}

const CELL_IS: Record<string, string> = {
  equal: '{cell}=({a})', notEqual: '{cell}<>({a})', greaterThan: '{cell}>({a})', lessThan: '{cell}<({a})',
  greaterThanOrEqual: '{cell}>=({a})', lessThanOrEqual: '{cell}<=({a})',
  // Excel accepts the bounds in either order.
  between: 'AND({cell}>=MIN(({a}),({b})),{cell}<=MAX(({a}),({b})))',
  notBetween: 'OR({cell}<MIN(({a}),({b})),{cell}>MAX(({a}),({b})))',
};

function parseCfvo(el: XmlElement): Cfvo {
  return { type: (el.attrs.type ?? 'num') as CfvoType, val: el.attrs.val, gte: truthy(el.attrs.gte, true) };
}

/** x14 extensions of data bars, keyed by the id the main rule carries in its extLst. */
function x14DataBars(x14: XmlElement[]): Map<string, XmlElement> {
  const out = new Map<string, XmlElement>();
  for (const cf of x14) for (const r of children(cf, 'cfRule')) if (r.attrs.type === 'dataBar' && r.attrs.id) out.set(r.attrs.id.toLowerCase(), r);
  return out;
}

function extId(rule: XmlElement): string | undefined {
  for (const ext of children(child(rule, 'extLst'), 'ext')) {
    const id = child(ext, 'id');
    if (id?.text.trim()) return id.text.trim().toLowerCase();
  }
  return undefined;
}

/**
 * Parse a worksheet's conditional formats. `x14` are the Excel 2010 <x14:conditionalFormatting>
 * elements from the sheet's extLst: data-bar extensions are merged into their rule, any other
 * x14 rule is returned as unsupported.
 */
export function parseConditionalFormats(main: XmlElement[], x14: XmlElement[], ctx: ColorContext): CfRuleDef[] {
  const out: CfRuleDef[] = [];
  const bars = x14DataBars(x14);
  const usedExt = new Set<string>();
  let index = 0;
  for (const cf of main) {
    const sqrefText = (cf.attrs.sqref ?? '').trim();
    let sqref: Area[];
    try {
      sqref = sqrefText.split(/\s+/).filter(Boolean).map(parseArea);
    } catch {
      sqref = [];
    }
    for (const r of children(cf, 'cfRule')) {
      const base: RuleBase = { index: index++, sqref, sqrefText, priority: Number(r.attrs.priority ?? 1e9) || 1e9, stopIfTrue: truthy(r.attrs.stopIfTrue, false) };
      const type = r.attrs.type ?? '';
      const dxfId = r.attrs.dxfId !== undefined && Number.isFinite(Number(r.attrs.dxfId)) ? Number(r.attrs.dxfId) : undefined;
      const formulas = children(r, 'formula').map((f) => f.text.trim().replace(/^=/, ''));
      const unsupported = (reason: string): UnsupportedRule => ({ ...base, kind: 'unsupported', type, reason });
      if (!sqref.length) {
        out.push(unsupported(`range "${sqrefText}" could not be read`));
        continue;
      }
      switch (type) {
        case 'expression':
          if (!formulas[0]) out.push(unsupported('rule has no formula'));
          else out.push({ ...base, kind: 'formula', type, dxfId, template: `(${formulas[0]})` });
          break;
        case 'cellIs': {
          const op = r.attrs.operator ?? 'equal';
          const tpl = CELL_IS[op];
          const two = op === 'between' || op === 'notBetween';
          if (!tpl || !formulas[0] || (two && !formulas[1])) out.push(unsupported(`cell-value rule with operator "${op}" is incomplete`));
          else out.push({ ...base, kind: 'formula', type, dxfId, template: tpl.replace(/\{a\}/g, formulas[0]).replace(/\{b\}/g, formulas[1] ?? '') });
          break;
        }
        case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith': {
          const tpl = formulas[0] ? `(${formulas[0]})` : r.attrs.text !== undefined ? textTemplate(type, r.attrs.text) : null;
          if (!tpl) out.push(unsupported('text rule has neither a formula nor a text'));
          else out.push({ ...base, kind: 'formula', type, dxfId, template: tpl });
          break;
        }
        case 'containsBlanks': case 'notContainsBlanks': case 'containsErrors': case 'notContainsErrors': {
          const dflt = { containsBlanks: 'LEN(TRIM({cell}))=0', notContainsBlanks: 'LEN(TRIM({cell}))>0', containsErrors: 'ISERROR({cell})', notContainsErrors: 'NOT(ISERROR({cell}))' }[type]!;
          out.push({ ...base, kind: 'formula', type, dxfId, template: formulas[0] ? `(${formulas[0]})` : dflt });
          break;
        }
        case 'timePeriod':
          if (!formulas[0]) out.push(unsupported(`date rule "${r.attrs.timePeriod ?? ''}" has no formula`));
          else out.push({ ...base, kind: 'formula', type, dxfId, template: `(${formulas[0]})` });
          break;
        case 'top10':
          out.push({ ...base, kind: 'top10', type, dxfId, rank: Math.max(0, Number(r.attrs.rank ?? 10) || 0), percent: truthy(r.attrs.percent, false), bottom: truthy(r.attrs.bottom, false) });
          break;
        case 'aboveAverage':
          if (r.attrs.stdDev !== undefined && Number(r.attrs.stdDev) !== 0) out.push(unsupported('above/below average by standard deviations is not reproduced'));
          else out.push({ ...base, kind: 'aboveAverage', type, dxfId, aboveAverage: truthy(r.attrs.aboveAverage, true), equalAverage: truthy(r.attrs.equalAverage, false) });
          break;
        case 'duplicateValues':
        case 'uniqueValues':
          out.push({ ...base, kind: type, type, dxfId });
          break;
        case 'colorScale': {
          const cs = child(r, 'colorScale');
          const cfvos = children(cs, 'cfvo').map(parseCfvo);
          const colors = children(cs, 'color').map((c) => resolveColor(c, ctx, 'fill'));
          if ((cfvos.length !== 2 && cfvos.length !== 3) || colors.length !== cfvos.length || colors.some((c) => !c)) out.push(unsupported('colour scale is incomplete'));
          else out.push({ ...base, kind: 'colorScale', type, cfvos, colors: colors as string[] });
          break;
        }
        case 'dataBar': {
          const db = child(r, 'dataBar');
          const cfvos = children(db, 'cfvo').map(parseCfvo);
          const color = resolveColor(child(db, 'color'), ctx, 'fill');
          if (cfvos.length !== 2 || !color) {
            out.push(unsupported('data bar is incomplete'));
            break;
          }
          const rule: DataBarRule = {
            ...base, kind: 'dataBar', type, cfvos: [cfvos[0]!, cfvos[1]!], color,
            minLength: Number(db!.attrs.minLength ?? 10), maxLength: Number(db!.attrs.maxLength ?? 90),
            gradient: true, showValue: truthy(db!.attrs.showValue, true), extNotes: [],
          };
          const id = extId(r);
          const ext = id ? bars.get(id) : undefined;
          if (id && ext) {
            usedExt.add(id);
            const xb = child(ext, 'dataBar');
            if (xb) {
              rule.minLength = Number(xb.attrs.minLength ?? 0);
              rule.maxLength = Number(xb.attrs.maxLength ?? 100);
              rule.gradient = truthy(xb.attrs.gradient, true);
              const xcfvos = children(xb, 'cfvo');
              // Excel 2010 automatic minimum/maximum.
              xcfvos.slice(0, 2).forEach((c, i) => {
                const t = c.attrs.type;
                if (t === 'autoMin' || t === 'autoMax') rule.cfvos[i] = { type: t, gte: true };
              });
              if (child(xb, 'negativeFillColor') || child(xb, 'axisColor')) rule.extNotes.push('negative values are drawn like positive ones (no axis or negative bar colour)');
            }
          }
          if (!Number.isFinite(rule.minLength) || !Number.isFinite(rule.maxLength)) {
            rule.minLength = 10;
            rule.maxLength = 90;
          }
          out.push(rule);
          break;
        }
        case 'iconSet': {
          const is = child(r, 'iconSet');
          const set = (is?.attrs.iconSet ?? '3TrafficLights1') as IconSetName;
          const cfvos = children(is, 'cfvo').map(parseCfvo);
          const n = Number(/^\d/.exec(set)?.[0] ?? 0);
          if (!ICON_SETS.has(set)) out.push(unsupported(`icon set "${set}" is not a standard icon set`));
          else if (cfvos.length !== n) out.push(unsupported(`icon set "${set}" has ${cfvos.length} thresholds, expected ${n}`));
          else out.push({ ...base, kind: 'iconSet', type, set, cfvos, reverse: truthy(is!.attrs.reverse, false), showValue: truthy(is!.attrs.showValue, true) });
          break;
        }
        default:
          out.push(unsupported(`rule type "${type || '(none)'}" is not reproduced`));
      }
    }
  }
  // Excel 2010 rules that exist only in the extension list (custom icon sets, x14 rules).
  for (const cf of x14) {
    const sqrefText = (child(cf, 'sqref')?.text ?? '').trim();
    let sqref: Area[] = [];
    try {
      sqref = sqrefText.split(/\s+/).filter(Boolean).map(parseArea);
    } catch {
      /* reported below */
    }
    for (const r of children(cf, 'cfRule')) {
      if (r.attrs.type === 'dataBar' && r.attrs.id && usedExt.has(r.attrs.id.toLowerCase())) continue;
      out.push({ index: index++, sqref, sqrefText, priority: Number(r.attrs.priority ?? 1e9) || 1e9, stopIfTrue: false, kind: 'unsupported', type: r.attrs.type ?? '', reason: 'Excel 2010 conditional format (extension list) is not reproduced' });
    }
  }
  return out;
}
