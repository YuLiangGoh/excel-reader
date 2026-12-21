import type { CellStyle } from '../shared/types';
import { DEFAULT_THEME } from './format';
import { evaluate, FormulaError, FormulaUnsupported, type Node, nowSerial, parseFormula, type Scalar, todaySerial } from './formula';
import { resolveColor as resolveColorIn } from './format';

/**
 * Conditional formatting: rules are compiled once per sheet and evaluated per
 * visible cell. Supported: "expression" and "cellIs" rules, plus simple text
 * rules. Colour scales, data bars and icon sets are skipped.
 */

type Rect = { r1: number; c1: number; r2: number; c2: number };

interface Compiled {
  ranges: Rect[];
  anchor: { r: number; c: number };
  priority: number;
  stopIfTrue: boolean;
  style: CellStyle;
  /** dr/dc: offset of (r, c) from the rule's anchor, for relative references. */
  test(get: Getter, r: number, c: number, dr: number, dc: number, today: number, now: number): boolean;
}

// Loose shape of ExcelJS conditional formatting.
interface XRule {
  type: string;
  priority?: number;
  stopIfTrue?: boolean;
  formulae?: (string | number)[];
  operator?: string;
  text?: string;
  style?: {
    fill?: { type?: string; pattern?: string; fgColor?: Color; bgColor?: Color };
    font?: { bold?: boolean; italic?: boolean; underline?: unknown; strike?: boolean; color?: Color };
  };
}
type Color = Parameters<typeof resolveColorIn>[0];
type Getter = (r: number, c: number) => Scalar;
export interface XCondFormat {
  ref: string;
  rules: XRule[];
}

function parseRange(s: string): Rect | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(s.trim());
  if (!m) return null;
  const col = (letters: string) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const r1 = Number(m[2]) - 1;
  const c1 = col(m[1]);
  const r2 = m[4] ? Number(m[4]) - 1 : r1;
  const c2 = m[3] ? col(m[3]) : c1;
  return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
}

/** Differential (dxf) styles store a solid fill colour in bgColor and may omit the pattern. */
function dxfStyle(style: XRule['style'], theme: string[]): CellStyle {
  const out: CellStyle = {};
  const resolveColor = (c: Color) => resolveColorIn(c, theme);
  const fill = style?.fill;
  if (fill && fill.pattern && fill.pattern !== 'none' && fill.pattern !== 'solid') {
    // Patterned: fgColor draws the pattern over bgColor.
    out.bg = '#' + (resolveColor(fill.bgColor) ?? 'FFFFFF');
    out.pat = fill.pattern;
    out.pfg = '#' + (resolveColor(fill.fgColor) ?? '000000');
  } else if (fill && fill.pattern !== 'none') {
    const bg = resolveColor(fill.bgColor) ?? resolveColor(fill.fgColor);
    if (bg) out.bg = '#' + bg;
  }
  const font = style?.font;
  if (font) {
    if (font.bold) out.b = true;
    if (font.italic) out.i = true;
    if (font.underline) out.u = true;
    if (font.strike) out.st = true;
    const fc = resolveColor(font.color);
    if (fc) out.color = '#' + fc;
  }
  return out;
}

const OPS: Record<string, (v: Scalar, a: Scalar, b: Scalar, cmp: (x: Scalar, y: Scalar) => number) => boolean> = {
  equal: (v, a, _b, cmp) => cmp(v, a) === 0,
  notEqual: (v, a, _b, cmp) => cmp(v, a) !== 0,
  greaterThan: (v, a, _b, cmp) => cmp(v, a) > 0,
  lessThan: (v, a, _b, cmp) => cmp(v, a) < 0,
  greaterThanOrEqual: (v, a, _b, cmp) => cmp(v, a) >= 0,
  lessThanOrEqual: (v, a, _b, cmp) => cmp(v, a) <= 0,
  between: (v, a, b, cmp) => cmp(v, a) >= 0 && cmp(v, b) <= 0,
  notBetween: (v, a, b, cmp) => cmp(v, a) < 0 || cmp(v, b) > 0,
};

function cmpScalars(x: Scalar, y: Scalar): number {
  if (typeof x === 'number' && typeof y === 'number') return x - y;
  const sx = x === null ? '' : String(x).toLowerCase();
  const sy = y === null ? '' : String(y).toLowerCase();
  return sx < sy ? -1 : sx > sy ? 1 : 0;
}

const truthy = (v: Scalar) =>
  !(v instanceof FormulaError) && (v === true || (typeof v === 'number' && v !== 0) || (typeof v === 'string' && v.toUpperCase() === 'TRUE'));

const FORMULA_RULE_TYPES = new Set([
  'expression',
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
  'containsBlanks',
  'notContainsBlanks',
  'containsErrors',
  'notContainsErrors',
]);

export class ConditionalFormats {
  private readonly rules: Compiled[] = [];
  /** Rule types/functions we skipped, for diagnostics. */
  readonly skipped = new Set<string>();

  constructor(formats: XCondFormat[] | undefined, theme?: string[]) {
    for (const cf of formats ?? []) {
      const ranges = cf.ref.split(/\s+/).map(parseRange).filter((r): r is Rect => !!r);
      if (!ranges.length) continue;
      const anchor = { r: ranges[0].r1, c: ranges[0].c1 };
      for (const rule of cf.rules ?? []) {
        const style = dxfStyle(rule.style, theme ?? DEFAULT_THEME);
        if (!Object.keys(style).length) continue;
        const test = this.compileTest(rule);
        if (!test) continue;
        this.rules.push({ ranges, anchor, priority: rule.priority ?? 1e9, stopIfTrue: !!rule.stopIfTrue, style, test });
      }
    }
    this.rules.sort((a, b) => a.priority - b.priority);
  }

  get size() {
    return this.rules.length;
  }

  private compileTest(rule: XRule): Compiled['test'] | null {
    const compile = (f: string | number | undefined): Node | null => {
      if (f === undefined) return null;
      try {
        return parseFormula(String(f));
      } catch (e) {
        this.skipped.add(e instanceof FormulaUnsupported ? e.message : 'parse error');
        return null;
      }
    };
    const run = (node: Node, get: (r: number, c: number) => Scalar, dr: number, dc: number, today: number, now: number) => {
      try {
        return evaluate(node, { get, dr, dc, today, now });
      } catch (e) {
        this.skipped.add(e instanceof FormulaUnsupported ? e.message : 'evaluation error');
        return new FormulaError('#N/A');
      }
    };
    if (
      (rule.type === 'containsText' || rule.type === 'notContainsText' || rule.type === 'beginsWith' || rule.type === 'endsWith') &&
      rule.text
    ) {
      const needle = rule.text.toLowerCase();
      const mode = rule.operator ?? rule.type;
      return (get, r, c) => {
        const v = get(r, c);
        const s = v === null || v instanceof FormulaError ? '' : String(v).toLowerCase();
        if (mode === 'notContains' || mode === 'notContainsText') return !s.includes(needle);
        if (mode === 'beginsWith') return s.startsWith(needle);
        if (mode === 'endsWith') return s.endsWith(needle);
        return s.includes(needle);
      };
    }
    if (FORMULA_RULE_TYPES.has(rule.type)) {
      const node = compile(rule.formulae?.[0]);
      if (!node) return null;
      return (get, _r, _c, dr, dc, today, now) => truthy(run(node, get, dr, dc, today, now));
    }
    if (rule.type === 'cellIs') {
      const op = OPS[rule.operator ?? ''];
      const a = compile(rule.formulae?.[0]);
      const b = rule.formulae?.[1] !== undefined ? compile(rule.formulae[1]) : null;
      if (!op || !a) {
        this.skipped.add(`cellIs ${rule.operator}`);
        return null;
      }
      return (get, r, c, dr, dc, today, now) => {
        const v = get(r, c);
        const x = run(a, get, dr, dc, today, now);
        const y = b ? run(b, get, dr, dc, today, now) : null;
        if (v instanceof FormulaError || x instanceof FormulaError || y instanceof FormulaError) return false;
        return op(v, x, y, cmpScalars);
      };
    }
    this.skipped.add(rule.type);
    return null;
  }

  /**
   * Conditional styles for columns [c1, c2] of row r, keyed by column.
   * Higher-priority rules win per property, as in Excel.
   */
  rowStyles(r: number, c1: number, c2: number, get: Getter): Map<number, CellStyle> {
    const out = new Map<number, CellStyle>();
    if (!this.rules.length) return out;
    const today = todaySerial();
    const now = nowSerial();
    const stopped = new Set<number>();
    for (const rule of this.rules) {
      for (const rg of rule.ranges) {
        if (r < rg.r1 || r > rg.r2) continue;
        const from = Math.max(c1, rg.c1);
        const to = Math.min(c2, rg.c2);
        for (let c = from; c <= to; c++) {
          if (stopped.has(c)) continue;
          if (!rule.test(get, r, c, r - rule.anchor.r, c - rule.anchor.c, today, now)) continue;
          const cur = out.get(c) ?? {};
          // Earlier (higher-priority) rules keep their properties.
          out.set(c, { ...rule.style, ...cur });
          if (rule.stopIfTrue) stopped.add(c);
        }
      }
    }
    return out;
  }
}
