/**
 * A small Excel formula evaluator — enough for conditional-formatting rules
 * (dates, TODAY(), AND/OR, comparisons, arithmetic, common functions).
 * Unsupported syntax throws FormulaUnsupported so callers can skip the rule.
 */

export class FormulaUnsupported extends Error {}

export class FormulaError {
  constructor(readonly code: string) {}
}

export type Scalar = number | string | boolean | null | FormulaError;

interface RangeVal {
  kind: 'range';
  cells: Scalar[];
}
type Value = Scalar | RangeVal;

export type Node =
  | { t: 'num'; v: number }
  | { t: 'str'; v: string }
  | { t: 'bool'; v: boolean }
  | { t: 'ref'; r: number; c: number; ra: boolean; ca: boolean }
  | { t: 'range'; a: Extract<Node, { t: 'ref' }>; b: Extract<Node, { t: 'ref' }> }
  | { t: 'call'; name: string; args: Node[] }
  | { t: 'bin'; op: string; l: Node; r: Node }
  | { t: 'neg'; e: Node }
  | { t: 'pct'; e: Node };

// ---------------------------------------------------------------------------
// Tokenizer

type Tok = { k: 'num' | 'str' | 'ref' | 'name' | 'op' | '(' | ')' | ','; v: string };

const REF_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/;

function tokenize(src: string): Tok[] {
  const out: Tok[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '"') {
      let s = '';
      i++;
      for (;;) {
        if (i >= src.length) throw new FormulaUnsupported('unterminated string');
        if (src[i] === '"') {
          if (src[i + 1] === '"') {
            s += '"';
            i += 2;
            continue;
          }
          i++;
          break;
        }
        s += src[i++];
      }
      out.push({ k: 'str', v: s });
      continue;
    }
    const num = /^(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?/.exec(src.slice(i));
    if (num) {
      out.push({ k: 'num', v: num[0] });
      i += num[0].length;
      continue;
    }
    const ref = REF_RE.exec(src.slice(i));
    if (ref) {
      out.push({ k: 'ref', v: ref[0] });
      i += ref[0].length;
      continue;
    }
    const name = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(src.slice(i));
    if (name) {
      if (src[i + name[0].length] === '!') throw new FormulaUnsupported('sheet references');
      out.push({ k: 'name', v: name[0].toUpperCase() });
      i += name[0].length;
      continue;
    }
    const two = src.slice(i, i + 2);
    if (two === '<=' || two === '>=' || two === '<>') {
      out.push({ k: 'op', v: two });
      i += 2;
      continue;
    }
    if ('+-*/^&=<>%:'.includes(ch)) {
      out.push({ k: 'op', v: ch });
      i++;
      continue;
    }
    if (ch === '(' || ch === ')' || ch === ',') {
      out.push({ k: ch, v: ch });
      i++;
      continue;
    }
    throw new FormulaUnsupported(`unexpected "${ch}"`);
  }
  return out;
}

// ---------------------------------------------------------------------------
// Parser (precedence: comparison < & < +- < */ < ^ < unary < % )

export function parseFormula(src: string): Node {
  const toks = tokenize(src.startsWith('=') ? src.slice(1) : src);
  let p = 0;
  const peek = () => toks[p];
  const isOp = (...ops: string[]) => peek()?.k === 'op' && ops.includes(peek().v);

  const binary = (next: () => Node, ops: string[]) => (): Node => {
    let l = next();
    while (isOp(...ops)) {
      const op = toks[p++].v;
      l = { t: 'bin', op, l, r: next() };
    }
    return l;
  };

  const primary = (): Node => {
    const t = toks[p++];
    if (!t) throw new FormulaUnsupported('unexpected end');
    if (t.k === 'num') return { t: 'num', v: Number(t.v) };
    if (t.k === 'str') return { t: 'str', v: t.v };
    if (t.k === 'ref') {
      const a = toRef(t.v);
      if (isOp(':')) {
        p++;
        const u = toks[p++];
        if (u?.k !== 'ref') throw new FormulaUnsupported('range');
        return { t: 'range', a, b: toRef(u.v) };
      }
      return a;
    }
    if (t.k === 'name') {
      if (t.v === 'TRUE' || t.v === 'FALSE') {
        if (peek()?.k === '(') {
          p += 2; // TRUE()
        }
        return { t: 'bool', v: t.v === 'TRUE' };
      }
      if (peek()?.k !== '(') throw new FormulaUnsupported(`name ${t.v}`);
      p++;
      const args: Node[] = [];
      if (peek()?.k !== ')') {
        for (;;) {
          args.push(expr());
          if (peek()?.k === ',') {
            p++;
            continue;
          }
          break;
        }
      }
      if (toks[p++]?.k !== ')') throw new FormulaUnsupported('missing )');
      return { t: 'call', name: t.v.replace(/^_XLFN\./, ''), args };
    }
    if (t.k === '(') {
      const e = expr();
      if (toks[p++]?.k !== ')') throw new FormulaUnsupported('missing )');
      return e;
    }
    throw new FormulaUnsupported(`unexpected ${t.v}`);
  };
  const postfix = (): Node => {
    let e = primary();
    while (isOp('%')) {
      p++;
      e = { t: 'pct', e };
    }
    return e;
  };
  const unary = (): Node => {
    if (isOp('-')) {
      p++;
      return { t: 'neg', e: unary() };
    }
    if (isOp('+')) {
      p++;
      return unary();
    }
    return postfix();
  };
  const power = binary(unary, ['^']);
  const mul = binary(power, ['*', '/']);
  const add = binary(mul, ['+', '-']);
  const concat = binary(add, ['&']);
  const expr = binary(concat, ['=', '<>', '<', '>', '<=', '>=']);

  const root = expr();
  if (p !== toks.length) throw new FormulaUnsupported('trailing tokens');
  return root;
}

function toRef(s: string): Extract<Node, { t: 'ref' }> {
  const m = REF_RE.exec(s)!;
  let c = 0;
  for (const ch of m[2].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64;
  return { t: 'ref', ca: m[1] === '$', c: c - 1, ra: m[3] === '$', r: Number(m[4]) - 1 };
}

// ---------------------------------------------------------------------------
// Evaluation

export interface EvalContext {
  /** Value of a cell (0-based). Dates must be Excel serial numbers. */
  get(r: number, c: number): Scalar;
  /** Offset of the evaluated cell from the rule's anchor, for relative refs. */
  dr: number;
  dc: number;
  /** Today's date as an Excel serial number. */
  today: number;
  now: number;
}

const ERR_VALUE = new FormulaError('#VALUE!');
const ERR_DIV0 = new FormulaError('#DIV/0!');

export function evaluate(node: Node, ctx: EvalContext): Scalar {
  const v = ev(node, ctx);
  return isRange(v) ? v.cells[0] ?? null : v;
}

function isRange(v: Value): v is RangeVal {
  return typeof v === 'object' && v !== null && 'kind' in v;
}

function scalar(v: Value): Scalar {
  return isRange(v) ? v.cells[0] ?? null : v;
}

function toNum(v: Scalar): number | FormulaError {
  if (v instanceof FormulaError) return v;
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const n = Number(v.trim());
  return v.trim() !== '' && Number.isFinite(n) ? n : ERR_VALUE;
}

function toStr(v: Scalar): string {
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v instanceof FormulaError) return v.code;
  return String(v);
}

function toBool(v: Scalar): boolean | FormulaError {
  if (v instanceof FormulaError) return v;
  if (typeof v === 'boolean') return v;
  if (v === null) return false;
  if (typeof v === 'number') return v !== 0;
  const u = v.toUpperCase();
  if (u === 'TRUE') return true;
  if (u === 'FALSE') return false;
  return ERR_VALUE;
}

/** Excel ordering for comparisons: numbers < text < booleans; blanks act as 0 or "". */
function compare(a: Scalar, b: Scalar): number | FormulaError {
  if (a instanceof FormulaError) return a;
  if (b instanceof FormulaError) return b;
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const rank = (x: number | string | boolean) => (typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : 2);
  const ra = rank(a);
  const rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === 'string') {
    const x = a.toLowerCase();
    const y = (b as string).toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  const x = Number(a);
  const y = Number(b);
  return x < y ? -1 : x > y ? 1 : 0;
}

function ev(n: Node, ctx: EvalContext): Value {
  switch (n.t) {
    case 'num':
      return n.v;
    case 'str':
      return n.v;
    case 'bool':
      return n.v;
    case 'ref': {
      const r = n.ra ? n.r : n.r + ctx.dr;
      const c = n.ca ? n.c : n.c + ctx.dc;
      return r < 0 || c < 0 ? new FormulaError('#REF!') : ctx.get(r, c);
    }
    case 'range': {
      const r1 = n.a.ra ? n.a.r : n.a.r + ctx.dr;
      const c1 = n.a.ca ? n.a.c : n.a.c + ctx.dc;
      const r2 = n.b.ra ? n.b.r : n.b.r + ctx.dr;
      const c2 = n.b.ca ? n.b.c : n.b.c + ctx.dc;
      if ((Math.abs(r2 - r1) + 1) * (Math.abs(c2 - c1) + 1) > 100_000) throw new FormulaUnsupported('huge range');
      const cells: Scalar[] = [];
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++)
        for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) cells.push(ctx.get(r, c));
      return { kind: 'range', cells };
    }
    case 'neg': {
      const x = toNum(scalar(ev(n.e, ctx)));
      return x instanceof FormulaError ? x : -x;
    }
    case 'pct': {
      const x = toNum(scalar(ev(n.e, ctx)));
      return x instanceof FormulaError ? x : x / 100;
    }
    case 'bin':
      return binop(n.op, scalar(ev(n.l, ctx)), scalar(ev(n.r, ctx)));
    case 'call':
      return call(n.name, n.args, ctx);
  }
}

function binop(op: string, a: Scalar, b: Scalar): Scalar {
  if (op === '&') {
    if (a instanceof FormulaError) return a;
    if (b instanceof FormulaError) return b;
    return toStr(a) + toStr(b);
  }
  if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
    const c = compare(a, b);
    if (c instanceof FormulaError) return c;
    switch (op) {
      case '=': return c === 0;
      case '<>': return c !== 0;
      case '<': return c < 0;
      case '>': return c > 0;
      case '<=': return c <= 0;
      default: return c >= 0;
    }
  }
  const x = toNum(a);
  const y = toNum(b);
  if (x instanceof FormulaError) return x;
  if (y instanceof FormulaError) return y;
  switch (op) {
    case '+': return x + y;
    case '-': return x - y;
    case '*': return x * y;
    case '/': return y === 0 ? ERR_DIV0 : x / y;
    case '^': return Math.pow(x, y);
  }
  throw new FormulaUnsupported(op);
}

/** Flatten args (ranges expand) for aggregate functions. */
function flat(args: Node[], ctx: EvalContext): Scalar[] {
  const out: Scalar[] = [];
  for (const a of args) {
    const v = ev(a, ctx);
    if (isRange(v)) out.push(...v.cells);
    else out.push(v);
  }
  return out;
}

const MS_DAY = 86_400_000;
const EPOCH = 25_569;
const serialToDate = (s: number) => new Date((Math.floor(s) - EPOCH) * MS_DAY);
const dateToSerial = (y: number, m: number, d: number) => Date.UTC(y, m, d) / MS_DAY + EPOCH;

function call(name: string, args: Node[], ctx: EvalContext): Value {
  const arg = (i: number): Scalar => (i < args.length ? scalar(ev(args[i], ctx)) : null);
  const num = (i: number) => toNum(arg(i));
  const firstErr = (...xs: unknown[]) => xs.find((x) => x instanceof FormulaError) as FormulaError | undefined;

  switch (name) {
    case 'TODAY':
      return ctx.today;
    case 'NOW':
      return ctx.now;
    case 'AND':
    case 'OR': {
      const vals = flat(args, ctx).filter((v) => v !== null && typeof v !== 'string');
      const bools = vals.map(toBool);
      const err = firstErr(...bools);
      if (err) return err;
      if (!bools.length) return ERR_VALUE;
      return name === 'AND' ? bools.every(Boolean) : bools.some(Boolean);
    }
    case 'NOT': {
      const b = toBool(arg(0));
      return b instanceof FormulaError ? b : !b;
    }
    case 'IF': {
      const c = toBool(arg(0));
      if (c instanceof FormulaError) return c;
      return c ? (args.length > 1 ? arg(1) : true) : args.length > 2 ? arg(2) : false;
    }
    case 'IFERROR': {
      const v = arg(0);
      return v instanceof FormulaError ? arg(1) : v;
    }
    case 'ISBLANK':
      return arg(0) === null;
    case 'ISNUMBER':
      return typeof arg(0) === 'number';
    case 'ISTEXT':
      return typeof arg(0) === 'string';
    case 'ISERROR':
      return arg(0) instanceof FormulaError;
    case 'DATE': {
      const [y, m, d] = [num(0), num(1), num(2)];
      const e = firstErr(y, m, d);
      if (e) return e;
      return dateToSerial(y as number, (m as number) - 1, d as number);
    }
    case 'YEAR':
    case 'MONTH':
    case 'DAY':
    case 'WEEKDAY': {
      const s = num(0);
      if (s instanceof FormulaError) return s;
      const d = serialToDate(s);
      if (name === 'YEAR') return d.getUTCFullYear();
      if (name === 'MONTH') return d.getUTCMonth() + 1;
      if (name === 'DAY') return d.getUTCDate();
      const dow = d.getUTCDay(); // 0 = Sunday
      const type = args.length > 1 ? num(1) : 1;
      if (type instanceof FormulaError) return type;
      if (type === 2) return dow === 0 ? 7 : dow;
      if (type === 3) return dow === 0 ? 6 : dow - 1;
      return dow + 1;
    }
    case 'ABS':
    case 'INT': {
      const x = num(0);
      if (x instanceof FormulaError) return x;
      return name === 'ABS' ? Math.abs(x) : Math.floor(x);
    }
    case 'ROUND': {
      const [x, d] = [num(0), num(1)];
      const e = firstErr(x, d);
      if (e) return e;
      const f = Math.pow(10, d as number);
      return Math.round((x as number) * f) / f;
    }
    case 'MOD': {
      const [x, y] = [num(0), num(1)];
      const e = firstErr(x, y);
      if (e) return e;
      if (y === 0) return ERR_DIV0;
      return (x as number) - (y as number) * Math.floor((x as number) / (y as number));
    }
    case 'SUM':
    case 'MIN':
    case 'MAX':
    case 'COUNT':
    case 'AVERAGE': {
      const vals = flat(args, ctx);
      const err = firstErr(...vals);
      if (err) return err;
      const nums = vals.filter((v): v is number => typeof v === 'number');
      if (name === 'COUNT') return nums.length;
      if (name === 'SUM') return nums.reduce((a, b) => a + b, 0);
      if (name === 'AVERAGE') return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : ERR_DIV0;
      if (!nums.length) return 0;
      return name === 'MIN' ? Math.min(...nums) : Math.max(...nums);
    }
    case 'COUNTA':
      return flat(args, ctx).filter((v) => v !== null && v !== '').length;
    case 'LEN':
      return toStr(arg(0)).length;
    case 'UPPER':
      return toStr(arg(0)).toUpperCase();
    case 'LOWER':
      return toStr(arg(0)).toLowerCase();
    case 'TRIM':
      return toStr(arg(0)).trim().replace(/\s+/g, ' ');
    case 'LEFT':
    case 'RIGHT': {
      const s = toStr(arg(0));
      const k = args.length > 1 ? num(1) : 1;
      if (k instanceof FormulaError) return k;
      return name === 'LEFT' ? s.slice(0, k) : s.slice(Math.max(0, s.length - k));
    }
    case 'SEARCH':
    case 'FIND': {
      const needle = toStr(arg(0));
      const hay = toStr(arg(1));
      const i = name === 'SEARCH' ? hay.toLowerCase().indexOf(needle.toLowerCase()) : hay.indexOf(needle);
      return i < 0 ? ERR_VALUE : i + 1;
    }
    case 'ROW':
    case 'COLUMN': {
      const a = args[0];
      if (!a) throw new FormulaUnsupported(`${name}() without argument`);
      const ref = a.t === 'range' ? a.a : a.t === 'ref' ? a : null;
      if (!ref) return ERR_VALUE;
      return name === 'ROW' ? (ref.ra ? ref.r : ref.r + ctx.dr) + 1 : (ref.ca ? ref.c : ref.c + ctx.dc) + 1;
    }
  }
  throw new FormulaUnsupported(`function ${name}`);
}

/** Excel serial number for "today" in the local time zone. */
export function todaySerial(now = new Date()): number {
  return dateToSerial(now.getFullYear(), now.getMonth(), now.getDate());
}

export function nowSerial(now = new Date()): number {
  return todaySerial(now) + (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400;
}
