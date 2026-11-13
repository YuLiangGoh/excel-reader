import * as SSF from 'ssf';
import type { CellStyle } from '../shared/types';

// ---------------------------------------------------------------------------
// Number / date formatting

const MS_PER_DAY = 86_400_000;
const EXCEL_EPOCH_OFFSET = 25_569; // days between 1899-12-30 and 1970-01-01

export function dateToSerial(d: Date): number {
  return d.getTime() / MS_PER_DAY + EXCEL_EPOCH_OFFSET;
}

export function formatNumber(n: number, numFmt: string | undefined): string {
  const fmt = numFmt && numFmt.trim() ? numFmt : 'General';
  try {
    return SSF.format(fmt, n);
  } catch {
    return String(n);
  }
}

export function formatDate(d: Date, numFmt: string | undefined): string {
  if (Number.isNaN(d.getTime())) return '#VALUE!';
  if (numFmt && numFmt !== 'General') {
    try {
      return SSF.format(numFmt, dateToSerial(d));
    } catch {
      /* fall through */
    }
  }
  return dateToInput(d);
}

/** Editable text for a date, e.g. "2024-03-01" or "2024-03-01 14:30:00". */
export function dateToInput(d: Date): string {
  const iso = d.toISOString(); // ExcelJS dates are UTC-based
  const day = iso.slice(0, 10);
  const time = iso.slice(11, 19);
  return time === '00:00:00' ? day : `${day} ${time}`;
}

export function isDateFormat(numFmt: string | undefined): boolean {
  if (!numFmt) return false;
  try {
    return SSF.is_date(numFmt);
  } catch {
    return false;
  }
}

// ---------------------------------------------------------------------------
// Parsing user input

export type ParsedInput =
  | { kind: 'empty' }
  | { kind: 'formula'; formula: string }
  | { kind: 'number'; value: number; percent?: boolean }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'date'; value: Date; hasTime: boolean }
  | { kind: 'string'; value: string };

const NUM_RE = /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/;
const THOUSANDS_RE = /^[-+]?\d{1,3}(,\d{3})+(\.\d+)?$/;
const PERCENT_RE = /^([-+]?(\d+\.?\d*|\.\d+))%$/;
const DATE_RE = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/;

export function parseInput(raw: string): ParsedInput {
  const s = raw.trim();
  if (s === '') return { kind: 'empty' };
  if (raw.startsWith("'")) return { kind: 'string', value: raw.slice(1) };
  if (s.startsWith('=') && s.length > 1) return { kind: 'formula', formula: s.slice(1) };
  if (/^(true|false)$/i.test(s)) return { kind: 'boolean', value: s.toLowerCase() === 'true' };
  if (NUM_RE.test(s)) return { kind: 'number', value: Number(s) };
  if (THOUSANDS_RE.test(s)) return { kind: 'number', value: Number(s.replace(/,/g, '')) };
  const pm = PERCENT_RE.exec(s);
  if (pm) return { kind: 'number', value: Number(pm[1]) / 100, percent: true };
  const dm = DATE_RE.exec(s);
  if (dm) {
    const [, y, mo, d, h, mi, se] = dm;
    const date = new Date(Date.UTC(+y, +mo - 1, +d, +(h ?? 0), +(mi ?? 0), +(se ?? 0)));
    if (date.getUTCMonth() === +mo - 1 && date.getUTCDate() === +d) {
      return { kind: 'date', value: date, hasTime: h !== undefined };
    }
  }
  return { kind: 'string', value: raw };
}

// ---------------------------------------------------------------------------
// Colours & styles

/** Default Office theme palette, indexed by theme colour id. */
const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];

/** Legacy indexed palette (first 64 entries). */
const INDEXED = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

interface ExcelColor {
  argb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
}

function applyTint(hex: string, tint: number): string {
  const ch = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const out = ch.map((v) => Math.round(tint < 0 ? v * (1 + tint) : v + (255 - v) * tint));
  return out.map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('');
}

/** Returns a 6-digit hex (no #) or undefined when the colour is automatic/unknown. */
export function resolveColor(c: ExcelColor | undefined): string | undefined {
  if (!c) return undefined;
  let hex: string | undefined;
  if (c.argb && /^[0-9a-f]{8}$/i.test(c.argb)) hex = c.argb.slice(2);
  else if (c.argb && /^[0-9a-f]{6}$/i.test(c.argb)) hex = c.argb;
  else if (c.theme !== undefined) hex = THEME[c.theme];
  else if (c.indexed !== undefined && c.indexed < INDEXED.length) hex = INDEXED[c.indexed];
  if (!hex) return undefined;
  if (c.tint) hex = applyTint(hex, c.tint);
  return hex.toUpperCase();
}

// Loose structural types for the subset of ExcelJS styles we read.
interface XStyle {
  font?: { bold?: boolean; italic?: boolean; underline?: unknown; strike?: boolean; color?: ExcelColor; size?: number };
  fill?: { type?: string; pattern?: string; fgColor?: ExcelColor; bgColor?: ExcelColor; stops?: { color: ExcelColor }[] };
  alignment?: { horizontal?: string; vertical?: string; wrapText?: boolean };
}

const DEFAULT_FONT_SIZE = 11;

export function toCellStyle(style: XStyle | undefined): CellStyle | undefined {
  if (!style) return undefined;
  const out: CellStyle = {};
  const { font, fill, alignment } = style;

  let bg: string | undefined;
  if (fill?.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    bg = resolveColor(fill.fgColor) ?? resolveColor(fill.bgColor);
  } else if (fill?.type === 'gradient' && fill.stops?.length) {
    bg = resolveColor(fill.stops[0].color);
  }
  if (bg) out.bg = '#' + bg;

  if (font) {
    if (font.bold) out.b = true;
    if (font.italic) out.i = true;
    if (font.underline) out.u = true;
    if (font.strike) out.st = true;
    if (font.size && font.size !== DEFAULT_FONT_SIZE) out.size = font.size;
    const fc = resolveColor(font.color);
    // Black/auto text on an unfilled cell inherits the editor foreground so it
    // stays readable in dark themes.
    if (fc && !(fc === '000000' && !bg)) out.color = '#' + fc;
    else if (bg) out.color = '#' + (fc ?? '000000');
  }
  if (bg && !out.color) out.color = '#000000';

  if (alignment) {
    const h = alignment.horizontal;
    if (h === 'left' || h === 'right' || h === 'justify') out.align = h;
    else if (h === 'center' || h === 'centerContinuous' || h === 'distributed') out.align = 'center';
    const v = alignment.vertical;
    if (v === 'top') out.valign = 'top';
    else if (v === 'middle' || v === 'distributed' || v === 'justify') out.valign = 'middle';
    if (alignment.wrapText) out.wrap = true;
  }
  return Object.keys(out).length ? out : undefined;
}

// Excel column width (characters) → px, row height (points) → px.
export const charWidthToPx = (w: number) => Math.round(w * 7 + 5);
export const pointsToPx = (pt: number) => Math.round((pt * 4) / 3);
