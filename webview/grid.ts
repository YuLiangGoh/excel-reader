import type { CellData, CellInput, CellStyle, Merge, SheetInfo } from '../src/shared/types';
import { colName } from './util';

// ---------------------------------------------------------------------------
// Axis: sizes/offsets for rows or columns with sparse custom sizes.

export class Axis {
  private keys: number[] = [];
  private prefix: number[] = []; // prefix[i] = Σ (size(keys[j]) − def) for j < i
  constructor(
    public count: number,
    public def: number,
    private overrides: Record<number, number>,
  ) {
    this.rebuild();
  }

  private rebuild() {
    this.keys = Object.keys(this.overrides)
      .map(Number)
      .filter((k) => k < this.count)
      .sort((a, b) => a - b);
    this.prefix = [0];
    for (const k of this.keys) this.prefix.push(this.prefix[this.prefix.length - 1] + this.overrides[k] - this.def);
  }

  setSize(i: number, px: number) {
    this.overrides[i] = px;
    this.rebuild();
  }

  size(i: number): number {
    return this.overrides[i] ?? this.def;
  }

  /** Pixel offset of the start of item i. */
  offset(i: number): number {
    let lo = 0;
    let hi = this.keys.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (this.keys[mid] < i) lo = mid + 1;
      else hi = mid;
    }
    return i * this.def + this.prefix[lo];
  }

  get total(): number {
    return this.offset(this.count);
  }

  /** Index of the item containing pixel offset px (clamped). */
  indexAt(px: number): number {
    let lo = 0;
    let hi = this.count - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.offset(mid) <= px) lo = mid;
      else hi = mid - 1;
    }
    return Math.max(0, lo);
  }
}

// ---------------------------------------------------------------------------

export interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export interface GridHost {
  cell(r: number, c: number): CellData | null | undefined;
  ensureRows(from: number, to: number): void;
  readOnly(): boolean;
  onSelectionChange(): void;
  onCommit(cells: CellInput[]): void;
  onEditTextChange(text: string | undefined): void;
  onContextMenu(e: MouseEvent, area: 'cell' | 'row' | 'col'): void;
  /** Ctrl/Cmd + wheel or pinch: multiply the zoom by this factor. */
  onZoomGesture(factor: number): void;
  /** A row/column resize finished. px = null resets to the default size. */
  onResize(axis: Axis2, indices: number[], px: number | null): void;
}

export type Axis2 = 'row' | 'col';

/** View-only display settings for a sheet (never saved to the file). */
export interface SheetView {
  zoom: number;
  frozenRows: number;
  frozenCols: number;
  hiddenRows: Set<number>;
  hiddenCols: Set<number>;
}

interface Pane {
  from: number;
  to: number; // exclusive
  pos: number; // px position in viewport
  len: number; // px length in viewport
  origin: number; // axis offset at the pane's leading edge
  first: number; // first visible index
  last: number; // last visible index (inclusive)
}

const HEADER_H = 22;
/** Rebuild a pane's layer once it has moved this far, keeping coordinates small. */
const REBASE_PX = 1_000_000;
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
const EXTRA_ROWS = 100;
const EXTRA_COLS = 10;
const CELL_PAD = 8;
const BASE_FONT_PX = 13;
const DOUBLE_CLICK_MS = 500;

const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string) => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  return e;
};

export class Grid {
  readonly scroller = el('div', 'scroller');
  private readonly sizer = el('div', 'sizer');
  private readonly viewport = el('div', 'viewport');
  private readonly corner = el('div', 'corner');
  private readonly colHeads = [el('div', 'box colhead'), el('div', 'box colhead')];
  private readonly rowHeads = [el('div', 'box rowhead'), el('div', 'box rowhead')];
  private readonly bodies = [
    [el('div', 'box body'), el('div', 'box body')],
    [el('div', 'box body'), el('div', 'box body')],
  ]; // [yPane][xPane]
  private readonly editor = el('textarea', 'cell-editor');
  private readonly freezeV = el('div', 'freeze freeze-v');
  private readonly freezeH = el('div', 'freeze freeze-h');

  info!: SheetInfo;
  rows = new Axis(1, 20, {});
  cols = new Axis(1, 64, {});
  private headerW = 40;
  private merges: Merge[] = [];
  private mergeAt = new Map<number, Merge>(); // key(r,c) for every covered cell

  anchor = { r: 0, c: 0 };
  active = { r: 0, c: 0 };
  sel: Range = { r1: 0, c1: 0, r2: 0, c2: 0 };

  /** Edit session state; `typed` = started by typing (arrows commit). */
  private editing: { r: number; c: number; original: string; typed: boolean } | null = null;
  private frame = 0;
  private measureCtx = document.createElement('canvas').getContext('2d')!;
  private fontFamily = 'sans-serif';
  view: SheetView = { zoom: 1, frozenRows: 0, frozenCols: 0, hiddenRows: new Set(), hiddenCols: new Set() };
  private lastDown: { t: number; x: number; y: number; area: string } | null = null;
  /** Focusing this element (the formula bar) does not end an in-cell edit. */
  keepEditingOnBlurTo: HTMLElement | null = null;
  /** View-only sizes (for formats that can't store them), per sheet name. */
  private localSizes = { row: new Map<string, Record<number, number>>(), col: new Map<string, Record<number, number>>() };

  constructor(
    parent: HTMLElement,
    private readonly host: GridHost,
  ) {
    this.scroller.tabIndex = 0;
    this.viewport.append(
      ...this.bodies.flat(),
      ...this.rowHeads,
      ...this.colHeads,
      this.corner,
      this.freezeV,
      this.freezeH,
      this.editor,
    );
    this.sizer.append(this.viewport);
    this.scroller.append(this.sizer);
    parent.append(this.scroller);
    this.editor.spellcheck = false;
    this.editor.style.display = 'none';

    this.scroller.addEventListener('scroll', () => this.schedule(false));
    this.scroller.addEventListener(
      'wheel',
      (e) => {
        if (!e.ctrlKey && !e.metaKey) return;
        e.preventDefault();
        this.host.onZoomGesture(Math.exp(-e.deltaY * 0.01));
      },
      { passive: false },
    );
    new ResizeObserver(() => this.schedule(false)).observe(this.scroller);
    // Canvas colours come from CSS variables: repaint when VS Code changes theme.
    const repaint = new MutationObserver(() => this.schedule());
    repaint.observe(document.documentElement, { attributes: true, attributeFilter: ['style', 'class'] });
    repaint.observe(document.body, { attributes: true, attributeFilter: ['class'] });
    this.scroller.addEventListener('keydown', (e) => this.onKey(e));
    this.viewport.addEventListener('mousedown', (e) => this.onMouseDown(e));
    this.viewport.addEventListener('contextmenu', (e) => e.preventDefault());
    this.viewport.addEventListener('mousemove', (e) => this.onHover(e));
    this.editor.addEventListener('keydown', (e) => this.onEditorKey(e));
    this.editor.addEventListener('input', () => {
      this.autosizeEditor();
      this.host.onEditTextChange(this.editor.value);
    });
    this.editor.addEventListener('blur', (e) => {
      if (this.editing && e.relatedTarget !== this.keepEditingOnBlurTo) this.commit();
    });
  }

  // -------------------------------------------------------------------------
  // Sheet setup

  setSheet(info: SheetInfo, keepPosition: boolean, view?: SheetView) {
    const prevName = this.info?.name;
    const prevZoom = this.view.zoom;
    this.info = info;
    if (view) this.view = view;
    this.buildAxes();
    this.merges = info.merges;
    this.mergeAt.clear();
    for (const m of this.merges) {
      for (let r = m[0]; r <= m[2]; r++) for (let c = m[1]; c <= m[3]; c++) this.mergeAt.set(key(r, c), m);
    }
    this.fontFamily = getComputedStyle(this.scroller).fontFamily || this.fontFamily;
    this.scroller.style.setProperty('--z', String(this.z));
    this.scroller.classList.toggle('no-grid', !info.gridlines);
    if (!keepPosition || prevName === undefined) {
      this.scroller.scrollTop = 0;
      this.scroller.scrollLeft = 0;
      this.select(0, 0, 0, 0);
    } else {
      if (prevName === info.name && prevZoom !== this.view.zoom) {
        // Keep roughly the same content in view while zooming.
        const k = this.view.zoom / prevZoom;
        this.scroller.scrollTop *= k;
        this.scroller.scrollLeft *= k;
      }
      this.select(this.anchor.r, this.anchor.c, this.active.r, this.active.c);
    }
    this.schedule();
  }

  /**
   * Size multiplier on top of the sheet zoom: 0.75 reproduces Excel for Mac, which
   * draws one point as one pixel (Windows Excel, and the file's sizes, use 4/3 px).
   */
  private scale = 1;
  /** Effective zoom for drawing: sheet zoom × platform scale. */
  private get z() {
    return this.view.zoom * this.scale;
  }

  setScale(scale: number) {
    if (scale === this.scale || !(scale > 0)) return;
    const k = scale / this.scale;
    this.scale = scale;
    if (!this.info) return;
    this.buildAxes();
    this.scroller.style.setProperty('--z', String(this.z));
    this.scroller.scrollTop *= k;
    this.scroller.scrollLeft *= k;
    this.schedule();
  }

  get frozenRows() {
    return Math.min(this.view.frozenRows, this.rows.count);
  }
  get frozenCols() {
    return Math.min(this.view.frozenCols, this.cols.count);
  }

  /** Build row/column axes from the sheet, local sizes, hidden lines and zoom. */
  private buildAxes() {
    const info = this.info;
    const z = this.z;
    const rowCount = Math.min(MAX_ROWS, Math.max(info.rowCount + EXTRA_ROWS, 200));
    const colCount = Math.min(MAX_COLS, Math.max(info.colCount + EXTRA_COLS, 26));
    const scaled = (base: Record<number, number>, local: Record<number, number> | undefined, hidden: Set<number>) => {
      const out: Record<number, number> = {};
      for (const [k, v] of Object.entries({ ...base, ...(local ?? {}) })) out[Number(k)] = Math.round(v * z);
      for (const h of hidden) out[h] = 0;
      return out;
    };
    this.rows = new Axis(rowCount, Math.round(info.defaultRowHeight * z), scaled(info.rowHeights, this.localSizes.row.get(info.name), this.view.hiddenRows));
    this.cols = new Axis(colCount, Math.round(info.defaultColWidth * z), scaled(info.colWidths, this.localSizes.col.get(info.name), this.view.hiddenCols));
    this.headerW = Math.max(40, String(rowCount).length * 8 + 16);
  }

  /** Header label size: matches the CSS clamp(8px, 11px × zoom, 11px). */
  private headerFontPx() {
    return Math.min(11, Math.max(8, 11 * this.z));
  }

  /** CSS font for measuring a cell's text at the current zoom. */
  private fontFor(d: CellData | null | undefined): string {
    const s = d?.s;
    const px = (s?.size ? (s.size * 4) / 3 : BASE_FONT_PX) * this.z;
    return `${s?.i ? 'italic ' : ''}${s?.b ? 'bold ' : ''}${px}px ${this.fontFamily}`;
  }

  /**
   * Redraws on the next frame. `contentChanged: false` is for scrolling, resizing
   * the viewport and selection changes, which keep the drawn cells; anything else
   * (data, sizes, styles) rebuilds them.
   */
  schedule(contentChanged = true) {
    if (contentChanged) this.contentGen++;
    if (!this.frame) this.frame = requestAnimationFrame(() => this.render());
  }

  /** Bumped whenever drawn cells must be rebuilt. */
  private contentGen = 0;
  private frameStamp = 0;
  private readonly paneState = new WeakMap<
    HTMLElement,
    {
      canvas: HTMLCanvasElement;
      layer: HTMLElement;
      overlay: HTMLElement;
      items: Map<string, { el: HTMLElement; spillTo: number; stamp: number }>;
      gen: number;
      baseX: number;
      baseY: number;
    }
  >();

  focus() {
    if (!this.editing) this.scroller.focus({ preventScroll: true });
  }

  // -------------------------------------------------------------------------
  // Geometry

  private panes(): { x: Pane[]; y: Pane[] } {
    const vw = this.scroller.clientWidth;
    const vh = this.scroller.clientHeight;
    const fc = this.frozenCols;
    const fr = this.frozenRows;
    const FW = this.cols.offset(fc);
    const FH = this.rows.offset(fr);
    const make = (axis: Axis, from: number, to: number, pos: number, len: number, origin: number): Pane => {
      const first = Math.max(from, axis.indexAt(origin));
      const last = Math.min(to - 1, axis.indexAt(origin + Math.max(0, len)));
      return { from, to, pos, len: Math.max(0, len), origin, first, last };
    };
    return {
      x: [
        make(this.cols, 0, fc, this.headerW, FW, 0),
        make(this.cols, fc, this.cols.count, this.headerW + FW, vw - this.headerW - FW, FW + this.scroller.scrollLeft),
      ],
      y: [
        make(this.rows, 0, fr, HEADER_H, FH, 0),
        make(this.rows, fr, this.rows.count, HEADER_H + FH, vh - HEADER_H - FH, FH + this.scroller.scrollTop),
      ],
    };
  }

  /** Viewport rect of a cell range, or null if it's not on screen. */
  private rectOf(r1: number, c1: number, r2: number, c2: number) {
    const { x, y } = this.panes();
    const xp = x.find((p) => c1 >= p.from && c1 < p.to);
    const yp = y.find((p) => r1 >= p.from && r1 < p.to);
    if (!xp || !yp) return null;
    return {
      left: xp.pos + this.cols.offset(c1) - xp.origin,
      top: yp.pos + this.rows.offset(r1) - yp.origin,
      width: this.cols.offset(c2 + 1) - this.cols.offset(c1),
      height: this.rows.offset(r2 + 1) - this.rows.offset(r1),
    };
  }

  private hit(clientX: number, clientY: number): { r: number; c: number; area: 'cell' | 'row' | 'col' | 'corner' } {
    const b = this.viewport.getBoundingClientRect();
    const px = clientX - b.left;
    const py = clientY - b.top;
    const { x, y } = this.panes();
    const pick = (axis: Axis, panes: Pane[], v: number) => {
      const p = v < panes[1].pos ? panes[0] : panes[1];
      return Math.min(axis.count - 1, Math.max(p.from, axis.indexAt(v - p.pos + p.origin)));
    };
    const c = pick(this.cols, x, Math.max(px, this.headerW));
    const r = pick(this.rows, y, Math.max(py, HEADER_H));
    const area = px < this.headerW ? (py < HEADER_H ? 'corner' : 'row') : py < HEADER_H ? 'col' : 'cell';
    return { r, c, area };
  }

  // -------------------------------------------------------------------------
  // Rendering

  private render() {
    this.frame = 0;
    if (!this.info) return;
    const vw = this.scroller.clientWidth;
    const vh = this.scroller.clientHeight;
    this.sizer.style.width = `${this.headerW + this.cols.total}px`;
    this.sizer.style.height = `${HEADER_H + this.rows.total}px`;
    this.viewport.style.width = `${vw}px`;
    this.viewport.style.height = `${vh}px`;

    const { x, y } = this.panes();
    this.host.ensureRows(Math.min(y[0].first, y[1].first), y[1].last + 1);

    place(this.corner, 0, 0, this.headerW, HEADER_H);
    this.corner.classList.toggle('all', this.sel.r1 === 0 && this.sel.c1 === 0 && this.sel.r2 >= this.rows.count - 1 && this.sel.c2 >= this.cols.count - 1);

    for (let i = 0; i < 2; i++) {
      this.renderColHead(this.colHeads[i], x[i]);
      this.renderRowHead(this.rowHeads[i], y[i]);
      for (let j = 0; j < 2; j++) this.renderBody(this.bodies[i][j], x[j], y[i]);
    }
    // Frozen-pane dividers.
    this.freezeV.hidden = x[0].len <= 0;
    this.freezeH.hidden = y[0].len <= 0;
    place(this.freezeV, x[1].pos - 1, 0, 1, vh);
    place(this.freezeH, 0, y[1].pos - 1, vw, 1);
    this.positionEditor();
  }

  private renderColHead(box: HTMLElement, p: Pane) {
    place(box, p.pos, 0, p.len, HEADER_H);
    const frag = document.createDocumentFragment();
    if (p.len > 0) {
      const fs = this.headerFontPx();
      /** Right edge of the last label drawn, so overflowing labels never overlap. */
      let lastRight = -Infinity;
      for (let c = p.first; c <= p.last; c++) {
        const w = this.cols.size(c);
        if (!w) continue;
        const d = el('div', 'hcell');
        const left = this.cols.offset(c) - p.origin;
        place(d, left, 0, w, HEADER_H);
        const name = colName(c);
        const need = name.length * fs * 0.62 + 4;
        if (need <= w) {
          d.textContent = name;
          lastRight = left + w;
        } else {
          // Too narrow: like a chart axis, label every few columns at a readable size,
          // centred on its column and spilling over the unlabelled neighbours.
          const l = left + w / 2 - need / 2;
          if (l >= lastRight + 2) {
            d.textContent = name;
            d.classList.add('overflow');
            lastRight = l + need;
          }
        }
        if (c >= this.sel.c1 && c <= this.sel.c2) d.classList.add('on');
        if (c > 0 && this.cols.size(c - 1) === 0) d.classList.add('after-hidden');
        frag.append(d);
      }
    }
    box.replaceChildren(frag);
  }

  private renderRowHead(box: HTMLElement, p: Pane) {
    place(box, 0, p.pos, this.headerW, p.len);
    const frag = document.createDocumentFragment();
    let lastBottom = -Infinity;
    if (p.len > 0) {
      for (let r = p.first; r <= p.last; r++) {
        const h = this.rows.size(r);
        if (!h) continue;
        const d = el('div', 'hcell');
        place(d, 0, this.rows.offset(r) - p.origin, this.headerW, h);
        const top = this.rows.offset(r) - p.origin;
        const need = this.headerFontPx() + 2;
        if (h >= need - 2) {
          d.textContent = String(r + 1);
          lastBottom = top + h;
        } else if (top + h / 2 - need / 2 >= lastBottom + 1) {
          // Too short: label every few rows, centred and spilling over unlabelled neighbours.
          d.textContent = String(r + 1);
          d.classList.add('overflow');
          lastBottom = top + h / 2 + need / 2;
        }
        if (r >= this.sel.r1 && r <= this.sel.r2) d.classList.add('on');
        if (r > 0 && this.rows.size(r - 1) === 0) d.classList.add('after-hidden');
        frag.append(d);
      }
    }
    box.replaceChildren(frag);
  }

  /**
   * Draws one pane of cells. Fills, patterns, borders and gridlines are painted
   * on a canvas each frame. Only cells with text get DOM elements; those are kept
   * between frames in sheet coordinates on a layer moved with a transform, so
   * scrolling only creates the text that comes into view. Everything is rebuilt
   * when the content changes (see `schedule`).
   */
  private renderBody(box: HTMLElement, xp: Pane, yp: Pane) {
    place(box, xp.pos, yp.pos, xp.len, yp.len);
    let st = this.paneState.get(box);
    if (!st) {
      const canvas = el('canvas', 'paint') as HTMLCanvasElement;
      st = { canvas, layer: el('div', 'layer'), overlay: el('div', 'overlay'), items: new Map(), gen: -1, baseX: 0, baseY: 0 };
      box.replaceChildren(canvas, st.layer, st.overlay);
      this.paneState.set(box, st);
    }
    if (xp.len <= 0 || yp.len <= 0) {
      st.overlay.replaceChildren();
      return;
    }
    // Rebuild on content change, or rebase when far from the base so positions stay small.
    if (st.gen !== this.contentGen || Math.abs(xp.origin - st.baseX) > REBASE_PX || Math.abs(yp.origin - st.baseY) > REBASE_PX) {
      st.items.clear();
      st.layer.replaceChildren();
      st.gen = this.contentGen;
      st.baseX = xp.origin;
      st.baseY = yp.origin;
    }
    const { items, layer, baseX, baseY } = st;
    layer.style.transform = `translate(${baseX - xp.origin}px, ${baseY - yp.origin}px)`;
    const stamp = ++this.frameStamp;
    const added = document.createDocumentFragment();
    const drawnMerges = new Set<Merge>();
    /** Spilled text spans [r, c1, c2], so the canvas can drop the gridlines under them. */
    const spans: [number, number, number][] = [];

    for (let r = yp.first; r <= yp.last; r++) {
      const h = this.rows.size(r);
      if (!h) continue;
      const top = this.rows.offset(r) - baseY;
      let skipUntil = -1;
      for (let c = xp.first; c <= xp.last; c++) {
        const w = this.cols.size(c);
        if (!w) continue;
        const m = this.mergeAt.get(key(r, c));
        if (m) {
          if (drawnMerges.has(m)) continue;
          drawnMerges.add(m);
          const mk = `m${m[0]},${m[1]}`;
          const have = items.get(mk);
          if (have) {
            have.stamp = stamp;
            continue;
          }
          const md = this.host.cell(m[0], m[1]);
          if (!md?.v) continue;
          const left = this.cols.offset(m[1]) - baseX;
          const t = this.rows.offset(m[0]) - baseY;
          const mw = this.cols.offset(m[3] + 1) - this.cols.offset(m[1]);
          const mh = this.rows.offset(m[2] + 1) - this.rows.offset(m[0]);
          const d = this.cellEl(md, left, t, mw, mh, true);
          items.set(mk, { el: d, spillTo: -1, stamp });
          added.append(d);
          continue;
        }
        if (c <= skipUntil) continue; // under spilled text
        const k = `${r},${c}`;
        const have = items.get(k);
        if (have) {
          have.stamp = stamp;
          if (have.spillTo > c) {
            skipUntil = have.spillTo;
            spans.push([r, c, have.spillTo]);
          }
          continue;
        }
        const data = this.host.cell(r, c);
        if (!data?.v) continue;
        const d = this.cellEl(data, this.cols.offset(c) - baseX, top, w, h, false);
        let spillTo = -1;
        const to = this.spill(data, r, c, w, xp);
        if (to > c) {
          d.style.width = `${this.cols.offset(to + 1) - this.cols.offset(c)}px`;
          d.classList.add('spill');
          spillTo = skipUntil = to;
          spans.push([r, c, to]);
        }
        items.set(k, { el: d, spillTo, stamp });
        added.append(d);
      }
    }
    // Drop what scrolled out of view.
    for (const [k, it] of items) {
      if (it.stamp !== stamp) {
        it.el.remove();
        items.delete(k);
      }
    }
    layer.append(added);
    this.paint(st.canvas, xp, yp, spans);

    // Selection overlay, redrawn every frame (two elements).
    const ov = document.createDocumentFragment();
    const s = this.sel;
    const r1 = Math.max(s.r1, yp.from);
    const r2 = Math.min(s.r2, yp.to - 1);
    const c1 = Math.max(s.c1, xp.from);
    const c2 = Math.min(s.c2, xp.to - 1);
    if (r1 <= r2 && c1 <= c2) {
      const o = el('div', 'sel');
      place(
        o,
        this.cols.offset(c1) - xp.origin,
        this.rows.offset(r1) - yp.origin,
        this.cols.offset(c2 + 1) - this.cols.offset(c1),
        this.rows.offset(r2 + 1) - this.rows.offset(r1),
      );
      if (s.r1 === s.r2 && s.c1 === s.c2) o.classList.add('single');
      ov.append(o);
    }
    const a = this.activeRange();
    if (a.r1 >= yp.from && a.r1 < yp.to && a.c1 >= xp.from && a.c1 < xp.to) {
      const o = el('div', 'active');
      place(
        o,
        this.cols.offset(a.c1) - xp.origin,
        this.rows.offset(a.r1) - yp.origin,
        this.cols.offset(a.c2 + 1) - this.cols.offset(a.c1),
        this.rows.offset(a.r2 + 1) - this.rows.offset(a.r1),
      );
      ov.append(o);
    }
    st.overlay.replaceChildren(ov);
  }

  /**
   * Paints a pane's backgrounds: gridlines, fills and patterns, then borders.
   * Shapes are batched by colour so even a zoomed-out sheet is a handful of draws.
   */
  private paint(canvas: HTMLCanvasElement, xp: Pane, yp: Pane, spans: [number, number, number][]) {
    const dpr = window.devicePixelRatio || 1;
    const W = Math.ceil(xp.len * dpr);
    const H = Math.ceil(yp.len * dpr);
    if (canvas.width !== W || canvas.height !== H) {
      canvas.width = W;
      canvas.height = H;
      canvas.style.width = `${xp.len}px`;
      canvas.style.height = `${yp.len}px`;
    }
    const ctx = canvas.getContext('2d')!;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    const css = getComputedStyle(this.scroller);
    const cellBg = css.getPropertyValue('--cell-bg').trim() || '#fff';
    const cellFg = css.getPropertyValue('--cell-fg').trim() || '#000';
    ctx.fillStyle = cellBg;
    ctx.fillRect(0, 0, xp.len, yp.len);

    const X = (c: number) => this.cols.offset(c) - xp.origin;
    const Y = (r: number) => this.rows.offset(r) - yp.origin;
    const right = X(xp.last + 1);
    const bottom = Y(yp.last + 1);

    // Gridlines, inside each cell's right/bottom edge (covered by fills, as in Excel).
    if (this.info.gridlines && !document.body.classList.contains('no-gridlines')) {
      ctx.fillStyle = css.getPropertyValue('--cell-grid').trim() || '#ddd';
      ctx.beginPath();
      for (let c = xp.first; c <= xp.last; c++) if (this.cols.size(c)) ctx.rect(X(c + 1) - 1, 0, 1, bottom);
      for (let r = yp.first; r <= yp.last; r++) if (this.rows.size(r)) ctx.rect(0, Y(r + 1) - 1, right, 1);
      ctx.fill();
    }

    const fills = new Map<string, number[]>(); // colour or pattern key → x,y,w,h…
    const add = (k: string, x: number, y: number, w: number, h: number) => {
      let a = fills.get(k);
      if (!a) fills.set(k, (a = []));
      a.push(x, y, w, h);
    };
    const borders: [NonNullable<CellStyle['bd']>, number, number, number, number][] = [];
    const drawnMerges = new Set<Merge>();
    const styleAt = (r: number, c: number) => {
      const raw = this.host.cell(r, c);
      return raw ? raw.s : (this.info.rowStyles[r] ?? this.info.colStyles[c]);
    };
    for (let r = yp.first; r <= yp.last; r++) {
      const h = this.rows.size(r);
      if (!h) continue;
      const y = Y(r);
      for (let c = xp.first; c <= xp.last; c++) {
        const w = this.cols.size(c);
        if (!w) continue;
        const m = this.mergeAt.get(key(r, c));
        if (m) {
          if (drawnMerges.has(m)) continue;
          drawnMerges.add(m);
          const mx = X(m[1]);
          const my = Y(m[0]);
          const mw = this.cols.offset(m[3] + 1) - this.cols.offset(m[1]);
          const mh = this.rows.offset(m[2] + 1) - this.rows.offset(m[0]);
          const s = styleAt(m[0], m[1]);
          // A merge hides the gridlines inside it.
          add(s?.bg ? fillKey(s) : cellBg, mx, my, mw - 1, mh - 1);
          if (s?.bg) add(fillKey(s), mx + mw - 1, my, 1, mh), add(fillKey(s), mx, my + mh - 1, mw - 1, 1);
          // As in Excel: top/left edges from the top-left cell, right from the
          // top-right cell, bottom from the bottom-left cell.
          const tl = s?.bd;
          const bd: NonNullable<CellStyle['bd']> = [tl?.[0] ?? null, styleAt(m[0], m[3])?.bd?.[1] ?? null, styleAt(m[2], m[1])?.bd?.[2] ?? null, tl?.[3] ?? null];
          if (bd.some(Boolean)) borders.push([bd, mx, my, mw, mh]);
          continue;
        }
        const s = styleAt(r, c);
        if (!s) continue;
        const x = X(c);
        if (s.bg) add(fillKey(s), x, y, w, h);
        if (s.bd) borders.push([s.bd, x, y, w, h]);
      }
    }
    // Spilled text runs over the gridlines between the cells it covers.
    for (const [r, c1, c2] of spans) {
      const y = Y(r);
      const h = this.rows.size(r);
      for (let c = c1; c < c2; c++) {
        if (styleAt(r, c)?.bg || styleAt(r, c + 1)?.bg) continue;
        add(cellBg, X(c + 1) - 1, y, 1, h - 1);
      }
    }
    for (const [k, rects] of fills) {
      ctx.fillStyle = fillStyleFor(ctx, k);
      ctx.beginPath();
      for (let i = 0; i < rects.length; i += 4) ctx.rect(rects[i], rects[i + 1], rects[i + 2], rects[i + 3]);
      ctx.fill();
    }
    if (borders.length) paintBorders(ctx, borders, cellFg);
  }

  private cellEl(data: CellData | null | undefined, left: number, top: number, w: number, h: number, merged: boolean) {
    const d = el('div', 'c');
    place(d, left, top, w, h);
    if (merged) d.classList.add('merged');
    if (!data) return d;
    const span = el('span');
    span.textContent = data.v;
    d.append(span);
    const st = d.style;
    const s = data.s;
    let align = s?.align ?? (data.k === 'n' || data.k === 'd' ? 'right' : data.k === 'b' || data.k === 'e' ? 'center' : 'left');
    if (data.pending) {
      d.classList.add('pending');
      d.title = 'Formula will be calculated when the file is opened in Excel';
      align = 'left';
    }
    d.classList.add(`a-${align}`);
    if (s) {
      if (s.valign) d.classList.add(`v-${s.valign}`);
      if (s.wrap) d.classList.add('wrap');
      if (s.b) st.fontWeight = 'bold';
      if (s.i) st.fontStyle = 'italic';
      if (s.u || s.st) st.textDecoration = [s.u && 'underline', s.st && 'line-through'].filter(Boolean).join(' ');
      if (s.color) st.color = s.color;
      if (s.size) st.fontSize = `${Math.round(((s.size * 4) / 3) * this.z)}px`;
    }
    if (data.k === 'e') d.classList.add('err');
    return d;
  }

  /** Last column a left-aligned text cell can overflow into (Excel-style spill). */
  private spill(data: CellData, r: number, c: number, w: number, xp: Pane): number {
    if (data.k !== 's' || data.s?.wrap || (data.s?.align && data.s.align !== 'left') || !data.v) return c;
    // Cheap early exit when the text surely fits (no glyph is wider than ~0.75em).
    const fontPx = (data.s?.size ? (data.s.size * 4) / 3 : BASE_FONT_PX) * this.z;
    if (data.v.length * fontPx * 0.75 < w - CELL_PAD) return c;
    this.measureCtx.font = this.fontFor(data);
    const need = this.measureCtx.measureText(data.v).width + CELL_PAD;
    let total = w;
    let end = c;
    while (total < need && end + 1 < xp.to && end - c < 30) {
      const next = end + 1;
      const n = this.host.cell(r, next);
      // Text overflows into cells without a value (even formatted ones), like Excel.
      if (this.mergeAt.has(key(r, next)) || n === undefined || n?.v) break;
      total += this.cols.size(next);
      end = next;
    }
    return end;
  }

  // -------------------------------------------------------------------------
  // Selection

  private mergeOf(r: number, c: number): Merge | undefined {
    return this.mergeAt.get(key(r, c));
  }

  private activeRange(): Range {
    const m = this.mergeOf(this.active.r, this.active.c);
    return m ? { r1: m[0], c1: m[1], r2: m[2], c2: m[3] } : { r1: this.active.r, c1: this.active.c, r2: this.active.r, c2: this.active.c };
  }

  select(ar: number, ac: number, r: number, c: number) {
    const clampR = (v: number) => Math.max(0, Math.min(this.rows.count - 1, v));
    const clampC = (v: number) => Math.max(0, Math.min(this.cols.count - 1, v));
    this.anchor = { r: clampR(ar), c: clampC(ac) };
    this.active = { r: clampR(r), c: clampC(c) };
    const sel: Range = {
      r1: Math.min(this.anchor.r, this.active.r),
      r2: Math.max(this.anchor.r, this.active.r),
      c1: Math.min(this.anchor.c, this.active.c),
      c2: Math.max(this.anchor.c, this.active.c),
    };
    // Grow the selection until it fully contains every merge it touches —
    // except for whole rows/columns, which Excel never widens for merges.
    const wholeLines = (sel.r1 === 0 && sel.r2 >= this.rows.count - 1) || (sel.c1 === 0 && sel.c2 >= this.cols.count - 1);
    for (let changed = !wholeLines; changed; ) {
      changed = false;
      for (const m of this.merges) {
        if (m[0] > sel.r2 || m[2] < sel.r1 || m[1] > sel.c2 || m[3] < sel.c1) continue;
        if (m[0] < sel.r1 || m[2] > sel.r2 || m[1] < sel.c1 || m[3] > sel.c2) {
          sel.r1 = Math.min(sel.r1, m[0]);
          sel.r2 = Math.max(sel.r2, m[2]);
          sel.c1 = Math.min(sel.c1, m[1]);
          sel.c2 = Math.max(sel.c2, m[3]);
          changed = true;
        }
      }
    }
    this.sel = sel;
    this.host.onSelectionChange();
    this.schedule(false);
  }

  selectAll() {
    this.select(this.rows.count - 1, this.cols.count - 1, 0, 0);
  }

  /** Move the active cell; with `extend`, grow the selection instead. */
  private move(dr: number, dc: number, extend: boolean) {
    const from = extend ? { ...this.active } : this.active;
    const m = this.mergeOf(from.r, from.c);
    let r = from.r;
    let c = from.c;
    if (m && !extend) {
      if (dr > 0) r = m[2];
      if (dc > 0) c = m[3];
      if (dr < 0) r = m[0];
      if (dc < 0) c = m[1];
    }
    r += dr;
    c += dc;
    // Skip hidden rows/cols.
    while (dr && r > 0 && r < this.rows.count - 1 && this.rows.size(r) === 0) r += Math.sign(dr);
    while (dc && c > 0 && c < this.cols.count - 1 && this.cols.size(c) === 0) c += Math.sign(dc);
    if (extend) this.select(this.anchor.r, this.anchor.c, r, c);
    else {
      const nm = this.mergeOf(r, c);
      if (nm) [r, c] = [nm[0], nm[1]];
      this.select(r, c, r, c);
    }
    this.scrollIntoView(this.active.r, this.active.c);
  }

  /** Ctrl+Arrow: jump to the edge of the current data region. */
  private jump(dr: number, dc: number, extend: boolean) {
    const filled = (r: number, c: number) => !!this.host.cell(r, c)?.v;
    const maxR = Math.max(0, this.info.rowCount - 1);
    const maxC = Math.max(0, this.info.colCount - 1);
    let { r, c } = this.active;
    const inBounds = (rr: number, cc: number) => rr >= 0 && cc >= 0 && rr <= maxR && cc <= maxC;
    const next = () => [r + dr, c + dc] as const;
    if (inBounds(...next()) && filled(r, c) && filled(...next())) {
      while (inBounds(...next()) && filled(...next()) && this.host.cell(...next()) !== undefined) [r, c] = next();
    } else {
      [r, c] = next();
      while (inBounds(r, c) && !filled(r, c) && this.host.cell(r, c) !== undefined) [r, c] = [r + dr, c + dc];
      if (!inBounds(r, c)) {
        r = dr > 0 ? maxR : dr < 0 ? 0 : r;
        c = dc > 0 ? maxC : dc < 0 ? 0 : c;
      }
    }
    if (extend) this.select(this.anchor.r, this.anchor.c, r, c);
    else this.select(r, c, r, c);
    this.scrollIntoView(r, c);
  }

  scrollIntoView(r: number, c: number) {
    const fr = this.frozenRows;
    const fc = this.frozenCols;
    const bodyH = this.scroller.clientHeight - HEADER_H - this.rows.offset(fr);
    const bodyW = this.scroller.clientWidth - this.headerW - this.cols.offset(fc);
    if (r >= fr) {
      const y = this.rows.offset(r) - this.rows.offset(fr);
      const h = this.rows.size(r);
      if (y < this.scroller.scrollTop) this.scroller.scrollTop = y;
      else if (y + h > this.scroller.scrollTop + bodyH) this.scroller.scrollTop = y + h - bodyH;
    }
    if (c >= fc) {
      const x = this.cols.offset(c) - this.cols.offset(fc);
      const w = this.cols.size(c);
      if (x < this.scroller.scrollLeft) this.scroller.scrollLeft = x;
      else if (x + w > this.scroller.scrollLeft + bodyW) this.scroller.scrollLeft = Math.min(x, x + w - bodyW);
    }
    this.schedule(false);
  }

  private visibleRows(): number {
    const { y } = this.panes();
    return Math.max(1, y[1].last - y[1].first);
  }

  // -------------------------------------------------------------------------
  // Mouse

  private onHover(e: MouseEvent) {
    if (e.buttons) return;
    const h = this.hit(e.clientX, e.clientY);
    let cursor = '';
    if (h.area === 'col' && this.resizeTarget('col', e.clientX, e.clientY) !== undefined) cursor = 'col-resize';
    if (h.area === 'row' && this.resizeTarget('row', e.clientX, e.clientY) !== undefined) cursor = 'row-resize';
    this.viewport.style.cursor = cursor;
  }

  /** Row/column whose trailing edge is under the pointer (for resizing). */
  private resizeTarget(axis: Axis2, clientX: number, clientY: number): number | undefined {
    const b = this.viewport.getBoundingClientRect();
    for (const d of [0, -5, 5]) {
      if (axis === 'col') {
        const { c } = this.hit(clientX + d, b.top + 5);
        const rect = this.rectOf(0, c, 0, c);
        if (rect && Math.abs(b.left + rect.left + rect.width - clientX) <= 4) return c;
      } else {
        const { r } = this.hit(b.left + 5, clientY + d);
        const rect = this.rectOf(r, 0, r, 0);
        if (rect && Math.abs(b.top + rect.top + rect.height - clientY) <= 3) return r;
      }
    }
    return undefined;
  }

  private onMouseDown(e: MouseEvent) {
    if (e.target === this.editor) return;
    if (this.editing) this.commit();
    e.preventDefault();
    this.scroller.focus({ preventScroll: true });
    const h = this.hit(e.clientX, e.clientY);

    // Detect double-clicks ourselves: the first click re-renders the cells under
    // the pointer, and the browser drops 'click'/'dblclick' when its target is replaced.
    if (e.button === 0) {
      const now = performance.now();
      const last = this.lastDown;
      const isDouble =
        !!last &&
        now - last.t < DOUBLE_CLICK_MS &&
        last.area === h.area &&
        Math.abs(e.clientX - last.x) <= 4 &&
        Math.abs(e.clientY - last.y) <= 4;
      this.lastDown = isDouble ? null : { t: now, x: e.clientX, y: e.clientY, area: h.area };
      if (isDouble && !e.shiftKey) return this.onDoubleClick(e, h.area);
    }

    if ((h.area === 'col' || h.area === 'row') && e.button === 0) {
      const i = this.resizeTarget(h.area, e.clientX, e.clientY);
      if (i !== undefined) return this.startResize(h.area, i, h.area === 'col' ? e.clientX : e.clientY);
    }

    const inSel = h.r >= this.sel.r1 && h.r <= this.sel.r2 && h.c >= this.sel.c1 && h.c <= this.sel.c2;
    const lastR = this.rows.count - 1;
    const lastC = this.cols.count - 1;
    const pick = (hr: number, hc: number, extend: boolean) => {
      if (h.area === 'corner') return this.selectAll();
      // Whole rows/cols: anchor at the far end so the active cell is the first one.
      if (h.area === 'row') return this.select(extend ? this.anchor.r : hr, lastC, hr, 0);
      if (h.area === 'col') return this.select(lastR, extend ? this.anchor.c : hc, 0, hc);
      if (extend) this.select(this.anchor.r, this.anchor.c, hr, hc);
      else this.select(hr, hc, hr, hc);
    };

    if (e.button === 2) {
      if (!inSel) pick(h.r, h.c, false);
      if (h.area !== 'corner') this.host.onContextMenu(e, h.area);
      return;
    }
    if (e.button !== 0) return;
    pick(h.r, h.c, e.shiftKey);
    if (h.area === 'corner') return;

    const area = h.area;
    const onMove = (ev: MouseEvent) => {
      const m = this.hit(ev.clientX, ev.clientY);
      if (area === 'row') this.select(this.anchor.r, lastC, m.r, 0);
      else if (area === 'col') this.select(lastR, this.anchor.c, 0, m.c);
      else this.select(this.anchor.r, this.anchor.c, m.r, m.c);
      this.autoScroll(ev);
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  }

  private autoScroll(e: MouseEvent) {
    const b = this.scroller.getBoundingClientRect();
    const step = 20;
    if (e.clientY > b.bottom - 10) this.scroller.scrollTop += step;
    else if (e.clientY < b.top + HEADER_H) this.scroller.scrollTop -= step;
    if (e.clientX > b.right - 10) this.scroller.scrollLeft += step;
    else if (e.clientX < b.left + this.headerW) this.scroller.scrollLeft -= step;
  }

  private axisOf(axis: Axis2) {
    return axis === 'col' ? this.cols : this.rows;
  }

  /** Resizing a header inside a whole-row/column selection resizes them all (like Excel). */
  private resizeIndices(axis: Axis2, i: number): number[] {
    const { r1, c1, r2, c2 } = this.sel;
    const whole =
      axis === 'col' ? r1 === 0 && r2 >= this.rows.count - 1 && i >= c1 && i <= c2 : c1 === 0 && c2 >= this.cols.count - 1 && i >= r1 && i <= r2;
    if (!whole) return [i];
    const [a, b] = axis === 'col' ? [c1, c2] : [r1, r2];
    if (b - a > 5000) return [i];
    return Array.from({ length: b - a + 1 }, (_, k) => a + k);
  }

  private startResize(axis: Axis2, i: number, start: number) {
    const ax = this.axisOf(axis);
    const startSize = ax.size(i);
    let size = startSize;
    const onMove = (ev: MouseEvent) => {
      size = Math.max(axis === 'col' ? 16 : 8, startSize + (axis === 'col' ? ev.clientX : ev.clientY) - start);
      ax.setSize(i, size);
      this.schedule();
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
      if (size !== startSize) this.host.onResize(axis, this.resizeIndices(axis, i), Math.round(size / this.z));
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  }

  /** Apply sizes locally only (formats that can't store them, e.g. CSV). */
  setLocalSize(axis: Axis2, indices: number[], px: number | null) {
    const store = this.localSizes[axis];
    const local = store.get(this.info.name) ?? {};
    const ax = this.axisOf(axis);
    for (const i of indices) {
      const v = px ?? (axis === 'col' ? this.info.defaultColWidth : this.info.defaultRowHeight);
      local[i] = v;
      ax.setSize(i, Math.round(v * this.z));
    }
    store.set(this.info.name, local);
    this.schedule();
  }

  private onDoubleClick(e: MouseEvent, area: 'cell' | 'row' | 'col' | 'corner') {
    const h = { area };
    if (h.area === 'col' || h.area === 'row') {
      const i = this.resizeTarget(h.area, e.clientX, e.clientY);
      if (i !== undefined) {
        // Columns: fit to content. Rows: back to the default height.
        if (h.area === 'col') this.host.onResize('col', this.resizeIndices('col', i), this.fitWidth(i));
        else this.host.onResize('row', this.resizeIndices('row', i), null);
        return;
      }
    }
    if (h.area === 'cell') this.startEdit();
  }

  /** Width that fits the widest loaded value in column c. */
  private fitWidth(c: number): number {
    const { y } = this.panes();
    let max = 30;
    for (let r = Math.min(y[0].first, y[1].first); r <= y[1].last; r++) {
      const d = this.host.cell(r, c);
      if (!d?.v) continue;
      this.measureCtx.font = this.fontFor(d);
      max = Math.max(max, this.measureCtx.measureText(d.v).width + CELL_PAD + 4);
    }
    // Stored unzoomed.
    return Math.min(600, Math.ceil(max / this.z));
  }

  // -------------------------------------------------------------------------
  // Keyboard

  private onKey(e: KeyboardEvent) {
    if (this.editing) return;
    const mod = e.ctrlKey || e.metaKey;
    const shift = e.shiftKey;
    const page = this.visibleRows();
    const handled = () => {
      e.preventDefault();
      e.stopPropagation();
    };
    switch (e.key) {
      case 'ArrowUp':
        handled();
        return mod ? this.jump(-1, 0, shift) : this.move(-1, 0, shift);
      case 'ArrowDown':
        handled();
        return mod ? this.jump(1, 0, shift) : this.move(1, 0, shift);
      case 'ArrowLeft':
        handled();
        return mod ? this.jump(0, -1, shift) : this.move(0, -1, shift);
      case 'ArrowRight':
        handled();
        return mod ? this.jump(0, 1, shift) : this.move(0, 1, shift);
      case 'Tab':
        handled();
        return this.move(0, shift ? -1 : 1, false);
      case 'Enter':
        handled();
        return this.move(shift ? -1 : 1, 0, false);
      case 'PageDown':
        handled();
        return this.move(page, 0, shift);
      case 'PageUp':
        handled();
        return this.move(-page, 0, shift);
      case 'Home':
        handled();
        if (mod) this.select(0, 0, 0, 0);
        else this.select(shift ? this.anchor.r : this.active.r, shift ? this.anchor.c : 0, this.active.r, 0);
        return this.scrollIntoView(this.active.r, this.active.c);
      case 'End':
        handled();
        if (mod) {
          const r = Math.max(0, this.info.rowCount - 1);
          const c = Math.max(0, this.info.colCount - 1);
          this.select(r, c, r, c);
          return this.scrollIntoView(r, c);
        }
        return;
      case 'F2':
        handled();
        return this.startEdit();
      case 'Delete':
      case 'Backspace':
        handled();
        return this.clearSelection();
      case 'Escape':
        return;
    }
    if (mod && e.key.toLowerCase() === 'a') {
      handled();
      return this.selectAll();
    }
    if (!mod && !e.altKey && e.key.length === 1) {
      handled();
      this.startEdit(e.key);
    }
  }

  clearSelection() {
    if (this.host.readOnly()) return;
    const { r1, c1, r2, c2 } = this.sel;
    const cells: CellInput[] = [];
    const lastR = Math.min(r2, this.info.rowCount - 1);
    const lastC = Math.min(c2, this.info.colCount - 1);
    for (let r = r1; r <= lastR; r++) {
      for (let c = c1; c <= lastC; c++) {
        const d = this.host.cell(r, c);
        // Unknown (unloaded) cells are cleared too, to be safe.
        if (d === undefined || d?.v || d?.e) cells.push({ r, c, input: '' });
        if (cells.length > 200_000) break;
      }
    }
    if (cells.length) this.host.onCommit(cells);
  }

  // -------------------------------------------------------------------------
  // In-cell editing

  get isEditing() {
    return !!this.editing;
  }

  ownsElement(e: EventTarget | null): boolean {
    return e instanceof Node && this.scroller.contains(e);
  }

  /** Text shown in the formula bar for the active cell. */
  activeText(): string {
    const a = this.activeRange();
    const d = this.host.cell(a.r1, a.c1);
    return d ? d.e ?? d.v : '';
  }

  startEdit(initial?: string) {
    if (this.host.readOnly()) return;
    const a = this.activeRange();
    const original = this.activeText();
    this.editing = { r: a.r1, c: a.c1, original, typed: initial !== undefined };
    this.scrollIntoView(a.r1, a.c1);
    this.editor.value = initial ?? original;
    this.editor.style.display = 'block';
    this.styleEditor();
    this.positionEditor();
    this.editor.focus();
    const end = this.editor.value.length;
    this.editor.setSelectionRange(end, end);
    this.host.onEditTextChange(this.editor.value);
  }

  /** Called by the formula bar to mirror its text into the editor. */
  setEditText(text: string) {
    if (!this.editing) {
      if (this.host.readOnly()) return;
      const a = this.activeRange();
      this.editing = { r: a.r1, c: a.c1, original: this.activeText(), typed: false };
      this.editor.style.display = 'block';
      this.styleEditor();
    }
    this.editor.value = text;
    this.positionEditor();
  }

  commit(moveR = 0, moveC = 0) {
    const ed = this.editing;
    if (!ed) return;
    this.editing = null;
    const value = this.editor.value;
    this.editor.style.display = 'none';
    if (value !== ed.original) this.host.onCommit([{ r: ed.r, c: ed.c, input: value }]);
    this.host.onEditTextChange(undefined);
    this.scroller.focus({ preventScroll: true });
    if (moveR || moveC) this.move(moveR, moveC, false);
    else this.schedule();
  }

  cancelEdit() {
    if (!this.editing) return;
    this.editing = null;
    this.editor.style.display = 'none';
    this.host.onEditTextChange(undefined);
    this.scroller.focus({ preventScroll: true });
    this.schedule();
  }

  private onEditorKey(e: KeyboardEvent) {
    const ed = this.editing;
    if (!ed) return;
    e.stopPropagation();
    if (e.key === 'Enter' && !e.altKey) {
      e.preventDefault();
      this.commit(e.shiftKey ? -1 : 1, 0);
    } else if (e.key === 'Enter' && e.altKey) {
      e.preventDefault();
      this.editor.setRangeText('\n', this.editor.selectionStart, this.editor.selectionEnd, 'end');
      this.editor.dispatchEvent(new Event('input'));
    } else if (e.key === 'Tab') {
      e.preventDefault();
      this.commit(0, e.shiftKey ? -1 : 1);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      this.cancelEdit();
    } else if (ed.typed && e.key.startsWith('Arrow')) {
      e.preventDefault();
      const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key]!;
      this.commit(d[0], d[1]);
    }
  }

  /** Gives the editor the edited cell's fill, text colour, font and alignment. */
  private styleEditor() {
    if (!this.editing) return;
    const s = this.host.cell(this.editing.r, this.editing.c)?.s;
    const st = this.editor.style;
    st.background = s?.bg ?? '';
    st.color = s?.color ?? '';
    st.fontWeight = s?.b ? 'bold' : '';
    st.fontStyle = s?.i ? 'italic' : '';
    st.textDecoration = [s?.u && 'underline', s?.st && 'line-through'].filter(Boolean).join(' ');
    st.fontSize = `${this.editorFontPx()}px`;
    st.textAlign = s?.align === 'center' || s?.align === 'right' ? s.align : '';
  }

  private editorFontPx() {
    const size = this.editing ? this.host.cell(this.editing.r, this.editing.c)?.s?.size : undefined;
    return (size ? (size * 4) / 3 : BASE_FONT_PX) * this.z;
  }

  private positionEditor() {
    if (!this.editing) return;
    const m = this.mergeOf(this.editing.r, this.editing.c);
    const rect = m
      ? this.rectOf(m[0], m[1], m[2], m[3])
      : this.rectOf(this.editing.r, this.editing.c, this.editing.r, this.editing.c);
    if (!rect) return;
    place(this.editor, rect.left, rect.top, rect.width, rect.height);
    this.editor.dataset.minW = String(rect.width);
    this.editor.dataset.minH = String(rect.height);
    this.autosizeEditor();
  }

  private autosizeEditor() {
    const minW = Number(this.editor.dataset.minW ?? 0);
    const minH = Number(this.editor.dataset.minH ?? 0);
    this.measureCtx.font = this.fontFor(this.editing && this.host.cell(this.editing.r, this.editing.c));
    const lines = this.editor.value.split('\n');
    const widest = Math.max(...lines.map((l) => this.measureCtx.measureText(l).width));
    const maxW = this.scroller.clientWidth - this.editor.offsetLeft - 4;
    this.editor.style.width = `${Math.max(minW, Math.min(maxW, widest + 16))}px`;
    this.editor.style.height = `${Math.max(minH, lines.length * this.editorFontPx() * 1.25 + 4)}px`;
  }
}

function key(r: number, c: number) {
  return r * 20_000 + c;
}

/** Batch key for a cell's fill: its colour, or pattern|fg|bg. */
function fillKey(s: CellStyle): string {
  return s.pat && s.pfg ? `${s.pat}|${s.pfg}|${s.bg}` : s.bg!;
}

const patternCache = new Map<string, CanvasPattern | string>();

/** Excel fill patterns as small tiles: rows of '#' (pattern colour) and '.' (background). */
const PATTERN_TILES: Record<string, string[]> = {
  gray0625: ['#...', '....', '....', '....'],
  gray125: ['#...', '....', '..#.', '....'],
  lightGray: ['#.', '..'],
  mediumGray: ['#.', '.#'],
  darkGray: ['##', '#.'],
  darkTrellis: ['##', '#.'],
  darkGrid: ['##', '#.'],
  darkHorizontal: ['####', '####', '....', '....'],
  lightHorizontal: ['####', '....', '....', '....'],
  darkVertical: ['##..', '##..', '##..', '##..'],
  lightVertical: ['#...', '#...', '#...', '#...'],
  darkDown: ['##..', '.##.', '..##', '#..#'],
  lightDown: ['#...', '.#..', '..#.', '...#'],
  darkUp: ['..##', '.##.', '##..', '#..#'],
  lightUp: ['...#', '..#.', '.#..', '#...'],
  lightGrid: ['####', '#...', '#...', '#...'],
  lightTrellis: ['#..#', '.##.', '.##.', '#..#'],
};

function fillStyleFor(ctx: CanvasRenderingContext2D, k: string): CanvasPattern | string {
  if (!k.includes('|')) return k;
  let p = patternCache.get(k);
  if (!p) {
    const [pat, fg, bg] = k.split('|');
    const tile = PATTERN_TILES[pat] ?? ['#.', '.#'];
    const c = document.createElement('canvas');
    c.width = tile[0].length;
    c.height = tile.length;
    const t = c.getContext('2d')!;
    t.fillStyle = bg;
    t.fillRect(0, 0, c.width, c.height);
    t.fillStyle = fg;
    tile.forEach((row, y) => [...row].forEach((ch, x) => ch === '#' && t.fillRect(x, y, 1, 1)));
    p = ctx.createPattern(c, 'repeat') ?? bg;
    patternCache.set(k, p);
  }
  return p;
}

type Side = { w: number; style: string; color: string };
const sideCache = new Map<string, Side>();
/** Parses "2px dashed #D9D9D9" (from the model) once. */
function parseSide(css: string, fg: string): Side {
  let s = sideCache.get(css);
  if (!s) {
    const [w, style, ...color] = css.split(' ');
    s = { w: parseInt(w, 10) || 1, style, color: color.join(' ') };
    sideCache.set(css, s);
  }
  return s.color.startsWith('var(') ? { ...s, color: fg } : s;
}

/**
 * Cell borders, centred on the grid line as in Excel, so a cell's right border
 * and its neighbour's left border land on the same pixels. Batched by look.
 */
function paintBorders(
  ctx: CanvasRenderingContext2D,
  list: [NonNullable<CellStyle['bd']>, number, number, number, number][],
  fg: string,
) {
  const solid = new Map<string, number[]>();
  const stroked = new Map<string, number[]>(); // key style|w|color → x1,y1,x2,y2…
  const line = (css: string | null, horizontal: boolean, at: number, from: number, to: number) => {
    if (!css) return;
    const sd = parseSide(css, fg);
    const lo = at - Math.ceil(sd.w / 2);
    if (sd.style === 'solid') {
      let a = solid.get(sd.color);
      if (!a) solid.set(sd.color, (a = []));
      if (horizontal) a.push(from, lo, to - from, sd.w);
      else a.push(lo, from, sd.w, to - from);
      return;
    }
    if (sd.style === 'double') {
      line(`1px solid ${sd.color}`, horizontal, lo + 1, from, to);
      line(`1px solid ${sd.color}`, horizontal, lo + 3, from, to);
      return;
    }
    const k = `${sd.style}|${sd.w}|${sd.color}`;
    let a = stroked.get(k);
    if (!a) stroked.set(k, (a = []));
    const mid = lo + sd.w / 2;
    if (horizontal) a.push(from, mid, to, mid);
    else a.push(mid, from, mid, to);
  };
  for (const [bd, x, y, w, h] of list) {
    line(bd[0], true, y, x, x + w);
    line(bd[2], true, y + h, x, x + w);
    line(bd[3], false, x, y, y + h);
    line(bd[1], false, x + w, y, y + h);
  }
  for (const [color, r] of solid) {
    ctx.fillStyle = color;
    ctx.beginPath();
    for (let i = 0; i < r.length; i += 4) ctx.rect(r[i], r[i + 1], r[i + 2], r[i + 3]);
    ctx.fill();
  }
  for (const [k, segs] of stroked) {
    const [style, w, color] = k.split('|');
    ctx.strokeStyle = color;
    ctx.lineWidth = Number(w);
    ctx.setLineDash(style === 'dotted' ? [1, 1] : [3, 2]);
    ctx.beginPath();
    for (let i = 0; i < segs.length; i += 4) {
      ctx.moveTo(segs[i], segs[i + 1]);
      ctx.lineTo(segs[i + 2], segs[i + 3]);
    }
    ctx.stroke();
  }
  ctx.setLineDash([]);
}

function place(e: HTMLElement, left: number, top: number, width: number, height: number) {
  const s = e.style;
  s.left = `${left}px`;
  s.top = `${top}px`;
  s.width = `${Math.max(0, width)}px`;
  s.height = `${Math.max(0, height)}px`;
}
