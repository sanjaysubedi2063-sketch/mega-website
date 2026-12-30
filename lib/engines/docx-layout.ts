import { measurePainted, measureText } from './docx-fonts';
import { formatNumber, type BorderSide } from './docx-model';
import type { Anchor, Art, AxisPosition, Block, Cell, DocumentBody, Matrix, Op, Par, Piece, Section, Span, Table, TextBox } from './docx-types';

/**
 * Page layout for the offline Word to PDF converter: breaks text into lines, lines into pages, and places
 * tables, pictures, notes, headers and footers the way Word does. It works on measured text and draws nothing.
 */

/** How much of a justified line's space width Word gives up to fit another word. */
const SPACE_SQUEEZE = 0.25;
/** Text beside a picture needs at least this much room, otherwise it continues below the picture. */
const MIN_WRAP_WIDTH = 36;
const EPS = 0.05;

export interface PageOut {
  width: number;
  height: number;
  section: number;
  /** Printed page number and how it is written. */
  shown: number;
  label: string;
  sectionFirst: boolean;
  blank: boolean;
  ops: Op[];
}

export function spanWidth(text: string, span: Span): number {
  if (!text) return 0;
  const w = span.painted ? measurePainted(text, span) : measureText(text, span.font, span.size, span.bold, span.italic, span.features);
  return w * span.scale + (span.spacing ? span.spacing * Array.from(text).length : 0);
}

interface Item {
  piece: Piece;
  text: string;
  x: number;
  w: number;
  leader?: string;
}

interface Segment {
  items: Item[];
  start: number;
  /** Where the text ends, without spaces at the end of the line. */
  end: number;
  limit: number;
  /** Ended by the text itself rather than by running out of room. */
  final: boolean;
  forced: boolean;
}

interface Pos {
  b: number;
  i: number;
  c: number;
  /** Line number inside the paragraph, or row number inside the table. */
  n: number;
  /** How far each cell of a table has been drawn, when a row or merged cell continues. */
  cells?: Map<Cell, { index: number; from: number }>;
  /** The row was started on the page before. */
  partial?: boolean;
}

interface Line {
  segments: Segment[];
  height: number;
  baseline: number;
  /** Line spacing below the letters, which may hang over the end of a page. */
  slack: number;
  /** Free space above the line because a picture leaves no room beside it. */
  skip: number;
  next: { i: number; c: number };
  last: boolean;
  breakAfter?: 'page' | 'column';
  notes: string[];
  anchors: Anchor[];
}

interface Frag {
  h: number;
  /** Part of the height that does not need to fit on the page. */
  slack?: number;
  /** Space above, and what is left of it at the top of a page. */
  gap: number;
  topGap: number;
  ops: Op[];
  pos: Pos;
  next: Pos;
  /** Must stay on the same page as the fragment before it. */
  keep: boolean;
  breakAfter?: 'page' | 'column';
  notes: string[];
  par?: Par;
  first?: boolean;
  last?: boolean;
  table?: Table;
  row?: number;
  /** Lines that close a table where it stops at a page end. */
  tail?: Op[];
  anchors: Anchor[];
}

interface Placed {
  frag: Frag;
  x: number;
  y: number;
  gap: number;
  floats: Float[];
}

/** Room taken by a floating object, in the coordinates of the text around it. */
interface Float {
  id: number;
  x: number;
  y: number;
  w: number;
  h: number;
  anchor: Anchor;
}

interface Stack {
  placed: Placed[];
  h: number;
  /** Floating objects drawn below and above the text. */
  behind: Op[];
  front: Op[];
  notes: string[];
  floats: Float[];
}

interface Env {
  x: number;
  w: number;
  /** Room between the text and the page edge, which tab stops may use. */
  overhang: number;
  page: { w: number; h: number; margins: [number, number, number, number]; odd: boolean };
  /** Page position of this text's own (0, 0). */
  origin: [number, number];
  nested: boolean;
  floats: Float[];
  grid?: number;
}

interface LaidRow {
  h: number;
  /** Height of the border line above the row, which is part of its height. */
  rule: number;
}

interface LaidTable {
  x: number;
  edges: number[];
  rows: LaidRow[];
  owner: Array<Array<Cell | undefined>>;
  stacks: Map<Cell, { stack: Stack; shift: number; rotated?: { w: number; h: number } }>;
  tops: number[];
  bottomRule: number;
}

const sideWidth = (s: BorderSide | undefined): number => (s?.on ? (s.style === 'double' ? s.width * 3 : s.width) : 0);

function strongest(a: BorderSide | undefined, b: BorderSide | undefined): BorderSide | undefined {
  if (!a?.on) return b?.on ? b : undefined;
  if (!b?.on) return a;
  return sideWidth(a) > sideWidth(b) ? a : b;
}

export function borderLine(side: BorderSide, x1: number, y1: number, x2: number, y2: number): Op[] {
  const w = side.width;
  const line = (dx: number, dy: number, dash?: number[]): Op => ({
    t: 'line', x1: x1 + dx, y1: y1 + dy, x2: x2 + dx, y2: y2 + dy, w, color: side.color, ...(dash ? { dash } : {}),
  });
  const flat = Math.abs(y1 - y2) < 0.01;
  if (side.style === 'double') return flat ? [line(0, -w), line(0, w)] : [line(-w, 0), line(w, 0)];
  if (side.style === 'dotted') return [line(0, 0, [w, w * 1.5])];
  if (side.style === 'dashed') return [line(0, 0, [Math.max(3, w * 4), Math.max(2, w * 2)])];
  if (side.style === 'dotDash') return [line(0, 0, [Math.max(3, w * 4), Math.max(1.5, w * 2), w, Math.max(1.5, w * 2)])];
  return [line(0, 0)];
}

/** Room left and right of floating objects for a band of text. `below` is where the next free space starts. */
function freeRoom(floats: Float[], y: number, h: number, left: number, right: number): { rooms: Array<[number, number]>; below: number } {
  let rooms: Array<[number, number]> = [[left, right]];
  let below = Infinity;
  for (const f of floats) {
    const { anchor: a } = f;
    const [gl, gt, gr, gb] = a.gap;
    const top = f.y - gt;
    const bottom = f.y + f.h + gb;
    if (a.wrap === 'none' || y + h <= top + EPS || y >= bottom - EPS) continue;
    let x1 = f.x - gl;
    let x2 = f.x + f.w + gr;
    if (a.polygon && a.wrap === 'tight') {
      const span = polygonSpan(a.polygon, (y - f.y) / f.h, (y + h - f.y) / f.h);
      if (!span) continue;
      x1 = f.x + span[0] * f.w - gl;
      x2 = f.x + span[1] * f.w + gr;
    }
    if (x2 <= left || x1 >= right) continue;
    below = Math.min(below, bottom);
    if (a.wrap === 'topAndBottom') x1 = -Infinity;
    if (a.wrap === 'topAndBottom' || a.side === 'left' || (a.side === 'largest' && x1 - left >= right - x2)) x2 = Infinity;
    else if (a.side === 'right' || a.side === 'largest') x1 = -Infinity;
    rooms = rooms.flatMap(([l, r]): Array<[number, number]> => (x2 <= l || x1 >= r ? [[l, r]] : [[l, Math.min(r, x1)], [Math.max(l, x2), r]]));
  }
  return { rooms: rooms.filter(([l, r]) => r - l >= Math.min(MIN_WRAP_WIDTH, right - left) - EPS), below };
}

function polygonSpan(poly: Array<[number, number]>, y1: number, y2: number): [number, number] | null {
  let lo = Infinity;
  let hi = -Infinity;
  poly.forEach(([ax, ay], i) => {
    const [bx, by] = poly[(i + 1) % poly.length];
    const from = Math.max(Math.min(ay, by), y1);
    const to = Math.min(Math.max(ay, by), y2);
    if (from > to) return;
    for (const y of [from, to]) {
      const x = Math.abs(by - ay) < 1e-9 ? [ax, bx] : [ax + ((bx - ax) * (y - ay)) / (by - ay)];
      lo = Math.min(lo, ...x);
      hi = Math.max(hi, ...x);
    }
  });
  return hi > lo ? [lo, hi] : null;
}

/** A copy of the blocks with page numbers written in, or the same blocks when they hold none. */
function withFields(blocks: Block[], values: Record<string, string>): Block[] {
  const inArt = (art: Art): Art => {
    const text = art.text ? { ...art.text, blocks: withFields(art.text.blocks, values) } : undefined;
    const parts = art.parts?.map((p) => ({ ...p, art: inArt(p.art) }));
    const same = text?.blocks === art.text?.blocks && (!parts || parts.every((p, i) => p.art === art.parts![i].art));
    return same ? art : { ...art, text, parts };
  };
  const inPiece = (p: Piece): Piece => {
    if (p.field) return { ...p, text: values[p.field], w: spanWidth(values[p.field], p.span) };
    if (p.object) {
      const art = inArt(p.object.art);
      return art === p.object.art ? p : { ...p, object: { ...p.object, art } };
    }
    if (p.anchor) {
      const art = inArt(p.anchor.art);
      return art === p.anchor.art ? p : { ...p, anchor: { ...p.anchor, art } };
    }
    return p;
  };
  const out = blocks.map((b): Block => {
    if (b.type === 'par') {
      const pieces = b.pieces.map(inPiece);
      return pieces.every((p, i) => p === b.pieces[i]) ? b : { ...b, pieces, lines: undefined };
    }
    let changed = false;
    const rows = b.rows.map((r) => ({
      ...r,
      cells: r.cells.map((c) => {
        const inner = withFields(c.blocks, values);
        if (inner !== c.blocks) changed = true;
        return { ...c, blocks: inner };
      }),
    }));
    return changed ? { ...b, rows, laid: undefined } : b;
  });
  return out.every((b, i) => b === blocks[i]) ? blocks : out;
}

class TextLayout {
  constructor(protected doc: DocumentBody) {}

  // ----------------------------------------------------------------- lines
  /** Put as much text as fits between `start` and `right`. `edge` is where the paragraph's own ruler begins. */
  private fill(par: Par, from: { i: number; c: number }, edge: number, start: number, right: number, env: Env, wrapped: boolean) {
    const { compat, defaultTab } = this.doc.settings;
    const q = par.pieces;
    const items: Item[] = [];
    let { i, c } = from;
    let x = start;
    let limit = right;
    let filled = false;
    let spaces = 0;
    const stops = par.first < 0 ? [...par.tabs, { pos: par.left, kind: 'left' as const, leader: '' }].sort((a, b) => a.pos - b.pos) : par.tabs;

    const finish = (final: boolean, next: { i: number; c: number }, extra: { breakAfter?: 'page' | 'column'; forced?: boolean } = {}) => {
      let end = x;
      if (!final) {
        const last = items[items.length - 1];
        if (last?.piece.softHyphen) {
          const w = spanWidth('-', last.piece.span);
          items.push({ piece: last.piece, text: '-', x: end, w });
          end += w;
        }
      }
      for (let k = items.length - 1; k >= 0; k--) {
        const it = items[k];
        if (it.piece.kind === 'anchor') continue;
        if (it.piece.kind !== 'space') break;
        // Underlined spaces at the end of a paragraph are often used as a line to write on
        if (final && (it.piece.span.underline || it.piece.span.strike)) break;
        end = it.x;
      }
      return { segment: { items, start, end, limit, final, forced: Boolean(extra.forced) }, next, breakAfter: extra.breakAfter };
    };

    while (i < q.length) {
      const p = q[i];
      if (p.kind === 'anchor') {
        items.push({ piece: p, text: '', x, w: 0 });
        i += 1;
        continue;
      }
      if (p.kind === 'newline') return finish(true, { i: i + 1, c: 0 }, { forced: true });
      if (p.kind === 'pageBreak' || p.kind === 'columnBreak') {
        return finish(true, { i: i + 1, c: 0 }, { breakAfter: p.kind === 'pageBreak' ? 'page' : 'column' });
      }
      if (p.kind === 'space') {
        i += 1;
        if (!filled && wrapped) continue;
        items.push({ piece: p, text: p.text, x, w: p.w });
        x += p.w;
        spaces += p.w;
        continue;
      }
      if (p.kind === 'tab') {
        let ahead = 0;
        let decimal = -1;
        for (let j = i + 1; j < q.length && !/^(tab|newline|pageBreak|columnBreak)$/.test(q[j].kind); j++) {
          const dot = decimal < 0 ? q[j].text.search(/[.,](?=\d*$)/) : -1;
          if (dot >= 0) decimal = ahead + spanWidth(q[j].text.slice(0, dot), q[j].span);
          ahead += q[j].object ? q[j].object!.w : q[j].w;
        }
        const forced = p.tabAlign;
        const at = x - edge;
        let stop = forced
          ? { pos: forced === 'right' ? right - edge : forced === 'center' ? (right - edge) / 2 : par.left, kind: forced, leader: '' }
          : stops.find((t) => t.pos > at + 0.5);
        if (stop && edge + stop.pos > right + env.overhang) stop = { ...stop, pos: right - edge };
        const back = !stop ? 0 : stop.kind === 'right' ? ahead : stop.kind === 'center' ? ahead / 2 : stop.kind === 'decimal' ? (decimal >= 0 ? decimal : ahead) : 0;
        const gap = Math.max(1, stop ? stop.pos - at - back : (Math.floor((at + 0.5) / defaultTab) + 1) * defaultTab - at);
        if (!stop && x + gap > right + EPS && filled) return finish(false, { i, c: 0 }, { forced: true });
        if (stop) limit = Math.max(limit, edge + stop.pos + 0.5);
        items.push({ piece: p, text: '', x, w: gap, leader: stop?.leader || '' });
        x += gap;
        i += 1;
        filled = true;
        spaces = 0;
        continue;
      }

      // A word, together with anything glued to it (such as bold text followed by a comma)
      let end = i;
      while (!q[end].brk && q[end + 1] && /^(word|object|anchor)$/.test(q[end + 1].kind)) end++;
      const word = q.slice(i, end + 1).map((piece, k): Item => {
        const text = k === 0 && c > 0 ? piece.text.slice(c) : piece.text;
        return { piece, text, x: 0, w: piece.object ? piece.object.w : text === piece.text ? piece.w : spanWidth(text, piece.span) };
      });
      const w = word.reduce((sum, it) => sum + it.w, 0);
      // Newer Word versions squeeze the spaces of a justified line slightly to fit one more word
      const squeeze = par.align === 'justify' && compat >= 15 ? spaces * SPACE_SQUEEZE : 0;
      if (filled && x + w > limit + squeeze + 0.01) return finish(false, { i, c });
      if (!filled && x + w > limit + EPS && !word[0].piece.object) {
        // Longer than a whole line (web addresses, file paths): break after a slash if possible, else anywhere
        const cut = this.cutWord(word, limit - x);
        if (cut) {
          for (const it of word.slice(0, cut.k + 1)) {
            const text = it === word[cut.k] ? it.text.slice(0, cut.at) : it.text;
            const width = it === word[cut.k] ? spanWidth(text, it.piece.span) : it.w;
            items.push({ ...it, text, x, w: width });
            x += width;
          }
          return finish(false, { i: i + cut.k, c: (cut.k === 0 ? c : 0) + cut.at }, { forced: true });
        }
      }
      for (const it of word) {
        items.push({ ...it, x });
        x += it.w;
      }
      filled = true;
      c = 0;
      i = end + 1;
    }
    return finish(true, { i, c: 0 });
  }

  /** Where to cut a word that is wider than a whole line. */
  private cutWord(word: Item[], room: number): { k: number; at: number } | null {
    const chars = word.flatMap((it, k) => {
      let at = 0;
      return Array.from(it.text).map((ch) => ({ k, ch, at: (at += ch.length), w: spanWidth(ch, it.piece.span) }));
    });
    let take = 0;
    let used = 0;
    while (take < chars.length && (take === 0 || used + chars[take].w <= room)) used += chars[take++].w;
    if (take >= chars.length) return null;
    for (let k = take; k > take * 0.4; k--) {
      if (/[/\\_.?&=-]/.test(chars[k - 1].ch)) {
        take = k;
        break;
      }
    }
    return { k: chars[take - 1].k, at: chars[take - 1].at };
  }

  private line(par: Par, from: { i: number; c: number }, env: Env, y: number): Line {
    const active = env.floats.filter((f) => f.anchor.wrap !== 'none' && f.y + f.h + f.anchor.gap[3] > y);
    const key = active.length === 0 ? `${env.w.toFixed(2)}|${env.overhang.toFixed(1)}|${from.i}|${from.c}` : '';
    if (key) {
      const hit = par.lines?.get(key) as Line | undefined;
      if (hit) return hit;
    }
    const opening = from.i === 0 && from.c === 0;
    const before = par.pieces[from.i - 1];
    const wrapped = !opening && !(from.c === 0 && before && /^(newline|pageBreak|columnBreak)$/.test(before.kind));
    const indent = par.left + (opening ? par.first : 0);
    const grid = par.snapToGrid ? env.grid : undefined;
    let height = this.lineHeight(par, [], true, grid).height;
    let skip = 0;
    let line: Line | null = null;

    for (let attempt = 0; attempt < 60; attempt++) {
      let rooms: Array<[number, number]> = [[0, env.w]];
      if (active.length > 0) {
        const free = freeRoom(active, y + skip, height, env.x, env.x + env.w);
        if (free.rooms.length === 0) {
          skip = free.below - y + 0.01;
          continue;
        }
        rooms = free.rooms.map(([l, r]) => [l - env.x, r - env.x]);
      }
      const segments: Segment[] = [];
      let next = from;
      let breakAfter: Line['breakAfter'];
      let done = false;
      rooms.forEach(([l, r], k) => {
        if (done) return;
        const right = r - (r >= env.w - EPS ? par.right : 0);
        const start = l + (k === 0 ? indent : par.left);
        const got = this.fill(par, next, l, Math.min(start, right - 10), right, env, wrapped || k > 0);
        segments.push(got.segment);
        next = got.next;
        breakAfter = got.breakAfter;
        done = got.segment.final;
      });
      const items = segments.flatMap((s) => s.items);
      const size = this.lineHeight(par, items, next.i >= par.pieces.length, grid);
      line = {
        segments,
        height: size.height,
        baseline: size.baseline,
        slack: size.slack,
        skip,
        next,
        // Older documents put the paragraph mark after a page break on the new page
        last: next.i >= par.pieces.length && !(breakAfter === 'page' && this.doc.settings.splitPageBreak),
        breakAfter,
        notes: items.flatMap((it) => (it.piece.note ? [it.piece.note] : [])),
        anchors: items.flatMap((it) => (it.piece.anchor ? [it.piece.anchor] : [])),
      };
      if (active.length === 0 || size.height <= height + 0.1) break;
      height = size.height;
    }
    if (key) {
      par.lines ??= new Map();
      par.lines.set(key, line);
    }
    return line!;
  }

  private lineHeight(par: Par, items: Item[], last: boolean, grid?: number): { height: number; baseline: number; slack: number } {
    let ascent = 0;
    let descent = 0;
    let tall = 0;
    let deep = 0;
    let text = false;
    for (const { piece } of items) {
      if (piece.object) {
        tall = Math.max(tall, piece.object.ascent);
        deep = Math.max(deep, piece.object.descent);
      } else if (piece.kind !== 'anchor' && !(piece.kind === 'space' && tall > 0)) {
        ascent = Math.max(ascent, piece.span.ascent + Math.max(0, piece.span.rise));
        descent = Math.max(descent, piece.span.descent + Math.max(0, -piece.span.rise));
        text = true;
      }
    }
    if (!text && tall === 0) {
      ascent = par.mark.ascent;
      descent = par.mark.descent;
    }
    // The paragraph mark is a character too: a large one makes the last line taller
    if (last && text) {
      ascent = Math.max(ascent, par.mark.ascent);
      descent = Math.max(descent, par.mark.descent);
    }
    let natural = ascent + descent;
    const line = par.line || 0;
    if (grid && natural > 0 && par.lineRule !== 'exact') {
      // East Asian documents give each line whole steps of the grid, with the text in the middle
      const room = Math.ceil((natural - 0.5) / grid) * grid - natural;
      ascent += room / 2;
      descent += room / 2;
      natural += room;
    }
    if (line > 0 && par.lineRule === 'exact') {
      const height = line / 20;
      // Word cuts a picture off to the fixed height; showing it whole loses nothing
      if (tall > height) return { height: tall + deep, baseline: tall, slack: 0 };
      return { height, baseline: height * 0.8, slack: 0 };
    }
    // "At least" adds its room above the letters, 1.5 and double spacing add it below them
    let slack = 0;
    if (line > 0 && par.lineRule === 'atLeast') ascent += Math.max(0, line / 20 - natural);
    else if (line > 240) slack = natural * (line / 240 - 1);
    else if (line > 0) ascent -= natural * (1 - Math.max(0.06, line / 240));
    if (tall > ascent) slack = Math.max(0, slack - (tall - ascent));
    ascent = Math.max(ascent, tall);
    descent = Math.max(descent, deep);
    return { height: ascent + descent + slack, baseline: ascent, slack };
  }

  /** Put the pieces of a line in reading order for right-to-left scripts. */
  private reorder(seg: Segment, bidi: boolean): void {
    const items = seg.items.filter((it) => it.x < seg.end || it.w === 0);
    if (!bidi && !items.some((it) => it.piece.span.rtl)) return;
    const base = bidi ? 1 : 0;
    const levels = items.map((it): number | null => {
      if (it.piece.kind !== 'word') return null;
      if (it.piece.span.rtl) return 1;
      return /[\p{L}\p{N}]/u.test(it.text) ? (base ? 2 : 0) : null;
    });
    for (let i = 0; i < levels.length; i++) {
      if (levels[i] !== null) continue;
      let j = i;
      while (j < levels.length && levels[j] === null) j++;
      const before = i > 0 ? levels[i - 1]! : base;
      const after = j < levels.length ? levels[j]! : base;
      const level = before % 2 === after % 2 ? Math.min(before, after) : base;
      while (i < j) levels[i++] = level;
      i -= 1;
    }
    const order = items.map((_, i) => i);
    for (let level = Math.max(...(levels as number[]), 0); level > 0; level--) {
      for (let i = 0; i < order.length; i++) {
        if (levels[order[i]]! < level) continue;
        let j = i;
        while (j + 1 < order.length && levels[order[j + 1]]! >= level) j++;
        order.splice(i, j - i + 1, ...order.slice(i, j + 1).reverse());
        i = j;
      }
    }
    let x = seg.start;
    for (const k of order) {
      items[k].x = x;
      x += items[k].w;
    }
    seg.items = order.map((k) => items[k]);
  }

  private lineOps(par: Par, line: Line): Op[] {
    const under: Op[] = [];
    const ops: Op[] = [];
    const base = line.baseline;
    for (const source of line.segments) {
      const seg: Segment = { ...source, items: source.items.map((it) => ({ ...it })) };
      const width = seg.end - seg.start;
      const spare = seg.limit - seg.start - width;
      const stretch = par.align === 'justify' && (!seg.final || (seg.forced && this.doc.settings.stretchBrokenLines && width > 0));
      if (stretch || (par.align === 'justify' && spare < 0)) {
        const lastTab = seg.items.map((it) => it.piece.kind).lastIndexOf('tab');
        const gaps = seg.items.filter((it, i) => i > lastTab && it.piece.kind === 'space' && it.x < seg.end - 0.001);
        if (gaps.length > 0) {
          const each = spare / gaps.length;
          let shift = 0;
          for (const it of seg.items) {
            it.x += shift;
            if (gaps.includes(it)) {
              it.w += each;
              shift += each;
            }
          }
          seg.end += spare;
        }
      }
      this.reorder(seg, par.bidi);
      const align = par.align === 'justify' ? (par.bidi ? 'right' : 'left') : par.align;
      const room = seg.limit - seg.start - (seg.end - seg.start);
      const dx = align === 'right' ? room : align === 'center' ? room / 2 : 0;

      const visible = seg.items.filter((it) => it.x < seg.end - 0.001 || it.piece.object);
      let run: { span: Span; text: string; x: number } | null = null;
      const flush = () => {
        if (run && run.text) ops.push({ t: 'text', x: run.x, y: base - run.span.rise, s: run.text, f: run.span });
        run = null;
      };
      for (const it of visible) {
        const { piece } = it;
        const x = it.x + dx;
        if (piece.object) {
          flush();
          const at = this.art(piece.object.art);
          ops.push({ t: 'at', x, y: base - piece.object.ascent, ops: at.ops });
          if (piece.span.link) ops.push({ t: 'link', x, y: base - piece.object.ascent, w: piece.object.w, h: piece.object.ascent, url: piece.span.link });
        } else if (piece.kind === 'tab') {
          flush();
          if (it.leader) ops.push(...this.leader(it, x, base));
        } else if (piece.kind === 'word' || piece.kind === 'space') {
          const current = run as { span: Span; text: string; x: number } | null;
          // Each word is placed on its own, with the space after it, so that copied text keeps its spaces
          if (current && current.span === piece.span && !piece.span.painted && !piece.span.rtl && !current.text.endsWith(' ')) current.text += it.text;
          else {
            flush();
            run = { span: piece.span, text: it.text, x };
          }
        }
      }
      flush();
      this.decorate(visible, dx, line, under, ops);
    }
    return [...under, ...ops];
  }

  private leader(it: Item, x: number, base: number): Op[] {
    const span: Span = { ...it.piece.span, underline: undefined, strike: undefined, spacing: 0, rise: 0 };
    if (it.leader === '_') return [{ t: 'line', x1: x, y1: base + span.size * 0.1, x2: x + it.w, y2: base + span.size * 0.1, w: Math.max(0.4, span.size / 20), color: span.color }];
    const unit = Math.max(0.5, spanWidth(it.leader!, span));
    // Dots line up from one line to the next, as in Word's tables of contents
    const from = Math.ceil((x + 0.5) / unit) * unit;
    const n = Math.floor((x + it.w - 0.5 - from) / unit);
    return n > 0 ? [{ t: 'text', x: from, y: base, s: it.leader!.repeat(n), f: span }] : [];
  }

  /** Underlines, strikethrough, highlighting and frames around text, drawn in one stroke across spaces. */
  private decorate(items: Item[], dx: number, line: Line, under: Op[], over: Op[]): void {
    const runs: Array<{ x: number; end: number; span: Span }> = [];
    const collect = (same: (a: Span, b: Span) => boolean, has: (s: Span) => boolean, draw: (r: { x: number; end: number; span: Span; size: number }) => void) => {
      runs.length = 0;
      let open: { x: number; end: number; span: Span; size: number } | null = null;
      for (const it of items) {
        if (it.piece.kind === 'anchor') continue;
        const s = it.piece.span;
        const x = it.x + dx;
        if (!it.piece.object && has(s)) {
          if (open && same(open.span, s) && Math.abs(open.end - x) < 0.5) {
            open.end = x + it.w;
            open.size = Math.max(open.size, s.size);
            continue;
          }
          if (open) draw(open);
          open = { x, end: x + it.w, span: s, size: s.size };
        } else if (open) {
          draw(open);
          open = null;
        }
      }
      if (open) draw(open);
    };
    const base = line.baseline;
    collect((a, b) => a.background === b.background && a.size === b.size, (s) => Boolean(s.background), (r) =>
      under.push({ t: 'rect', x: r.x, y: base - r.span.rise - r.span.ascent, w: r.end - r.x, h: r.span.ascent + r.span.descent, fill: r.span.background! }),
    );
    collect((a, b) => a.underline === b.underline && (a.underlineColor || a.color) === (b.underlineColor || b.color), (s) => Boolean(s.underline), (r) => {
      const style = r.span.underline!;
      const color = r.span.underlineColor || r.span.color;
      const thin = Math.max(0.35, r.size / 20);
      const w = /thick|heavy/i.test(style) ? thin * 2 : thin;
      const y = base + r.size * 0.12;
      const put = (dy: number, more: Partial<Extract<Op, { t: 'line' }>> = {}) => over.push({ t: 'line', x1: r.x, y1: y + dy, x2: r.end, y2: y + dy, w, color, ...more });
      if (/double/i.test(style)) {
        put(-thin * 0.6);
        put(thin * 1.4);
      } else if (/wav/i.test(style)) put(thin, { wave: true });
      else if (/dotted/i.test(style) || style === 'dottedHeavy') put(0, { dash: [w, w * 1.5] });
      else if (/dotDotDash/i.test(style)) put(0, { dash: [w * 5, w * 2, w, w * 2, w, w * 2] });
      else if (/dotDash|dashDot/i.test(style)) put(0, { dash: [w * 5, w * 2, w, w * 2] });
      else if (/dash/i.test(style)) put(0, { dash: /long/i.test(style) ? [w * 9, w * 4] : [w * 5, w * 3] });
      else put(0);
    });
    collect((a, b) => a.strike === b.strike && a.color === b.color && a.rise === b.rise, (s) => Boolean(s.strike), (r) => {
      const w = Math.max(0.35, r.size / 20);
      const y = base - r.span.rise - r.size * 0.26;
      for (const dy of r.span.strike === 2 ? [-w, w] : [0]) over.push({ t: 'line', x1: r.x, y1: y + dy, x2: r.end, y2: y + dy, w, color: r.span.color });
    });
    collect((a, b) => a.frame === b.frame || JSON.stringify(a.frame) === JSON.stringify(b.frame), (s) => Boolean(s.frame?.on), (r) => {
      const [t, b] = [base - r.span.ascent, base + r.span.descent];
      const f = r.span.frame!;
      over.push(...borderLine(f, r.x, t, r.end, t), ...borderLine(f, r.x, b, r.end, b), ...borderLine(f, r.x, t, r.x, b), ...borderLine(f, r.end, t, r.end, b));
    });
  }

  // ------------------------------------------------------------ paragraphs
  private gapAbove(blocks: Block[], b: number): { gap: number; topGap: number } {
    const par = blocks[b];
    if (par.type !== 'par') return { gap: 0, topGap: 0 };
    let k = b - 1;
    while (k >= 0 && blocks[k].type === 'par' && (blocks[k] as Par).filler) k--;
    const prev = blocks[k];
    const above = prev?.type === 'par' ? prev.after : 0;
    // Between paragraphs Word uses the larger of the two spacings, unless the document asks to add them
    const gap = this.doc.settings.collapseSpacing ? Math.max(above, par.before) : above + par.before;
    return { gap, topGap: this.doc.settings.compat >= 15 && b > 0 ? 0 : par.before };
  }

  private paragraph(blocks: Block[], pos: Pos, env: Env, y: number, atTop: boolean): Frag {
    const par = blocks[pos.b] as Par;
    const first = pos.i === 0 && pos.c === 0;
    const space = first ? this.gapAbove(blocks, pos.b) : { gap: 0, topGap: 0 };
    const inner = (s: BorderSide | undefined) => (s?.on ? s.space + sideWidth(s) : 0);
    const topPad = first && par.box ? (par.joinsPrev ? inner(par.box.between) : inner(par.box.top)) : 0;
    const line = this.line(par, pos, env, y + (atTop ? space.topGap : space.gap) + topPad);
    const last = line.last;
    const bottomPad = last && par.box && !par.joinsNext ? inner(par.box.bottom) : 0;
    const top = topPad + line.skip;
    const ops: Op[] = [];
    if (first) {
      for (const name of par.bookmarks || []) ops.push({ t: 'dest', x: 0, y: top, name });
      if (par.heading) ops.push({ t: 'heading', y: top, ...par.heading });
    }
    ops.push({ t: 'at', x: 0, y: top, ops: this.lineOps(par, line) });
    const empty = par.pieces.every((p) => p.kind === 'pageBreak' || p.kind === 'columnBreak');
    // A page break on its own takes no line, so it can never spill onto a page of its own
    const breakOnly = Boolean(line.breakAfter) && line.segments.every((s) => s.items.length === 0) && (empty || first);
    const h = breakOnly ? 0 : top + line.height + bottomPad;
    const prev = blocks[pos.b - 1];
    return {
      h,
      slack: bottomPad > 0 || h === 0 ? 0 : line.slack,
      ...(breakOnly ? { gap: 0, topGap: 0 } : space),
      ops: breakOnly ? [] : ops,
      pos,
      next: last ? { b: pos.b + 1, i: 0, c: 0, n: 0 } : { b: pos.b, i: line.next.i, c: line.next.c, n: pos.n + 1 },
      keep: first
        ? pos.b > 0 && (prev.type === 'par' ? prev.keepNext && !prev.breakBefore : Boolean(prev.rows[prev.rows.length - 1]?.keepNext))
        : par.keepLines || (par.widow && !env.nested && (pos.n === 1 || last)),
      breakAfter: line.breakAfter,
      notes: line.notes,
      par,
      first,
      last,
      anchors: line.anchors,
    };
  }

  /** Frames and shading behind the paragraphs of a column. Neighbours with the same frame share one box. */
  protected boxOps(placed: Placed[], env: { x: number; w: number }): { under: Op[]; over: Op[] } {
    const under: Op[] = [];
    const over: Op[] = [];
    for (let i = 0; i < placed.length; i++) {
      const par = placed[i].frag.par;
      const box = par?.box;
      if (!par || !box || placed[i].frag.h === 0) continue;
      let j = i;
      while (j + 1 < placed.length && placed[j + 1].frag.par?.box?.key === box.key && (placed[j + 1].frag.par === placed[j].frag.par || placed[j + 1].frag.par?.joinsPrev)) j++;
      const reach = (s: BorderSide | undefined) => (s?.on ? s.space + sideWidth(s) : 0);
      const x1 = env.x + par.left + Math.min(0, par.first) - reach(box.left);
      const x2 = env.x + env.w - par.right + reach(box.right);
      const y1 = placed[i].y;
      const y2 = placed[j].y + placed[j].frag.h;
      if (box.fill) under.push({ t: 'rect', x: x1, y: y1, w: x2 - x1, h: y2 - y1, fill: box.fill });
      const half = (s: BorderSide) => sideWidth(s) / 2;
      if (box.top?.on && placed[i].frag.first) over.push(...borderLine(box.top, x1, y1 + half(box.top), x2, y1 + half(box.top)));
      if (box.bottom?.on && placed[j].frag.last) over.push(...borderLine(box.bottom, x1, y2 - half(box.bottom), x2, y2 - half(box.bottom)));
      if (box.left?.on) over.push(...borderLine(box.left, x1 + half(box.left), y1, x1 + half(box.left), y2));
      if (box.right?.on) over.push(...borderLine(box.right, x2 - half(box.right), y1, x2 - half(box.right), y2));
      if (box.between?.on) {
        for (let k = i + 1; k <= j; k++) {
          if (placed[k].frag.first) over.push(...borderLine(box.between, x1, placed[k].y + half(box.between), x2, placed[k].y + half(box.between)));
        }
      }
      i = j;
    }
    return { under, over };
  }

  // ---------------------------------------------------------------- tables
  private table(table: Table, env: Env): LaidTable {
    const key = env.w.toFixed(2);
    table.laid ??= new Map();
    const hit = table.laid.get(key) as LaidTable | undefined;
    if (hit) return hit;

    const edges = [0];
    for (const w of table.widths) edges.push(edges[edges.length - 1] + w);
    const total = edges[edges.length - 1];
    const x = table.align === 'center' ? (env.w - total) / 2 : table.align === 'right' ? env.w - total - table.x : table.x;
    const cols = table.widths.length;
    const owner: LaidTable['owner'] = table.rows.map(() => Array.from({ length: cols }, () => undefined));
    table.rows.forEach((row, r) => {
      for (const cell of row.cells) {
        for (let k = r; k < Math.min(table.rows.length, r + cell.rowSpan); k++) {
          for (let c = cell.col; c < Math.min(cols, cell.col + cell.span); c++) owner[k][c] = cell;
        }
      }
    });
    const rule = (r: number) => {
      let w = 0;
      for (let c = 0; c < cols; c++) {
        const above = owner[r - 1]?.[c];
        const here = owner[r]?.[c];
        if (above && above === here) continue;
        w = Math.max(w, sideWidth(strongest(above?.bottom, here?.top)));
      }
      return w;
    };

    const stacks: LaidTable['stacks'] = new Map();
    const contentH = new Map<Cell, number>();
    const cellEnv = (w: number): Env => ({ ...env, x: 0, w, overhang: 0, origin: [0, 0], nested: true, floats: [] });
    const widthOf = (cell: Cell) => edges[Math.min(cols, cell.col + cell.span)] - edges[cell.col] - cell.pad[0] - cell.pad[2];
    for (const row of table.rows) {
      for (const cell of row.cells) {
        if (cell.direction) continue;
        const stack = this.stack(cell.blocks, cellEnv(Math.max(6, widthOf(cell))));
        stacks.set(cell, { stack, shift: 0 });
        contentH.set(cell, stack.h);
      }
    }
    const rows: LaidRow[] = table.rows.map((row, r) => {
      const top = rule(r);
      let h = row.height;
      if (!row.exact) {
        for (const cell of row.cells) {
          if (cell.rowSpan === 1 && !cell.direction) h = Math.max(h, top + cell.pad[1] + contentH.get(cell)! + cell.pad[3]);
        }
      }
      return { h: Math.max(h, 1), rule: top };
    });
    const spanned = (cell: Cell, r: number) => rows.slice(r, r + cell.rowSpan).reduce((s, q) => s + q.h, 0);
    // Turned text: its line length is the height of the cell
    table.rows.forEach((row, r) => {
      for (const cell of row.cells) {
        if (!cell.direction) continue;
        const room = spanned(cell, r) - rows[r].rule - cell.pad[1] - cell.pad[3];
        const natural = this.naturalWidth(cell.blocks);
        const length = row.exact || room >= natural.min ? room : Math.min(natural.max, Math.max(natural.min, room));
        const stack = this.stack(cell.blocks, cellEnv(Math.max(10, length)));
        stacks.set(cell, { stack, shift: 0, rotated: { w: Math.max(10, length), h: stack.h } });
        contentH.set(cell, Math.max(10, length));
      }
    });
    table.rows.forEach((row, r) => {
      for (const cell of row.cells) {
        const lastRow = Math.min(table.rows.length, r + cell.rowSpan) - 1;
        const missing = rows[r].rule + cell.pad[1] + contentH.get(cell)! + cell.pad[3] - spanned(cell, r);
        if ((cell.rowSpan > 1 || cell.direction) && missing > 0 && !table.rows[lastRow].exact) rows[lastRow].h += missing;
      }
    });
    table.rows.forEach((row, r) => {
      for (const cell of row.cells) {
        const laid = stacks.get(cell)!;
        const spare = spanned(cell, r) - rows[r].rule - cell.pad[1] - cell.pad[3] - (laid.rotated ? 0 : laid.stack.h);
        if (!laid.rotated) laid.shift = Math.max(0, cell.align === 'center' ? spare / 2 : cell.align === 'bottom' ? spare : 0);
      }
    });
    const tops = [0];
    for (const row of rows) tops.push(tops[tops.length - 1] + row.h);
    const laid: LaidTable = { x, edges, rows, owner, stacks, tops, bottomRule: rule(table.rows.length) };
    table.laid.set(key, laid);
    return laid;
  }

  /** The narrowest and widest a block of text can be without cutting words. */
  naturalWidth(blocks: Block[]): { min: number; max: number } {
    let min = 0;
    let max = 0;
    for (const b of blocks) {
      if (b.type === 'table') {
        const w = b.widths.reduce((a, c) => a + c, 0);
        min = Math.max(min, w);
        max = Math.max(max, w);
        continue;
      }
      const indent = Math.max(0, b.left) + Math.max(0, b.right);
      let run = Math.max(0, b.first);
      let word = 0;
      for (const p of b.pieces) {
        const w = p.object ? p.object.w : p.kind === 'tab' ? 36 : p.w;
        if (p.kind === 'newline' || p.kind === 'pageBreak') {
          max = Math.max(max, run + indent);
          run = 0;
        } else run += w;
        word = p.kind === 'space' || p.kind === 'tab' || p.kind === 'newline' ? 0 : word + w;
        min = Math.max(min, word + indent);
        if (p.brk) word = 0;
      }
      max = Math.max(max, run + indent);
    }
    return { min: min + 0.1, max: max + 0.5 };
  }

  /** Draw row `r` from cell progress `state`, using at most `room` when the row has to be split. */
  private rowOps(table: Table, laid: LaidTable, r: number, state: Pos['cells'], room: number, split: boolean, partial: boolean, atTop: boolean) {
    const row = laid.rows[r];
    const under: Op[] = [];
    const ops: Op[] = [];
    const lines: Op[] = [];
    const tail: Op[] = [];
    const notes: string[] = [];
    const cells = [...new Set(laid.owner[r].filter((c): c is Cell => Boolean(c)))];
    const next = new Map<Cell, { index: number; from: number }>();
    const { rule } = row;
    let height = split ? rule : row.h;
    let remaining = false;
    const drawings: Array<{ cell: Cell; from: number; items: Placed[]; stack: Stack; shift: number }> = [];

    for (const cell of cells) {
      const got = laid.stacks.get(cell)!;
      const start = table.rows.findIndex((q) => q.cells.includes(cell));
      const lastRow = r >= Math.min(table.rows.length, start + cell.rowSpan) - 1;
      if (got.rotated) continue;
      const list = got.stack.placed;
      const at = state?.get(cell) || { index: 0, from: 0 };
      const fresh = start === r && !partial;
      // Where this row begins inside the cell's text
      const from = !partial && !fresh && atTop && list[at.index] && list[at.index].y + got.shift < at.from ? list[at.index].y + got.shift : at.from;
      const lead = fresh || atTop || partial ? rule + cell.pad[1] : 0;
      let index = at.index;
      if (split) {
        const limit = from + room - lead - cell.pad[3] + EPS;
        while (index < list.length && list[index].y + got.shift + list[index].frag.h <= limit) index++;
        while (index > at.index && index < list.length && list[index].frag.keep) index--;
        if (index === at.index && index < list.length && at.index === 0) return null;
        if (index < list.length && (lastRow || index > at.index)) remaining = remaining || lastRow;
        const bottom = index > at.index ? list[index - 1].y + got.shift + list[index - 1].frag.h - from : 0;
        height = Math.max(height, lead + bottom + cell.pad[3]);
      } else if (lastRow) index = list.length;
      else while (index < list.length && list[index].y + got.shift + list[index].frag.h <= from + row.h - lead) index++;
      drawings.push({ cell, from: from - lead, items: list.slice(at.index, index), stack: got.stack, shift: got.shift });
      next.set(cell, { index, from: split && list[index] ? list[index].y + got.shift : from + row.h - lead });
    }
    if (split) height = Math.min(Math.max(height, 1), Math.max(room, 1));

    for (const cell of cells) {
      const x1 = laid.edges[cell.col];
      const x2 = laid.edges[Math.min(laid.edges.length - 1, cell.col + cell.span)];
      if (cell.fill) under.push({ t: 'rect', x: x1, y: 0, w: x2 - x1, h: height, fill: cell.fill });
      const got = laid.stacks.get(cell)!;
      const start = table.rows.findIndex((q) => q.cells.includes(cell));
      if (got.rotated && start === r && !partial) {
        const full = laid.tops[Math.min(table.rows.length, r + cell.rowSpan)] - laid.tops[r];
        const across = x2 - x1 - cell.pad[0] - cell.pad[2];
        const spare = across - got.rotated.h;
        const push = cell.align === 'center' ? spare / 2 : cell.align === 'bottom' ? spare : 0;
        const m: Matrix = cell.direction === 'ccw'
          ? [0, -1, 1, 0, x1 + cell.pad[0] + push, full - cell.pad[3]]
          : [0, 1, -1, 0, x2 - cell.pad[2] - push, rule + cell.pad[1]];
        ops.push({ t: 'group', m, ops: this.stackOps(got.stack, got.rotated.w) });
        notes.push(...got.stack.notes);
      }
    }
    const clips = table.rows[r].exact;
    for (const d of drawings) {
      const x = laid.edges[d.cell.col] + d.cell.pad[0];
      const w = laid.edges[Math.min(laid.edges.length - 1, d.cell.col + d.cell.span)] - laid.edges[d.cell.col] - d.cell.pad[0] - d.cell.pad[2];
      const first = d.items[0] && d.items[0] === d.stack.placed[0];
      const inner = this.stackOps({ ...d.stack, placed: d.items, behind: first ? d.stack.behind : [], front: first ? d.stack.front : [] }, w);
      const moved: Op = { t: 'at', x, y: d.shift - d.from, ops: inner };
      const over = d.items.some((p) => p.y + d.shift - d.from + p.frag.h > height + 1);
      if (clips && over && d.cell.rowSpan === 1) ops.push({ t: 'group', m: [1, 0, 0, 1, 0, 0], ops: [moved], clip: `M${x - d.cell.pad[0]} 0 h${w + d.cell.pad[0] + d.cell.pad[2]} v${height + 1} h${-(w + d.cell.pad[0] + d.cell.pad[2])} Z` });
      else ops.push(moved);
      notes.push(...d.items.flatMap((p) => p.frag.notes));
    }

    // Lines between cells: the stronger of the two neighbours' borders
    const cols = laid.edges.length - 1;
    const across = (pick: (c: number) => BorderSide | undefined, y: number, out: Op[]) => {
      for (let c = 0; c < cols; ) {
        const side = pick(c);
        let e = c + 1;
        while (e < cols && JSON.stringify(pick(e)) === JSON.stringify(side)) e++;
        if (side?.on) {
          const ends = (k: number) => {
            const v = Math.max(sideWidth(strongest(laid.owner[r][k - 1]?.right, laid.owner[r][k]?.left)));
            return v / 2;
          };
          const yy = y + sideWidth(side) / 2;
          out.push(...borderLine(side, laid.edges[c] - ends(c), yy, laid.edges[e] + ends(e), yy));
        }
        c = e;
      }
    };
    across(
      (c) => {
        const here = laid.owner[r][c];
        const above = laid.owner[r - 1]?.[c];
        if (here && here === above) return atTop || partial ? here.top || above.bottom : undefined;
        return strongest(above?.bottom, here?.top);
      },
      0,
      lines,
    );
    const closes = r === table.rows.length - 1 && !remaining;
    const closing = (c: number) => laid.owner[r][c]?.bottom;
    if (closes) across((c) => strongest(closing(c), undefined), height, lines);
    else across((c) => strongest(closing(c), laid.owner[r + 1]?.[c] === laid.owner[r][c] ? undefined : laid.owner[r + 1]?.[c]?.top), height, tail);
    for (let c = 0; c <= cols; c++) {
      const [a, b] = [laid.owner[r][c - 1], laid.owner[r][c]];
      if (a && a === b) continue;
      const side = strongest(a?.right, b?.left);
      if (side) lines.push(...borderLine(side, laid.edges[c], 0, laid.edges[c], height + (closes ? laid.bottomRule : 0)));
    }
    return { ops: [...under, ...ops, ...lines], tail, h: height + (closes ? laid.bottomRule : 0), notes, next, remaining };
  }

  /** The next row of a table, or as much of it as fits. Null when nothing fits and the row should move on. */
  private tableRow(blocks: Block[], pos: Pos, env: Env, avail: number, atTop: boolean): Frag | null {
    const table = blocks[pos.b] as Table;
    const laid = this.table(table, env);
    const r = pos.n;
    const row = table.rows[r];
    const ops: Op[] = [];
    let head = 0;
    const heads = table.headerRows;
    const headH = laid.tops[heads];
    if (atTop && heads > 0 && r >= heads && headH < env.page.h * 0.35 && avail !== Infinity) {
      for (let k = 0; k < heads; k++) {
        const got = this.rowOps(table, laid, k, undefined, Infinity, false, false, k === 0)!;
        ops.push({ t: 'at', x: 0, y: laid.tops[k], ops: got.ops });
      }
      head = headH;
    }
    const room = avail - head;
    const top = atTop && head === 0;
    const closes = r === table.rows.length - 1 ? laid.bottomRule : 0;
    let got = pos.partial ? null : this.rowOps(table, laid, r, pos.cells, Infinity, false, false, top);
    if (!got || got.h - closes > room + EPS) {
      const splits = !row.exact && (!row.cantSplit || atTop) && ![...laid.stacks].some(([c, s]) => s.rotated && row.cells.includes(c));
      const part = room > 8 && (splits || pos.partial) ? this.rowOps(table, laid, r, pos.cells, room, true, Boolean(pos.partial), top) : null;
      if (part && (part.remaining || pos.partial || part.h <= room + EPS)) got = part;
      else if (!atTop) return null;
      else if (!got) got = this.rowOps(table, laid, r, pos.cells, Infinity, false, true, top)!;
    }
    ops.push({ t: 'at', x: 0, y: head, ops: got.ops });
    const done = !got.remaining;
    const last = done && r === table.rows.length - 1;
    const prev = blocks[pos.b - 1];
    const next: Pos = last
      ? { b: pos.b + 1, i: 0, c: 0, n: 0 }
      : { b: pos.b, i: 0, c: 0, n: done ? r + 1 : r, cells: got.next, partial: !done };
    return {
      h: head + got.h,
      gap: r === 0 && prev?.type === 'par' && !pos.partial ? prev.after : 0,
      topGap: 0,
      ops: [{ t: 'at', x: laid.x, y: 0, ops }],
      pos,
      next,
      keep: pos.partial ? false : r === 0 ? prev?.type === 'par' && prev.keepNext : r <= heads || table.rows[r - 1].keepNext,
      notes: got.notes,
      table,
      row: r,
      tail: got.tail.length > 0 ? [{ t: 'at', x: laid.x, y: head, ops: got.tail }] : undefined,
      anchors: [],
    };
  }

  // --------------------------------------------------------- text containers
  protected nextFrag(blocks: Block[], pos: Pos, env: Env, avail: number, y: number, atTop: boolean): Frag | null {
    return blocks[pos.b].type === 'par' ? this.paragraph(blocks, pos, env, y, atTop) : this.tableRow(blocks, pos, env, avail, atTop);
  }

  /** Lay out text that is not split over pages: a cell, text box, header, footer or note. */
  stack(blocks: Block[], env: Env): Stack {
    const out: Stack = { placed: [], h: 0, behind: [], front: [], notes: [], floats: [...env.floats] };
    const inner: Env = { ...env, floats: out.floats };
    let pos: Pos = { b: 0, i: 0, c: 0, n: 0 };
    let y = 0;
    while (pos.b < blocks.length) {
      const block = blocks[pos.b];
      if (block.type === 'par' && block.filler) {
        pos = { b: pos.b + 1, i: 0, c: 0, n: 0 };
        continue;
      }
      if (block.type === 'table' && block.rows.length === 0) {
        pos = { b: pos.b + 1, i: 0, c: 0, n: 0 };
        continue;
      }
      if (block.type === 'par' && pos.i === 0 && pos.c === 0) {
        const { gap } = this.gapAbove(blocks, pos.b);
        for (const p of block.pieces) {
          if (p.anchor && p.anchor.wrap !== 'none') out.floats.push(this.float(p.anchor, inner, y + gap, y + gap));
        }
      }
      const frag = this.nextFrag(blocks, pos, inner, Infinity, y, false)!;
      const top = y + frag.gap;
      out.placed.push({ frag, x: env.x, y: top, gap: frag.gap, floats: [] });
      for (const a of frag.anchors) {
        const f = out.floats.find((q) => q.id === a.id) || this.float(a, inner, top, top);
        const drawn: Op = { t: 'at', x: f.x, y: f.y, ops: this.art(a.art).ops };
        (a.behind ? out.behind : out.front).push(drawn);
      }
      out.notes.push(...frag.notes);
      y = top + frag.h;
      pos = frag.next;
    }
    const last = blocks[blocks.length - 1];
    if (last?.type === 'par' && !last.filler) y += last.after;
    // Text wraps around a floating picture in the same cell, so the cell is at least as tall as the picture
    if (env.nested) for (const f of out.floats) if (f.anchor.wrap !== 'none') y = Math.max(y, f.y + f.h);
    out.h = y;
    return out;
  }

  stackOps(stack: Stack, width: number): Op[] {
    const box = this.boxOps(stack.placed, { x: stack.placed[0]?.x || 0, w: width });
    return [
      ...stack.behind,
      ...box.under,
      ...stack.placed.map((p, i): Op => {
        const joined = stack.placed[i + 1]?.frag.table === p.frag.table;
        return { t: 'at', x: p.x, y: p.y, ops: p.frag.tail && !joined ? [...p.frag.ops, ...p.frag.tail] : p.frag.ops };
      }),
      ...box.over,
      ...stack.front,
    ];
  }

  // -------------------------------------------------------- floating objects
  /** Marks of a picture or shape with its text, and its height once it has grown to fit that text. */
  art(art: Art): { ops: Op[]; h: number } {
    let h = art.h;
    let text: Op[] = [];
    if (art.text) {
      const { inset, vertical, anchor, noWrap } = art.text;
      const [bw, bh] = vertical ? [art.h, art.w] : [art.w, art.h];
      const room = Math.max(4, bw - inset[0] - inset[2]);
      const w = noWrap ? Math.max(room, this.naturalWidth(art.text.blocks).max) : room;
      const env: Env = {
        x: 0, w, overhang: 0, origin: [0, 0], nested: true, floats: [],
        page: { w: bw, h: bh, margins: [0, 0, 0, 0], odd: true },
      };
      const stack = art.text.chain && art.text.chain.boxes.length > 1 ? this.chainPart(art.text.chain, env) : this.stack(art.text.blocks, env);
      const need = stack.h + inset[1] + inset[3];
      if (art.text.grows && !vertical && need > h) h = need;
      const spare = (vertical ? bh : h) - need;
      const y = inset[1] + (anchor === 'center' ? spare / 2 : anchor === 'bottom' ? spare : 0);
      const lead = art.text.blocks[0];
      const share = lead?.type === 'par' && !vertical ? ({ left: 0, center: 0.5, right: 1, justify: 0 } as const)[lead.align] : 0.5;
      const x = inset[0] + (room - w) * share;
      const ops = this.stackOps(stack, w);
      const m: Matrix | null = vertical === 'cw' ? [0, 1, -1, 0, art.w, 0] : vertical === 'ccw' ? [0, -1, 1, 0, 0, art.h] : null;
      // Text taller than its shape starts at the top edge instead of running out above it
      const placed: Op = { t: 'at', x, y: spare < 0 ? Math.max(Math.min(inset[1], y + 0), anchor === 'top' ? inset[1] : 0) : y, ops };
      text = [m ? { t: 'group', m, ops: [placed] } : placed];
    }
    const ops: Op[] = [
      ...(art.draw ? art.draw(art.w, h) : []),
      ...(art.parts || []).map((p): Op => ({ t: 'group', m: p.m, ops: this.art(p.art).ops })),
      ...text,
    ];
    return { ops, h };
  }

  /** The part of a running text that falls in one of several linked text boxes. */
  private chainPart(chain: NonNullable<TextBox['chain']>, env: Env): Stack {
    const full = this.stack(chain.boxes[0]?.blocks || [], env);
    let from = 0;
    for (let k = 0; k < chain.boxes.length; k++) {
      const top = full.placed[from]?.y || 0;
      let to = from;
      const room = (chain.boxes[k]?.height || 0) + 2;
      while (to < full.placed.length && (k === chain.boxes.length - 1 || full.placed[to].y - top + full.placed[to].frag.h - (full.placed[to].frag.slack || 0) <= room)) to++;
      if (k === chain.index) {
        const placed = full.placed.slice(from, to).map((p) => ({ ...p, y: p.y - top }));
        const last = placed[placed.length - 1];
        return { ...full, placed, h: last ? last.y + last.frag.h : 0, ...(k > 0 ? { behind: [], front: [] } : {}) };
      }
      from = to;
    }
    return { ...full, placed: [], h: 0, behind: [], front: [] };
  }

  /** Work out where a floating object goes, in the coordinates of the text that holds it. */
  protected float(anchor: Anchor, env: Env, paraY: number, lineY: number): Float {
    const { page, origin } = env;
    const [ml, mt, mr, mb] = page.margins;
    const h = this.art(anchor.art).h;
    const w = anchor.art.w;
    const inside = page.odd ? 'left' : 'right';
    const place = (p: AxisPosition, start: number, size: number, item: number) => {
      let align = p.align;
      if (align === 'inside') align = inside === 'left' ? 'left' : 'right';
      if (align === 'outside') align = inside === 'left' ? 'right' : 'left';
      if (align === 'center') return start + (size - item) / 2;
      if (align === 'right' || align === 'bottom') return start + size - item;
      if (align) return start;
      return start + (p.percent !== undefined ? p.percent * size : p.offset || 0);
    };
    const column: [number, number] = [env.x + origin[0], env.w];
    const areaH = ((): [number, number] => {
      if (env.nested) return column;
      switch (anchor.h.from) {
        case 'page': return [0, page.w];
        case 'margin': return [ml, page.w - ml - mr];
        case 'leftMargin': return [0, ml];
        case 'rightMargin': return [page.w - mr, mr];
        case 'insideMargin': return page.odd ? [0, ml] : [page.w - mr, mr];
        case 'outsideMargin': return page.odd ? [page.w - mr, mr] : [0, ml];
        default: return column;
      }
    })();
    const own = anchor.v.from === 'line' ? lineY : paraY;
    const areaV = ((): [number, number] => {
      if (env.nested) return [anchor.v.from === 'paragraph' || anchor.v.from === 'line' ? own : 0, 0];
      switch (anchor.v.from) {
        case 'page': return [0, page.h];
        case 'margin': return [mt, page.h - mt - mb];
        case 'topMargin': return [0, mt];
        case 'bottomMargin': return [page.h - mb, mb];
        default: return [own + origin[1], 0];
      }
    })();
    const x = place(anchor.h, areaH[0], areaH[1], w);
    let y = place(anchor.v, areaV[0], areaV[1], areaV[1] === 0 ? 0 : h);
    // An object tied to a paragraph near the end of a page moves up rather than off the page
    if (!env.nested && anchor.wrap !== 'none' && areaV[1] === 0 && y + h > page.h) y = Math.max(0, page.h - h);
    return { id: anchor.id, x: x - origin[0], y: y - (env.nested ? 0 : origin[1]), w, h, anchor };
  }
}

interface Column {
  x: number;
  w: number;
}

interface PageState {
  out: PageOut;
  top: number;
  bottom: number;
  margins: [number, number, number, number];
  floats: Float[];
  behind: Array<{ z: number; op: Op }>;
  front: Array<{ z: number; op: Op }>;
  body: Op[];
  /** Finished columns and the one being filled. */
  regions: Array<{ columns: Column[]; filled: Placed[][]; top: number }>;
  notes: { items: Placed[][]; h: number };
}

/** Lays out the main text page by page. */
class Paginator extends TextLayout {
  readonly pages: PageOut[] = [];
  private states: PageState[] = [];
  private page!: PageState;
  private section = 0;
  private pos: Pos = { b: 0, i: 0, c: 0, n: 0 };
  private col = 0;
  private placed: Placed[] = [];
  private y = 0;
  private carriedNotes: Placed[][] = [];
  private starts = new Map<number, number>();
  /** Positions of wrapped objects found while laying out a page, used when the page is laid out again. */
  private known: Float[] = [];
  private redo = 0;
  private entry!: { pos: Pos; section: number; carried: Placed[][]; shown: number; hard: boolean };
  private started: { section: number; fresh: boolean } = { section: 0, fresh: true };
  private storyCache = new Map<Block[], Map<string, Stack>>();

  run(): PageOut[] {
    const { blocks, sections } = this.doc;
    let k = 0;
    blocks.forEach((b, i) => {
      if (b.type === 'par' && b.endsSection !== undefined && k + 1 < sections.length) this.starts.set(i + 1, ++k);
    });
    this.newPage(true);
    let guard = 0;
    while (this.pos.b < blocks.length) {
      if (++guard > 400_000) throw new Error('The document could not be laid out.');
      const { pos } = this;
      const fresh = pos.i === 0 && pos.c === 0 && pos.n === 0 && !pos.partial;
      if (fresh && this.starts.get(pos.b) !== undefined && this.starts.get(pos.b) !== this.section) {
        this.startSection(this.starts.get(pos.b)!);
        continue;
      }
      const block = blocks[pos.b];
      if (block.type === 'par' && fresh) {
        if (block.filler) {
          this.pos = { b: pos.b + 1, i: 0, c: 0, n: 0 };
          continue;
        }
        if (block.breakBefore && !(this.placed.length === 0 && this.col === 0 && this.isFull())) {
          this.newPage();
          continue;
        }
      }
      if (block.type === 'table') {
        if (block.rows.length === 0) {
          this.pos = { b: pos.b + 1, i: 0, c: 0, n: 0 };
          continue;
        }
        if (block.rows[pos.n].breakBefore && !pos.partial && !(this.placed.length === 0 && this.col === 0 && this.isFull())) {
          this.newPage();
          continue;
        }
      }
      this.step();
    }
    const trailing = this.starts.get(blocks.length);
    if (trailing !== undefined && sections[trailing].start === 'continuous') this.closeRegion(true);
    this.finishPage();
    this.finish();
    return this.pages;
  }

  private get region() {
    return this.page.regions[this.page.regions.length - 1];
  }

  private get column(): Column {
    return this.region.columns[this.col];
  }

  private isFull(): boolean {
    return this.region.top <= this.page.top + 1;
  }

  private get geometry(): Section {
    return this.doc.sections[this.section];
  }

  private env(): Env {
    const { out, margins, floats } = this.page;
    const { x, w } = this.column;
    return {
      x, w, floats,
      overhang: this.region.columns.length > 1 ? 0 : Math.max(0, margins[2] - 4),
      page: { w: out.width, h: out.height, margins, odd: out.shown % 2 === 1 },
      origin: [0, 0],
      nested: false,
      grid: this.geometry.grid,
    };
  }

  private step(): void {
    const { blocks } = this.doc;
    const { pos, page } = this;
    const env = this.env();
    const atTop = this.placed.length === 0;
    const block = blocks[pos.b];
    const added: Float[] = [];
    const afterBreak = block.type === 'par' && pos.i > 0 && pos.c === 0 && /^(page|column)Break$/.test(block.pieces[pos.i - 1].kind);
    if (block.type === 'par' && ((pos.i === 0 && pos.c === 0) || afterBreak)) {
      const space = afterBreak ? 0 : this.spaceAbove(pos.b, atTop);
      const stop = block.pieces.findIndex((p, k) => k >= pos.i && /^(page|column)Break$/.test(p.kind));
      for (const p of block.pieces.slice(pos.i, stop < 0 ? undefined : stop)) {
        if (!p.anchor || p.anchor.wrap === 'none') continue;
        const f = this.float(p.anchor, env, this.y + space, this.y + space);
        if (p.anchor.table && this.inlineTable(block, p, f, pos.b)) return;
        const seen = page.floats.findIndex((q) => q.id === f.id);
        if (seen >= 0) {
          const old = page.floats[seen];
          if (Math.abs(old.y - f.y) + Math.abs(old.x - f.x) > 1 && this.redo < 4) return this.repeatPage(f);
          continue;
        }
        // The object also moves text that is already on this page, so the page starts again with it in place
        const [gl, gt, gr] = f.anchor.gap;
        const touches = [...page.regions.flatMap((q) => q.filled.flat()), ...this.placed].some(
          (q) => q.y + q.frag.h > f.y - gt + 1 && q.y < f.y + f.h && q.x < f.x + f.w + gr && q.x + this.column.w > f.x - gl,
        );
        if (touches && this.redo < 4) return this.repeatPage(f);
        page.floats.push(f);
        added.push(f);
      }
    }

    const noteRoom = page.notes.h;
    const bottom = page.bottom - noteRoom;
    const frag = this.nextFrag(blocks, pos, env, bottom - this.y - (atTop ? 0 : this.gapFor(blocks, pos)), this.y, atTop);
    const gap = frag ? (atTop ? (this.startsPageHard ? frag.topGap : pos.b === 0 ? frag.topGap : 0) : frag.gap) : 0;
    const newNotes = frag ? frag.notes.map((id) => this.note(id)).filter((n): n is Stack => Boolean(n)) : [];
    const needed = newNotes.reduce((s, n) => s + n.h, 0) + (newNotes.length > 0 && noteRoom === 0 ? 10 : 0);
    const over = !frag ? Infinity : this.y + gap + frag.h - (frag.slack || 0) - (bottom - needed);
    const skippable = frag?.par && frag.first && frag.last && frag.par.pieces.length === 0 && this.canDrop(pos.b);
    if (frag && over > EPS && skippable && !atTop) frag.h = Math.max(0, bottom - this.y - gap);
    else if (!frag || over > EPS) {
      const force = atTop && this.isFull();
      const partNote = frag && newNotes.length > 0 && this.y + gap + frag.h + 30 < bottom && needed > (page.bottom - page.top) * 0.4;
      if (!(force && frag) && !partNote) {
        for (const f of added) page.floats.splice(page.floats.indexOf(f), 1);
        this.overflow(frag);
        return;
      }
    }
    if (!frag) return;
    this.addNotes(newNotes, this.y + gap + frag.h);
    const y = this.y + gap;
    this.placed.push({ frag, x: this.column.x, y, gap, floats: added });
    for (const a of frag.anchors) {
      const f = page.floats.find((q) => q.id === a.id) || this.float(a, env, this.paragraphTop(frag, y), y);
      if (a.wrap === 'none') added.push(f);
    }
    this.y = y + frag.h;
    this.pos = frag.next;
    this.startsPageHard = false;
    if (frag.breakAfter) {
      const more = this.pos.b < blocks.length;
      if (frag.breakAfter === 'column' && this.col + 1 < this.region.columns.length) this.nextColumn();
      else if (more) {
        this.newPage();
        this.brokeByHand = true;
      }
    }
  }

  private startsPageHard = true;
  /** The page began with a page break typed into the text. */
  private brokeByHand = false;

  /** Put a floating table into the text when it is too tall for the rest of the page, so that it can be split. */
  private inlineTable(par: Par, piece: Piece, f: Float, b: number): boolean {
    const { page } = this;
    const table = piece.anchor!.table!;
    const tied = /^(paragraph|line)$/.test(piece.anchor!.v.from);
    if (f.h <= page.bottom - page.top && (!tied || this.y + (piece.anchor!.v.offset || 0) + f.h <= page.bottom + 1)) return false;
    par.pieces = par.pieces.filter((p) => p !== piece);
    par.lines = undefined;
    this.doc.blocks.splice(b, 0, { ...table, x: f.x - this.column.x, align: 'left' });
    this.starts = new Map([...this.starts].map(([at, s]) => [at > b ? at + 1 : at, s]));
    return true;
  }

  private gapFor(blocks: Block[], pos: Pos): number {
    const prev = blocks[pos.b - 1];
    return blocks[pos.b].type === 'table' && pos.n === 0 && !pos.partial && prev?.type === 'par' ? prev.after : 0;
  }

  private spaceAbove(b: number, atTop: boolean): number {
    const blocks = this.doc.blocks;
    const par = blocks[b] as Par;
    if (atTop) return this.startsPageHard || b === 0 ? (this.doc.settings.compat >= 15 && b > 0 ? 0 : par.before) : 0;
    const prev = blocks[b - 1];
    const above = prev?.type === 'par' ? prev.after : 0;
    return this.doc.settings.collapseSpacing ? Math.max(above, par.before) : above + par.before;
  }

  private paragraphTop(frag: Frag, y: number): number {
    if (frag.first) return y;
    const start = this.placed.find((p) => p.frag.par === frag.par && p.frag.first);
    return start ? start.y : y;
  }

  /** Empty paragraphs that only close a section or follow the last table do not get a page of their own. */
  private canDrop(b: number): boolean {
    const { blocks } = this.doc;
    const par = blocks[b] as Par;
    return par.endsSection !== undefined || (b === blocks.length - 1 && blocks[b - 1]?.type === 'table');
  }

  private overflow(frag: Frag | null): void {
    let cut = -1;
    if (!frag || !frag.keep) cut = this.placed.length;
    else for (let j = this.placed.length - 1; j >= 1 && cut < 0; j--) if (!this.placed[j].frag.keep) cut = j;
    if (cut < 0) cut = this.placed.length > 0 && !this.isFull() && !this.placed[0].frag.keep ? 0 : this.placed.length;
    const moved = this.placed.splice(cut);
    if (moved.length > 0) {
      this.pos = moved[0].frag.pos;
      const gone = new Set(moved.flatMap((m) => m.floats.map((f) => f.id)));
      this.page.floats = this.page.floats.filter((f) => !gone.has(f.id));
      const ids = moved.flatMap((m) => m.frag.notes).length;
      if (ids > 0) this.dropNotes(ids);
    }
    this.nextColumn();
  }

  private nextColumn(): void {
    if (this.col + 1 < this.region.columns.length) {
      this.region.filled[this.col] = this.placed;
      this.placed = [];
      this.col += 1;
      this.y = this.region.top;
    } else this.newPage(false, true);
  }

  // ------------------------------------------------------------- footnotes
  private note(id: string): Stack | null {
    const blocks = this.doc.notes.get(id);
    if (!blocks) return null;
    const { out, margins } = this.page;
    const w = out.width - margins[0] - margins[2];
    return this.stack(blocks, { x: 0, w, overhang: 0, origin: [0, 0], nested: true, floats: [], page: { w: out.width, h: out.height, margins, odd: true } });
  }

  private addNotes(notes: Stack[], textEnd: number): void {
    for (const note of notes) {
      const head = this.page.notes.items.length === 0 ? 10 : 0;
      const room = this.page.bottom - this.page.notes.h - head - textEnd;
      let fit = note.placed;
      if (note.h > room + EPS) {
        // Too long for this page: the rest continues at the bottom of the next one
        const n = Math.max(1, note.placed.filter((p) => p.y + p.frag.h <= room).length);
        fit = note.placed.slice(0, n);
        if (n < note.placed.length) this.carriedNotes.push(note.placed.slice(n));
      }
      this.page.notes.items.push(fit);
      const last = fit[fit.length - 1];
      this.page.notes.h += head + (last ? (fit === note.placed ? note.h : last.y + last.frag.h) : 0);
    }
  }

  private dropNotes(count: number): void {
    const { notes } = this.page;
    const height = (list: Placed[]) => (list.length ? list[list.length - 1].y + list[list.length - 1].frag.h - list[0].y : 0);
    for (let i = 0; i < count; i++) {
      const gone = notes.items.pop();
      if (gone) notes.h -= height(gone);
    }
    if (notes.items.length === 0) notes.h = 0;
    this.carriedNotes = [];
  }

  // ----------------------------------------------------------------- pages
  private story(blocks: Block[] | null, sect: Section, margins: [number, number, number, number], y: number, odd: boolean): Stack | null {
    if (!blocks || blocks.length === 0) return null;
    const w = sect.width - margins[0] - margins[2];
    let byKey = this.storyCache.get(blocks);
    if (!byKey) this.storyCache.set(blocks, (byKey = new Map()));
    const key = `${w.toFixed(1)}|${y.toFixed(1)}|${odd}`;
    let hit = byKey.get(key);
    if (!hit) {
      hit = this.stack(blocks, {
        x: 0, w, overhang: Math.max(0, margins[2] - 4), origin: [margins[0], y], nested: false, floats: [],
        page: { w: sect.width, h: sect.height, margins, odd },
      });
      byKey.set(key, hit);
    }
    return hit;
  }

  /** Books swap the inner and outer margins on even pages. */
  private pageMargins(sect: Section, shown: number): [number, number, number, number] {
    const [l, t, r, b] = sect.margins;
    return this.doc.settings.mirrorMargins && shown % 2 === 0 ? [r, t, l, b] : [l, t, r, b];
  }

  private storyBlocks(out: PageOut, which: 'headers' | 'footers'): Block[] | null {
    const sect = this.doc.sections[out.section];
    const set = sect[which];
    if (sect.titlePage && out.sectionFirst) return set.first;
    if (this.doc.settings.evenAndOdd && out.shown % 2 === 0) return set.even;
    return set.default;
  }

  private shownNumber(fresh: boolean, sect: Section): number {
    const before = this.pages.length > 0 ? this.pages[this.pages.length - 1].shown : 0;
    if (fresh && sect.pageStart !== undefined) return sect.pageStart;
    return before + 1;
  }

  private newPage(hard = true, soft = false): void {
    this.brokeByHand = false;
    if (this.page && !this.page.out.blank) this.finishPage();
    const sect = this.geometry;
    const fresh = this.started.fresh;
    this.started.fresh = false;
    this.entry = { pos: this.pos, section: this.section, carried: this.carriedNotes, shown: this.shownNumber(fresh, sect), hard: hard && !soft };
    this.known = [];
    this.redo = 0;
    this.startsPageHard = hard && !soft;
    this.openPage(fresh);
  }

  private openPage(sectionFirst: boolean): void {
    const sect = this.geometry;
    const { shown } = this.entry;
    const out: PageOut = {
      width: sect.width, height: sect.height, section: this.section, shown, label: formatNumber(shown, sect.pageFormat),
      sectionFirst, blank: false, ops: [],
    };
    const margins = this.pageMargins(sect, shown);
    const header = this.story(this.storyBlocks(out, 'headers'), sect, margins, sect.headerDist, shown % 2 === 1);
    const footer = this.story(this.storyBlocks(out, 'footers'), sect, margins, 0, shown % 2 === 1);
    let top = margins[1];
    let bottom = margins[3];
    if (header && !sect.fixedTop) top = Math.max(top, sect.headerDist + header.h);
    if (footer && !sect.fixedBottom) bottom = Math.max(bottom, sect.footerDist + footer.h);
    // Never let a very tall header or footer squeeze the text off the page
    if (top + bottom > sect.height - 72) {
      top = Math.min(top, Math.max(margins[1], sect.height * 0.5));
      bottom = Math.min(bottom, Math.max(margins[3], sect.height - top - 72));
    }
    const floats: Float[] = [];
    if (header) floats.push(...header.floats.filter((f) => f.anchor.wrap !== 'none').map((f) => ({ ...f, x: f.x + margins[0], y: f.y + sect.headerDist })));
    if (footer) {
      const at = sect.height - sect.footerDist - footer.h;
      floats.push(...footer.floats.filter((f) => f.anchor.wrap !== 'none').map((f) => ({ ...f, x: f.x + margins[0], y: f.y + at })));
    }
    floats.push(...this.known);
    this.page = {
      out, top, bottom: sect.height - bottom, margins, floats, behind: [], front: [], body: [], regions: [], notes: { items: [], h: 0 },
    };
    this.pages.push(out);
    this.states.push(this.page);
    const carried = this.carriedNotes;
    this.carriedNotes = [];
    for (const list of carried) {
      const base = list[0]?.y || 0;
      const placed = list.map((p) => ({ ...p, y: p.y - base }));
      const last = placed[placed.length - 1];
      this.addNotes([{ placed, h: last ? last.y + last.frag.h : 0, behind: [], front: [], notes: [], floats: [] }], this.page.top + (this.page.bottom - this.page.top) * 0.3);
    }
    this.openRegion(this.page.top);
  }

  private openRegion(top: number): void {
    const sect = this.geometry;
    let x = this.page.margins[0];
    const columns = (sect.rtl ? [...sect.columns].reverse() : sect.columns).map((c) => {
      const col = { x, w: c.w };
      x += c.w + c.gap;
      return col;
    });
    if (sect.rtl) columns.reverse();
    this.page.regions.push({ columns, filled: [], top });
    this.col = 0;
    this.placed = [];
    this.y = top;
  }

  /** Lay the current page out again with a floating object in place from the start. */
  private repeatPage(f: Float): void {
    this.known = [...this.known.filter((q) => q.id !== f.id), f];
    this.redo += 1;
    this.pages.pop();
    this.states.pop();
    this.pos = this.entry.pos;
    this.section = this.entry.section;
    this.carriedNotes = this.entry.carried;
    this.startsPageHard = this.entry.hard;
    this.openPage(this.page.out.sectionFirst);
  }

  private startSection(next: number): void {
    const prev = this.geometry;
    const sect = this.doc.sections[next];
    const sameSheet = Math.abs(prev.width - sect.width) < 1 && Math.abs(prev.height - sect.height) < 1;
    const empty = this.placed.length === 0 && this.region.filled.length === 0 && this.isFull();
    // An empty paragraph that ends its section right after a page break does not get a page of its own
    const only = this.placed.length === 1 && this.region.filled.length === 0 && this.isFull() ? this.placed[0].frag.par : undefined;
    const idle = this.entry.hard && this.brokeByHand && only?.endsSection !== undefined && only.pieces.length === 0;
    if (sect.start === 'continuous' && sameSheet) {
      this.closeRegion(true);
      const y = this.y;
      this.section = next;
      this.started.fresh = sect.pageStart !== undefined;
      this.page.margins = [sect.margins[0], this.page.margins[1], sect.margins[2], this.page.margins[3]];
      this.openRegion(y);
      if (this.page.bottom - this.page.notes.h - y < 12) this.newPage();
      return;
    }
    if (sect.start === 'nextColumn' && sameSheet && this.col + 1 < this.region.columns.length) {
      this.section = next;
      this.nextColumn();
      return;
    }
    this.section = next;
    this.started.fresh = true;
    if (idle || (empty && this.pages.length === 1 && this.pos.b === 0)) {
      this.placed = [];
      this.pages.pop();
      this.states.pop();
      this.newPage();
      return;
    }
    const upcoming = this.shownNumber(true, sect);
    if ((sect.start === 'oddPage' && upcoming % 2 === 0) || (sect.start === 'evenPage' && upcoming % 2 === 1)) {
      if (sect.pageStart === undefined) {
        this.finishPage();
        const out: PageOut = { width: sect.width, height: sect.height, section: next, shown: upcoming, label: formatNumber(upcoming, sect.pageFormat), sectionFirst: false, blank: true, ops: [] };
        this.pages.push(out);
        this.states.push({ out, top: 0, bottom: 0, margins: sect.margins, floats: [], behind: [], front: [], body: [], regions: [], notes: { items: [], h: 0 } });
        this.page = this.states[this.states.length - 1];
      }
    }
    this.newPage();
  }

  /** Finish the columns of the current section, sharing the text out evenly when more text follows below. */
  private closeRegion(balance: boolean): void {
    const region = this.region;
    region.filled[this.col] = this.placed;
    const n = region.columns.length;
    const all = region.filled.flat();
    const even = region.columns.every((c) => Math.abs(c.w - region.columns[0].w) < 0.5);
    if (balance && n > 1 && even && all.length > 1 && !all.some((p) => p.frag.breakAfter || p.floats.length > 0)) {
      const share = (limit: number): Placed[][] | null => {
        const cols: Placed[][] = [[]];
        let y = 0;
        for (let i = 0; i < all.length; i++) {
          const col = cols[cols.length - 1];
          const gap = col.length === 0 ? 0 : all[i].frag.gap;
          if (col.length > 0 && y + gap + all[i].frag.h > limit + EPS) {
            let cut = i;
            while (cut > i - col.length + 1 && all[cut].frag.keep) cut--;
            if (all[cut].frag.keep) cut = i;
            col.splice(col.length - (i - cut));
            if (cols.length === n) return null;
            cols.push([]);
            y = 0;
            i = cut - 1;
            continue;
          }
          y += gap;
          col.push({ ...all[i], gap, y: region.top + y, x: region.columns[cols.length - 1].x });
          y += all[i].frag.h;
        }
        return cols;
      };
      let lo = Math.max(...all.map((p) => p.frag.h));
      let hi = this.page.bottom - region.top;
      let best = share(hi);
      for (let k = 0; k < 24 && best && hi - lo > 0.5; k++) {
        const mid = (lo + hi) / 2;
        const got = share(mid);
        if (got) {
          best = got;
          hi = mid;
        } else lo = mid;
      }
      if (best) region.filled = best;
    }
    this.y = Math.max(region.top, ...region.filled.flat().map((p) => p.y + p.frag.h));
    this.placed = [];
    this.col = 0;
  }

  private finishPage(): void {
    const { page } = this;
    if (page.out.blank) return;
    if (this.placed.length > 0 || this.region.filled.length === 0) this.region.filled[this.col] = this.placed;
    this.placed = [];
    const sect = this.doc.sections[page.out.section];
    const body: Op[] = [];
    let end = page.top;
    for (const region of page.regions) {
      const deepest = Math.max(region.top, ...region.filled.flat().map((p) => p.y + p.frag.h));
      region.filled.forEach((list, c) => {
        if (!list || list.length === 0) return;
        const column = region.columns[c];
        const box = this.boxOps(list, column);
        body.push(...box.under);
        list.forEach((p, i) => {
          const joined = list[i + 1]?.frag.table && list[i + 1].frag.table === p.frag.table;
          body.push({ t: 'at', x: p.x, y: p.y, ops: p.frag.tail && !joined ? [...p.frag.ops, ...p.frag.tail] : p.frag.ops });
          const ids = new Set(p.frag.anchors.map((a) => a.id));
          for (const f of [...p.floats, ...page.floats].filter((q, k, arr) => ids.has(q.id) && arr.findIndex((o) => o.id === q.id) === k)) {
            const op: Op = { t: 'at', x: f.x, y: f.y, ops: this.art(f.anchor.art).ops };
            (f.anchor.behind ? page.behind : page.front).push({ z: f.anchor.z, op });
          }
        });
        body.push(...box.over);
      });
      end = Math.max(end, deepest);
      if (region.columns.length > 1 && this.doc.sections[page.out.section].columnLine) {
        region.columns.slice(1).forEach((c, i) => {
          const x = (region.columns[i].x + region.columns[i].w + c.x) / 2;
          if (region.filled[i + 1]?.length) body.push({ t: 'line', x1: x, y1: region.top, x2: x, y2: deepest, w: 0.5, color: '#000000' });
        });
      }
    }
    const spare = page.bottom - page.notes.h - end;
    const drop = spare > 0 ? (sect.vAlign === 'center' ? spare / 2 : sect.vAlign === 'bottom' ? spare : 0) : 0;
    page.body = drop > 0 ? [{ t: 'at', x: 0, y: drop, ops: body }] : body;
    if (page.notes.items.length > 0) {
      const w = page.out.width - page.margins[0] - page.margins[2];
      let y = page.bottom - page.notes.h;
      page.body.push({ t: 'line', x1: page.margins[0], y1: y + 4, x2: page.margins[0] + Math.min(144, w), y2: y + 4, w: 0.5, color: '#000000' });
      y += 10;
      for (const list of page.notes.items) {
        const base = list[0]?.y || 0;
        page.body.push({ t: 'at', x: page.margins[0], y: y - base, ops: this.stackOps({ placed: list, h: 0, behind: [], front: [], notes: [], floats: [] }, w) });
        const last = list[list.length - 1];
        if (last) y += last.y + last.frag.h - base;
      }
    }
  }

  /** Headers and footers come last, when the number of pages is known. */
  private finish(): void {
    const total = String(this.pages.length);
    const inSection = new Map<number, number>();
    for (const p of this.pages) inSection.set(p.section, (inSection.get(p.section) || 0) + 1);
    for (const state of this.states) {
      const { out } = state;
      const sect = this.doc.sections[out.section];
      const ops: Op[] = [];
      if (this.doc.background) ops.push({ t: 'rect', x: 0, y: 0, w: out.width, h: out.height, fill: this.doc.background });
      if (out.blank) {
        out.ops = ops;
        continue;
      }
      const margins = this.pageMargins(sect, out.shown);
      const values = { PAGE: out.label, NUMPAGES: total, SECTIONPAGES: String(inSection.get(out.section) || 1) };
      const front: Op[] = [];
      const text: Op[] = [];
      for (const which of ['headers', 'footers'] as const) {
        const source = this.storyBlocks(out, which);
        if (!source) continue;
        const blocks = withFields(source, values);
        const height = which === 'footers' ? this.story(blocks, sect, margins, 0, out.shown % 2 === 1)?.h || 0 : 0;
        const y = which === 'headers' ? sect.headerDist : sect.height - sect.footerDist - height;
        const story = this.story(blocks, sect, margins, y, out.shown % 2 === 1);
        if (!story) continue;
        if (blocks !== source) this.storyCache.delete(blocks);
        const w = out.width - margins[0] - margins[2];
        ops.push({ t: 'at', x: margins[0], y, ops: story.behind });
        text.push({ t: 'at', x: margins[0], y, ops: this.stackOps({ ...story, behind: [], front: [] }, w) });
        front.push({ t: 'at', x: margins[0], y, ops: story.front });
      }
      const sorted = (list: PageState['behind']) => [...list].sort((a, b) => a.z - b.z).map((q) => q.op);
      const frame = this.pageBorders(out, sect);
      ops.push(...(sect.borders?.inFront ? [] : frame), ...text, ...front, ...sorted(state.behind), ...state.body, ...sorted(state.front), ...(sect.borders?.inFront ? frame : []));
      out.ops = ops;
    }
  }

  private pageBorders(out: PageOut, sect: Section): Op[] {
    const b = sect.borders;
    if (!b || (b.pages === 'firstPage' && !out.sectionFirst) || (b.pages === 'notFirstPage' && out.sectionFirst)) return [];
    const { left, top, right, bottom } = b.sides;
    const [ml, mt, mr, mb] = this.pageMargins(sect, out.shown);
    const at = (side: BorderSide | undefined, margin: number) => {
      const space = side?.space || 0;
      const half = sideWidth(side) / 2;
      return b.fromPage ? space + half : margin - space - half;
    };
    const x1 = at(left, ml);
    const y1 = at(top, mt);
    const x2 = out.width - at(right, mr);
    const y2 = out.height - at(bottom, mb);
    return [
      ...(left?.on ? borderLine(left, x1, y1 - sideWidth(top) / 2, x1, y2 + sideWidth(bottom) / 2) : []),
      ...(right?.on ? borderLine(right, x2, y1 - sideWidth(top) / 2, x2, y2 + sideWidth(bottom) / 2) : []),
      ...(top?.on ? borderLine(top, x1, y1, x2, y1) : []),
      ...(bottom?.on ? borderLine(bottom, x1, y2, x2, y2) : []),
    ];
  }
}

export function layoutDocument(doc: DocumentBody): PageOut[] {
  return new Paginator(doc).run();
}

/** Width a block of text needs, for tables and frames that size themselves to their contents. */
export function naturalWidth(blocks: Block[]): { min: number; max: number } {
  return new TextLayout({
    blocks: [], sections: [], notes: new Map(),
    settings: { defaultTab: 36, compat: 15, collapseSpacing: true, evenAndOdd: false, stretchBrokenLines: true },
  }).naturalWidth(blocks);
}
