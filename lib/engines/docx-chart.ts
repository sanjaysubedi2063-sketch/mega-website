import { attr, byLocalName, kid, kids, mixColors, type RunProps } from './docx-model';
import { readFill, readLine } from './docx-shapes';
import type { Art, Op, Span } from './docx-types';

/** Draws the charts stored in Word files from the values saved with them. */

export interface ChartLabel {
  w: number;
  parts: Array<{ text: string; span: Span }>;
}
type Labeller = (text: string, props: RunProps) => Promise<ChartLabel>;

interface Look {
  fill?: Extract<Op, { t: 'path' }>['fill'];
  fillAlpha?: number;
  stroke?: string;
  w?: number;
  dash?: number[];
}

interface Series {
  name: string;
  cats: string[];
  xs: Array<number | null>;
  values: Array<number | null>;
  sizes: Array<number | null>;
  look: Look;
  points: Map<number, Look>;
  marker: string;
  smooth: boolean;
  labels: { value: boolean; percent: boolean; category: boolean; series: boolean; format: string; run: RunProps };
  explode: number;
}

interface Group {
  kind: 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'bubble' | 'radar';
  series: Series[];
  stacked: boolean;
  percent: boolean;
  horizontal: boolean;
  gap: number;
  overlap: number;
  hole: number;
  start: number;
  lines: boolean;
  filled: boolean;
  axisIds: string[];
}

interface Axis {
  el: Element;
  id: string;
  hidden: boolean;
  noLabels: boolean;
  min?: number;
  max?: number;
  major?: number;
  reversed: boolean;
  format: string;
  grid?: Look;
  line: Look;
  run: RunProps;
  title?: { text: string; run: RunProps };
  right: boolean;
}

const val = (el: Element | undefined, name: string) => attr(kid(el, name), 'val');
const on = (el: Element | undefined, name: string) => {
  const k = kid(el, name);
  return Boolean(k) && !/^(0|false)$/.test(attr(k, 'val'));
};

/** Values of a cached list, with gaps where cells were empty. */
function points(ref: Element | undefined): string[] {
  const cache = byLocalName(ref || document.createElement('i'), 'pt');
  const count = Number(attr(ref ? byLocalName(ref, 'ptCount')[0] : undefined, 'val')) || cache.length;
  const out: string[] = Array.from({ length: Math.min(count, 20_000) }, () => '');
  const levels = ref ? byLocalName(ref, 'lvl') : [];
  // With several label rows, the first one belongs to the single columns
  for (const p of levels.length > 0 ? byLocalName(levels[0], 'pt') : cache) out[Number(attr(p, 'idx')) || 0] = kid(p, 'v')?.textContent || '';
  return out;
}

const numbers = (list: string[]) => list.map((v) => (v === '' || !Number.isFinite(Number(v)) ? null : Number(v)));

export function formatValue(v: number, code: string): string {
  const first = code.split(';')[v < 0 && code.split(';').length > 1 ? 1 : 0] || 'General';
  if (/^general$/i.test(first) || !/[0#?]/.test(first)) return String(Math.round(v * 1e6) / 1e6);
  if (/[dmyhs]/i.test(first.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '')) && !/[#0]/.test(first)) return String(v);
  const percent = first.includes('%');
  const decimals = /\.([0#?]+)/.exec(first)?.[1].length || 0;
  const fixed = Math.abs(percent ? v * 100 : v).toFixed(decimals);
  const [whole, rest] = fixed.split('.');
  const grouped = /[#0],[#0]/.test(first) ? whole.replace(/\B(?=(\d{3})+$)/g, ',') : whole;
  const quoted = (s: string) => s.replace(/\[\$([^\]-]*)[^\]]*\]/g, '$1').replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_./g, '').replace(/[*?#,]/g, '');
  const at = first.search(/[#0?]/);
  const end = first.length - Array.from(first).reverse().findIndex((c) => /[#0?]/.test(c));
  return `${v < 0 && first === code.split(';')[0] ? '-' : ''}${quoted(first.slice(0, at)).trim()}${grouped}${rest ? `.${rest}` : ''}${quoted(first.slice(end)).trim()}`;
}

function scale(lo: number, hi: number, ticks: number, axis?: Axis): { min: number; max: number; step: number } {
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) [lo, hi] = [0, 1];
  if (lo > 0 && (hi - lo) / hi > 0.1667) lo = 0;
  if (hi < 0 && (hi - lo) / -lo > 0.1667) hi = 0;
  if (lo === hi) [lo, hi] = lo === 0 ? [0, 1] : [Math.min(0, lo), Math.max(0, hi)];
  const from = axis?.min ?? lo;
  const to = axis?.max ?? hi;
  const raw = (to - from) / Math.max(1, ticks);
  const mag = Math.pow(10, Math.floor(Math.log10(raw || 1)));
  const step = axis?.major || [1, 2, 5, 10].map((m) => m * mag).find((s) => s >= raw * 0.999) || raw || 1;
  const min = axis?.min ?? Math.floor(from / step + 1e-9) * step;
  let max = axis?.max ?? Math.ceil(to / step - 1e-9) * step;
  // Word leaves a little room above the tallest value
  if (axis?.max === undefined && hi > 0 && max - hi < (max - min) * 0.05) max += step;
  return { min, max: max > min ? max : min + step, step };
}

export async function readChart(doc: Document, w: number, h: number, palette: Record<string, string>, label: Labeller): Promise<Art | null> {
  const space = doc.documentElement;
  const chart = kid(space, 'chart');
  const plot = kid(chart, 'plotArea');
  if (!plot) return null;

  const look = (spPr: Element | undefined): Look => {
    if (!spPr) return {};
    const fill = readFill(spPr, palette);
    const line = readLine(kid(spPr, 'ln'), palette);
    return { ...(fill || {}), ...(kid(spPr, 'noFill') ? { fill: 'none' } : {}), ...(kid(spPr, 'ln') ? { stroke: line.stroke || (line.w === 0 ? 'none' : undefined), w: line.w, dash: line.dash?.map((v) => v * (line.w || 1)) } : {}) };
  };
  const runOf = (holder: Element | undefined, base: RunProps): RunProps => {
    const def = byLocalName(holder || document.createElement('i'), 'defRPr')[0] || byLocalName(holder || document.createElement('i'), 'rPr')[0];
    if (!def) return base;
    const c = readFill(def, palette)?.fill;
    return {
      ...base,
      ...(attr(def, 'sz') ? { size: Number(attr(def, 'sz')) / 100 } : {}),
      ...(attr(def, 'b') ? { bold: attr(def, 'b') === '1' } : {}),
      ...(attr(def, 'i') ? { italic: attr(def, 'i') === '1' } : {}),
      ...(typeof c === 'string' ? { color: c } : {}),
      ...(attr(kid(def, 'latin'), 'typeface') && !attr(kid(def, 'latin'), 'typeface').startsWith('+') ? { font: attr(kid(def, 'latin'), 'typeface') } : {}),
    };
  };
  const baseRun = runOf(kid(space, 'txPr'), { size: 10 });
  const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].map((n, i) => palette[n] || ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'][i]);
  const auto = (i: number) => (i < 6 ? accents[i] : mixColors(accents[i % 6], i < 12 ? '#000000' : '#FFFFFF', 0.6));

  const groups: Group[] = [];
  for (const el of kids(plot)) {
    const m = /^(bar|line|area|pie|ofPie|doughnut|scatter|bubble|radar|stock|surface)(3D)?Chart$/.exec(el.localName);
    if (!m) continue;
    const kind = (({ ofPie: 'pie', stock: 'line', surface: 'line' } as Record<string, string>)[m[1]] || m[1]) as Group['kind'];
    const grouping = val(el, 'grouping');
    const readLabels = (d: Element | undefined) => ({
      value: on(d, 'showVal'), percent: on(d, 'showPercent'), category: on(d, 'showCatName'), series: on(d, 'showSerName'),
      format: attr(kid(d, 'numFmt'), 'formatCode'), run: runOf(kid(d, 'txPr'), baseRun),
    });
    const common = readLabels(kid(el, 'dLbls'));
    const series = kids(el, 'ser').map((s): Series => {
      const idx = Number(val(s, 'idx')) || 0;
      const tx = kid(s, 'tx');
      const valuesRef = kid(s, 'val') || kid(s, 'yVal');
      const catRef = kid(s, 'cat') || kid(s, 'xVal');
      const own = look(kid(s, 'spPr'));
      const isLine = kind === 'line' || kind === 'scatter' || kind === 'radar';
      const colour = auto(idx);
      const marker = kid(s, 'marker');
      const dl = kid(s, 'dLbls');
      const code = byLocalName(valuesRef || s, 'formatCode')[0]?.textContent || 'General';
      const labels = dl ? readLabels(dl) : common;
      return {
        name: byLocalName(tx || document.createElement('i'), 'v').map((v) => v.textContent || '').join(' ') || `Series ${idx + 1}`,
        cats: points(catRef), xs: numbers(points(catRef)), values: numbers(points(valuesRef)), sizes: numbers(points(kid(s, 'bubbleSize'))),
        look: isLine ? { stroke: own.stroke ?? colour, w: own.w || (own.stroke === 'none' ? 0 : 2.25), dash: own.dash } : { fill: own.fill ?? colour, fillAlpha: own.fillAlpha, stroke: own.stroke, w: own.w ?? 0.75 },
        points: new Map(kids(s, 'dPt').map((p) => [Number(val(p, 'idx')) || 0, look(kid(p, 'spPr'))])),
        marker: val(marker, 'symbol') || (kind === 'scatter' || (kind === 'line' && on(el, 'marker')) ? 'auto' : 'none'),
        smooth: on(s, 'smooth'),
        labels: { ...labels, format: labels.format && labels.format !== 'General' ? labels.format : labels.percent && !labels.value ? '0%' : code },
        explode: Number(val(s, 'explosion')) || 0,
      };
    });
    groups.push({
      kind, series, stacked: /stacked/i.test(grouping), percent: grouping === 'percentStacked', horizontal: val(el, 'barDir') === 'bar',
      gap: Number(val(el, 'gapWidth') || 150) / 100, overlap: Number(val(el, 'overlap') || 0) / 100, hole: Number(val(el, 'holeSize') || 50) / 100,
      start: Number(val(el, 'firstSliceAng')) || 0,
      lines: kind !== 'scatter' || !/^(marker|none|)$/.test(val(el, 'scatterStyle')) || series.some((s) => (s.look.w || 0) > 0),
      filled: val(el, 'radarStyle') === 'filled',
      axisIds: kids(el, 'axId').map((a) => attr(a, 'val')),
    });
  }
  if (!groups.some((g) => g.series.length > 0)) return null;

  const richText = (el: Element | undefined) => byLocalName(el || document.createElement('i'), 'p').map((p) => byLocalName(p, 't').map((t) => t.textContent || '').join('')).join(' ').trim();
  const axes = new Map<string, Axis>();
  for (const el of kids(plot)) {
    if (!/^(cat|val|date|ser)Ax$/.test(el.localName)) continue;
    const sc = kid(el, 'scaling');
    const num = (n: string, from = sc) => (val(from, n) !== '' ? Number(val(from, n)) : undefined);
    const titleEl = kid(el, 'title');
    axes.set(val(el, 'axId'), {
      el, id: val(el, 'axId'), hidden: on(el, 'delete'), noLabels: val(el, 'tickLblPos') === 'none',
      min: num('min'), max: num('max'), major: num('majorUnit', el), reversed: val(sc, 'orientation') === 'maxMin',
      format: attr(kid(el, 'numFmt'), 'sourceLinked') === '1' ? '' : attr(kid(el, 'numFmt'), 'formatCode'),
      grid: kid(el, 'majorGridlines') ? { stroke: '#D9D9D9', w: 0.75, ...look(kid(kid(el, 'majorGridlines'), 'spPr')) } : undefined,
      line: { stroke: '#BFBFBF', w: 0.75, ...look(kid(el, 'spPr')) },
      run: runOf(kid(el, 'txPr'), baseRun),
      title: titleEl ? { text: richText(titleEl) || 'Axis Title', run: runOf(titleEl, baseRun) } : undefined,
      right: /^(r|t)$/.test(val(el, 'axPos')),
    });
  }

  const ops: Op[] = [];
  const text = (l: ChartLabel, x: number, y: number, align = 0, turn = 0) => {
    // `align` is 0 for left, 0.5 for centred and 1 for right; y is the middle of the letters
    let at = -l.w * align;
    const size = l.parts[0]?.span.size || 10;
    const row: Op[] = l.parts.map((p) => {
      const op: Op = { t: 'text', x: at, y: size * 0.34, s: p.text, f: p.span };
      at += (l.w * p.text.length) / Math.max(1, l.parts.reduce((s, q) => s + q.text.length, 0));
      return op;
    });
    if (!turn) ops.push({ t: 'at', x, y, ops: row });
    else {
      const a = (turn * Math.PI) / 180;
      ops.push({ t: 'group', m: [Math.cos(a), Math.sin(a), -Math.sin(a), Math.cos(a), x, y], ops: row });
    }
  };
  const shape = (d: string, l: Look, box?: [number, number]) => {
    const fill = l.fill && l.fill !== 'none' ? l.fill : undefined;
    const stroke = l.stroke && l.stroke !== 'none' ? l.stroke : undefined;
    if (fill || stroke) ops.push({ t: 'path', d, fill, fillAlpha: l.fillAlpha, stroke, w: stroke ? l.w ?? 0.75 : 0, dash: l.dash, box });
  };
  const line = (x1: number, y1: number, x2: number, y2: number, l: Look) => {
    if (l.stroke && l.stroke !== 'none' && (l.w ?? 0.75) > 0) ops.push({ t: 'line', x1, y1, x2, y2, w: l.w ?? 0.75, color: l.stroke, dash: l.dash });
  };
  const rect = (x: number, y: number, rw: number, rh: number, l: Look) => {
    if (typeof l.fill === 'string' || !l.fill) shape(`M${x} ${y} H${x + rw} V${y + rh} H${x} Z`, l);
    else ops.push({ t: 'at', x, y, ops: [{ t: 'path', d: `M0 0 H${rw} V${rh} H0 Z`, fill: l.fill, box: [Math.abs(rw), Math.abs(rh)] }] });
  };

  const frame = look(kid(space, 'spPr'));
  rect(0, 0, w, h, { fill: '#FFFFFF', ...frame });
  const pad = Math.min(8, w * 0.03);
  let [x1, y1, x2, y2] = [pad, pad, w - pad, h - pad];

  // Title
  const titleEl = kid(chart, 'title');
  const all = groups.flatMap((g) => g.series);
  const heading = titleEl ? richText(titleEl) || (all.length === 1 ? all[0].name : 'Chart Title') : all.length === 1 && !on(chart, 'autoTitleDeleted') && !kid(chart, 'autoTitleDeleted') ? all[0].name : '';
  if (heading) {
    const run = runOf(titleEl, { ...baseRun, size: (baseRun.size || 10) * 1.4, bold: titleEl ? undefined : baseRun.bold });
    const words = heading.split(' ');
    const lines: string[] = [''];
    for (const word of words) {
      const next = `${lines[lines.length - 1]} ${word}`.trim();
      if ((await label(next, run)).w > w * 0.9 && lines[lines.length - 1]) lines.push(word);
      else lines[lines.length - 1] = next;
    }
    for (const l of lines) {
      const size = run.size || 14;
      text(await label(l, run), w / 2, y1 + size * 0.6, 0.5);
      y1 += size * 1.25;
    }
    if (!on(titleEl, 'overlay')) y1 += 5;
  }

  // Legend
  const single = groups.length === 1 && /^(pie|doughnut)$/.test(groups[0].kind);
  const vary = single;
  const legendEl = kid(chart, 'legend');
  const pointLook = (s: Series, i: number): Look => ({ ...s.look, ...(vary ? { fill: auto(i), stroke: '#FFFFFF', w: 0.75 } : {}), ...s.points.get(i) });
  if (legendEl) {
    const run = runOf(kid(legendEl, 'txPr'), baseRun);
    const size = run.size || 10;
    const gone = new Set(kids(legendEl, 'legendEntry').filter((e) => on(e, 'delete')).map((e) => Number(val(e, 'idx'))));
    const entries: Array<{ label: ChartLabel; look: Look; kind: string; marker: string }> = [];
    if (single) for (const [i, c] of groups[0].series[0].cats.entries()) entries.push({ label: await label(c || String(i + 1), run), look: pointLook(groups[0].series[0], i), kind: 'pie', marker: 'none' });
    else for (const g of groups) for (const s of g.series) entries.push({ label: await label(s.name, run), look: s.look, kind: g.kind, marker: s.marker });
    const shown = entries.filter((_, i) => !gone.has(i));
    const key = (e: (typeof shown)[number], x: number, y: number) => {
      if (e.kind === 'line' || e.kind === 'scatter' || e.kind === 'radar') {
        line(x, y, x + 18, y, e.look);
        if (e.marker !== 'none') marker(x + 9, y, 5, e.look.stroke || '#000000', e.marker);
      } else rect(x + 11, y - 3, 6, 6, { ...e.look, stroke: undefined });
    };
    const pos = val(legendEl, 'legendPos') || 'r';
    if (pos === 'b' || pos === 't') {
      const rows: Array<typeof shown> = [[]];
      let used = 0;
      for (const e of shown) {
        const ew = e.label.w + 30;
        if (used + ew > w - 2 * pad && rows[rows.length - 1].length > 0) {
          rows.push([]);
          used = 0;
        }
        rows[rows.length - 1].push(e);
        used += ew;
      }
      const lh = size * 1.5;
      const top = pos === 'b' ? y2 - rows.length * lh : y1;
      rows.forEach((r, k) => {
        let x = (w - r.reduce((s, e) => s + e.label.w + 30, 0)) / 2;
        for (const e of r) {
          key(e, x, top + lh * (k + 0.5));
          text(e.label, x + 21, top + lh * (k + 0.5));
          x += e.label.w + 30;
        }
      });
      if (pos === 'b') y2 = top - 4;
      else y1 = top + rows.length * lh + 4;
    } else {
      const lw = Math.min(w * 0.45, Math.max(0, ...shown.map((e) => e.label.w)) + 28);
      const lh = size * 1.55;
      const x = pos === 'l' ? x1 : x2 - lw;
      const top = pos === 'tr' ? y1 : (y1 + y2) / 2 - (shown.length * lh) / 2;
      shown.forEach((e, i) => {
        key(e, x, top + lh * (i + 0.5));
        text(e.label, x + 21, top + lh * (i + 0.5));
      });
      if (pos === 'l') x1 += lw + 4;
      else x2 -= lw + 4;
    }
  }

  function marker(x: number, y: number, size: number, color: string, kind: string): void {
    const r = size / 2;
    const d = kind === 'square' ? `M${x - r} ${y - r} H${x + r} V${y + r} H${x - r} Z`
      : kind === 'diamond' ? `M${x} ${y - r} L${x + r} ${y} L${x} ${y + r} L${x - r} ${y} Z`
      : kind === 'triangle' ? `M${x} ${y - r} L${x + r} ${y + r} L${x - r} ${y + r} Z`
      : kind === 'x' || kind === 'star' || kind === 'plus' ? `M${x - r} ${y - r} L${x + r} ${y + r} M${x + r} ${y - r} L${x - r} ${y + r}`
      : `M${x - r} ${y} A${r} ${r} 0 1 1 ${x + r} ${y} A${r} ${r} 0 1 1 ${x - r} ${y} Z`;
    ops.push({ t: 'path', d, ...(/^(x|star|plus)$/.test(kind) ? { stroke: color, w: 1 } : { fill: color }) });
  }
  const labelText = (s: Series, i: number, total?: number) => {
    const bits: string[] = [];
    if (s.labels.series) bits.push(s.name);
    if (s.labels.category) bits.push(s.cats[i] || String(i + 1));
    const v = s.values[i];
    if (s.labels.value && v !== null && v !== undefined) bits.push(formatValue(v, s.labels.percent ? 'General' : s.labels.format));
    if (s.labels.percent && total && v !== null && v !== undefined) bits.push(formatValue(v / total, '0%'));
    return bits.join(', ');
  };

  // Pies and rings
  if (single) {
    const g = groups[0];
    const rings = g.kind === 'doughnut' ? g.series : g.series.slice(0, 1);
    const [cx, cy] = [(x1 + x2) / 2, (y1 + y2) / 2];
    const radius = Math.max(5, Math.min(x2 - x1, y2 - y1) / 2 - (rings[0].labels.value || rings[0].labels.percent ? 6 : 2)) * 0.95;
    const inner = g.kind === 'doughnut' ? radius * g.hole : 0;
    for (const [k, s] of rings.entries()) {
      const total = s.values.reduce<number>((a, v) => a + Math.abs(v || 0), 0) || 1;
      const outR = inner + ((radius - inner) * (k + 1)) / rings.length;
      const inR = inner + ((radius - inner) * k) / rings.length;
      let a = ((g.start - 90) * Math.PI) / 180;
      for (const [i, v] of s.values.entries()) {
        const sweep = (Math.abs(v || 0) / total) * 2 * Math.PI;
        if (sweep <= 0) continue;
        const mid = a + sweep / 2;
        const push = (s.explode / 100) * radius * 0.5;
        const [ox, oy] = [cx + Math.cos(mid) * push, cy + Math.sin(mid) * push];
        const at = (r: number, t: number) => `${(ox + r * Math.cos(t)).toFixed(2)} ${(oy + r * Math.sin(t)).toFixed(2)}`;
        const big = sweep > Math.PI ? 1 : 0;
        const whole = sweep > 2 * Math.PI - 0.001;
        const arc = whole
          ? `M${at(outR, a)} A${outR} ${outR} 0 1 1 ${at(outR, a + Math.PI)} A${outR} ${outR} 0 1 1 ${at(outR, a)} Z`
          : `M${at(outR, a)} A${outR} ${outR} 0 ${big} 1 ${at(outR, a + sweep)} ${inR > 0 ? `L${at(inR, a + sweep)} A${inR} ${inR} 0 ${big} 0 ${at(inR, a)}` : `L${ox.toFixed(2)} ${oy.toFixed(2)}`} Z`;
        shape(arc, pointLook(s, i), [w, h]);
        const t = labelText(s, i, total);
        if (t) {
          const r = inR > 0 ? (inR + outR) / 2 : outR * 0.68;
          text(await label(t, s.labels.run), ox + r * Math.cos(mid), oy + r * Math.sin(mid), 0.5);
        }
        a += sweep;
      }
    }
    return { w, h, draw: () => ops };
  }

  if (groups[0].kind === 'radar') {
    const g = groups[0];
    const n = Math.max(3, ...g.series.map((s) => s.values.length));
    const top = scale(Math.min(0, ...g.series.flatMap((s) => s.values.map((v) => v || 0))), Math.max(...g.series.flatMap((s) => s.values.map((v) => v || 0))), 5);
    const [cx, cy] = [(x1 + x2) / 2, (y1 + y2) / 2];
    const r = Math.min(x2 - x1, y2 - y1) / 2 - 12;
    const at = (i: number, v: number): [number, number] => {
      const a = (2 * Math.PI * i) / n - Math.PI / 2;
      const q = (r * (v - top.min)) / (top.max - top.min);
      return [cx + q * Math.cos(a), cy + q * Math.sin(a)];
    };
    const ring = (f: (i: number) => [number, number]) => `M${Array.from({ length: n }, (_, i) => f(i).map((c) => c.toFixed(2)).join(' ')).join(' L')} Z`;
    for (let v = top.min + top.step; v <= top.max + 1e-9; v += top.step) shape(ring((i) => at(i, v)), { stroke: '#D9D9D9', w: 0.75 });
    for (let i = 0; i < n; i++) {
      const p = at(i, top.max);
      line(cx, cy, p[0], p[1], { stroke: '#D9D9D9', w: 0.75 });
      const l = await label(g.series[0]?.cats[i] || '', baseRun);
      text(l, cx + (p[0] - cx) * 1.06, cy + (p[1] - cy) * 1.08, p[0] < cx - 2 ? 1 : p[0] > cx + 2 ? 0 : 0.5);
    }
    for (const s of g.series) shape(ring((i) => at(i, s.values[i] || 0)), { ...s.look, ...(g.filled ? { fill: s.look.stroke, fillAlpha: 0.6 } : {}) });
    return { w, h, draw: () => ops };
  }

  // Charts with axes
  const flat = groups.some((g) => g.kind === 'bar' && g.horizontal);
  const isXY = groups.every((g) => g.kind === 'scatter' || g.kind === 'bubble');
  const valueAxes = [...axes.values()].filter((a) => a.el.localName === 'valAx');
  const axisOf = (g: Group) => {
    const own = g.axisIds.map((id) => axes.get(id)).filter((a): a is Axis => Boolean(a));
    const y = isXY ? own.find((a) => /^(l|r)$/.test(val(a.el, 'axPos'))) || own[1] : own.find((a) => a.el.localName === 'valAx');
    return { y: y || valueAxes[0], x: own.find((a) => a !== y) };
  };
  const primary = axisOf(groups[0]);
  const cats = isXY ? [] : groups.flatMap((g) => g.series).reduce<string[]>((best, s) => (s.cats.length > best.length ? s.cats : best), []);
  const n = Math.max(1, cats.length, ...groups.flatMap((g) => g.series.map((s) => s.values.length)));
  const rangeOf = (gs: Group[]) => {
    let [lo, hi] = [Infinity, -Infinity];
    for (const g of gs) {
      for (let i = 0; i < Math.max(n, ...g.series.map((s) => s.values.length)); i++) {
        if (g.stacked) {
          const vs = g.series.map((s) => s.values[i] || 0);
          const [pos, neg] = [vs.filter((v) => v > 0).reduce((a, b) => a + b, 0), vs.filter((v) => v < 0).reduce((a, b) => a + b, 0)];
          const total = g.percent ? pos - neg || 1 : 1;
          [lo, hi] = [Math.min(lo, neg / total), Math.max(hi, pos / total)];
        } else for (const s of g.series) if (typeof s.values[i] === 'number') [lo, hi] = [Math.min(lo, s.values[i]!), Math.max(hi, s.values[i]!)];
      }
      if (/^(bar|area)$/.test(g.kind)) [lo, hi] = [Math.min(lo, 0), Math.max(hi, 0)];
    }
    return [lo, hi] as [number, number];
  };
  const axisLists = new Map<Axis | undefined, Group[]>();
  for (const g of groups) axisLists.set(axisOf(g).y, [...(axisLists.get(axisOf(g).y) || []), g]);
  const span = flat ? x2 - x1 : y2 - y1;
  const size = primary.y?.run.size || baseRun.size || 10;
  const tickCount = Math.max(2, Math.min(10, Math.floor(span / (flat ? size * 5 : size * 2.2))));
  const scales = new Map([...axisLists].map(([a, gs]) => {
    const [lo, hi] = rangeOf(gs);
    const pct = gs.every((g) => g.percent);
    return [a, pct ? { min: lo < 0 ? -1 : 0, max: a?.max ?? 1, step: a?.major || (tickCount >= 10 ? 0.1 : 0.2) } : scale(lo, hi, tickCount, a)] as const;
  }));
  const xsAll = groups.flatMap((g) => g.series.flatMap((s) => (s.xs.some((v) => v !== null) ? s.xs : s.values.map((_, i) => i + 1)))).filter((v): v is number => v !== null);
  const xScale = isXY ? scale(Math.min(...xsAll), Math.max(...xsAll), Math.max(2, Math.min(10, Math.floor((x2 - x1) / (size * 4)))), primary.x) : null;

  const tickText = async (a: Axis | undefined, s: { min: number; max: number; step: number }, pct: boolean) => {
    const out: Array<{ v: number; label: ChartLabel }> = [];
    const code = a?.format || (pct ? '0%' : all.find((q) => q.labels.format && q.labels.format !== 'General' && !/%$/.test(q.labels.format))?.labels.format || 'General');
    for (let v = s.min; v <= s.max + s.step * 1e-6 && out.length < 60; v += s.step) out.push({ v, label: await label(formatValue(Math.abs(v) < s.step * 1e-9 ? 0 : v, code), a?.run || baseRun) });
    return out;
  };

  // Room for axis titles and labels
  const [bottomAxis, leftAxis] = flat ? [primary.y, primary.x] : [primary.x, primary.y];
  if (leftAxis?.title && !leftAxis.hidden) {
    text(await label(leftAxis.title.text, leftAxis.title.run), x1 + size * 0.6, (y1 + y2) / 2, 0.5, -90);
    x1 += size * 1.5;
  }
  if (bottomAxis?.title && !bottomAxis.hidden) {
    text(await label(bottomAxis.title.text, bottomAxis.title.run), (x1 + x2) / 2, y2 - size * 0.6, 0.5);
    y2 -= size * 1.5;
  }
  const mainScale = scales.get(primary.y)!;
  const mainTicks = await tickText(primary.y, mainScale, groups.every((g) => g.percent));
  const catLabels = await Promise.all(Array.from({ length: isXY ? 0 : n }, (_, i) => label(cats[i] || String(i + 1), primary.x?.run || baseRun)));
  const xTicks = xScale ? await tickText(primary.x, xScale, false) : [];
  const showCat = !primary.x?.hidden && !primary.x?.noLabels;
  const showVal = !primary.y?.hidden && !primary.y?.noLabels;
  const second = [...axisLists.keys()].find((a) => a !== primary.y && a && !a.hidden);
  const secondTicks = second ? await tickText(second, scales.get(second)!, false) : [];
  if (second) x2 -= Math.max(0, ...secondTicks.map((t) => t.label.w)) + 6;
  let turn = 0;
  if (flat) {
    if (showCat) x1 += Math.min((x2 - x1) * 0.45, Math.max(0, ...catLabels.map((l) => l.w)) + 6);
    if (showVal) y2 -= size * 1.5;
  } else {
    if (showVal) x1 += Math.max(0, ...mainTicks.map((t) => t.label.w)) + 6;
    if (isXY) {
      if (showCat) y2 -= size * 1.5;
    } else if (showCat) {
      const slot = (x2 - x1) / n;
      const widest = Math.max(0, ...catLabels.map((l) => l.w));
      turn = widest > slot * 0.98 ? (n > 24 ? -90 : -45) : 0;
      y2 -= turn ? Math.min((y2 - y1) * 0.45, widest * (turn === -90 ? 1 : 0.71) + size * 0.8) : size * 1.5;
    }
  }
  if (isXY || (flat && showVal)) x2 -= 6;
  y1 += size * 0.4;

  const place = (s: { min: number; max: number }, v: number, reversed = false) => {
    const k = Math.max(0, Math.min(1, (v - s.min) / (s.max - s.min)));
    const q = reversed ? 1 - k : k;
    return flat ? x1 + (x2 - x1) * q : y2 - (y2 - y1) * q;
  };
  const plotLook = look(kid(plot, 'spPr'));
  rect(x1, y1, x2 - x1, y2 - y1, plotLook);
  const rev = Boolean(primary.y?.reversed);
  if (primary.y?.grid) for (const t of mainTicks) (flat ? line(place(mainScale, t.v, rev), y1, place(mainScale, t.v, rev), y2, primary.y.grid) : line(x1, place(mainScale, t.v, rev), x2, place(mainScale, t.v, rev), primary.y.grid));
  const xPlace = (v: number) => (xScale ? x1 + ((x2 - x1) * (v - xScale.min)) / (xScale.max - xScale.min) : 0);
  if (isXY && primary.x?.grid) for (const t of xTicks) line(xPlace(t.v), y1, xPlace(t.v), y2, primary.x.grid);

  const catRev = Boolean(primary.x?.reversed);
  const bars = groups.some((g) => g.kind === 'bar');
  const midCat = val(primary.y?.el, 'crossBetween') === 'midCat' && !bars;
  const slot = (flat ? y2 - y1 : x2 - x1) / (midCat ? Math.max(1, n - 1) : n);
  const catAt = (i: number) => {
    const k = midCat ? i : i + 0.5;
    if (flat) return catRev ? y1 + slot * k : y2 - slot * k;
    return catRev ? x2 - slot * k : x1 + slot * k;
  };

  const after: Array<() => Promise<void>> = [];
  const barGroups = groups.filter((g) => g.kind === 'bar');
  for (const g of [...groups].sort((a, b) => ['area', 'bar', 'line', 'scatter', 'bubble'].indexOf(a.kind) - ['area', 'bar', 'line', 'scatter', 'bubble'].indexOf(b.kind))) {
    const sc = scales.get(axisOf(g).y)!;
    const gRev = Boolean(axisOf(g).y?.reversed);
    const zero = place(sc, Math.max(sc.min, Math.min(sc.max, 0)), gRev);
    const share = (i: number) => (g.percent ? g.series.reduce((t, s) => t + Math.abs(s.values[i] || 0), 0) || 1 : 1);
    const stack = (k: number, i: number) => {
      const v = g.series[k].values[i] || 0;
      if (!g.stacked) return [0, v];
      let base = 0;
      for (let j = 0; j < k; j++) {
        const u = g.series[j].values[i] || 0;
        if (g.kind !== 'bar' || u >= 0 === v >= 0) base += u;
      }
      return [base / share(i), (base + v) / share(i)];
    };
    for (const [k, s] of g.series.entries()) {
      if (g.kind === 'bar') {
        const count = g.stacked ? 1 : barGroups.reduce((t, q) => t + (q.stacked ? 1 : q.series.length), 0);
        const thick = slot / (count - (count - 1) * g.overlap + g.gap);
        const lane = g.stacked ? 0 : k;
        for (let i = 0; i < s.values.length; i++) {
          if (s.values[i] === null) continue;
          const [a, b] = stack(k, i).map((v) => place(sc, v, gRev));
          const off = (-(count - (count - 1) * g.overlap) / 2 + lane * (1 - g.overlap)) * thick;
          const c = catAt(i) + (flat ? -off - thick : off) * (catRev && flat ? -1 : 1) - (catRev && flat ? thick : 0);
          const from = g.stacked ? a : zero;
          const l: Look = { ...s.look, ...s.points.get(i) };
          if (flat) rect(Math.min(from, b), c, Math.abs(b - from), thick, l);
          else rect(c, Math.min(from, b), thick, Math.abs(b - from), l);
          const t = labelText(s, i);
          if (t) {
            after.push(async () => {
              const lab = await label(t, s.labels.run);
              if (g.stacked) text(lab, flat ? (from + b) / 2 : c + thick / 2, flat ? c + thick / 2 : (from + b) / 2, 0.5);
              else if (flat) text(lab, b + (b >= from ? 3 : -3), c + thick / 2, b >= from ? 0 : 1);
              else text(lab, c + thick / 2, b + (b <= from ? -size * 0.6 : size * 0.6), 0.5);
            });
          }
        }
        continue;
      }
      const pts: Array<[number, number] | null> = s.values.map((v, i) => {
        if (v === null) return null;
        if (isXY) return [xPlace(s.xs.some((x) => x !== null) ? s.xs[i] ?? 0 : i + 1), place(sc, v, gRev)];
        const y = place(sc, stack(k, i)[1], gRev);
        return flat ? [y, catAt(i)] : [catAt(i), y];
      });
      const good = pts.filter((p): p is [number, number] => Boolean(p));
      if (g.kind === 'area') {
        const low = s.values.map((_, i): [number, number] => [catAt(i), place(sc, stack(k, i)[0], gRev)]).reverse();
        if (good.length > 1) shape(`M${[...good, ...low].map((p) => `${p[0].toFixed(2)} ${p[1].toFixed(2)}`).join(' L')} Z`, s.look, [w, h]);
        continue;
      }
      if (g.kind === 'bubble') {
        const top = Math.max(1e-9, ...g.series.flatMap((q) => q.sizes.map((v) => Math.abs(v || 0))));
        pts.forEach((p, i) => {
          if (!p) return;
          const r = Math.max(2, Math.sqrt(Math.abs(s.sizes[i] ?? top) / top) * Math.min(x2 - x1, y2 - y1) * 0.125);
          shape(`M${p[0] - r} ${p[1]} A${r} ${r} 0 1 1 ${p[0] + r} ${p[1]} A${r} ${r} 0 1 1 ${p[0] - r} ${p[1]} Z`, { ...s.look, fillAlpha: s.look.fillAlpha ?? 0.75 });
        });
        continue;
      }
      if (g.lines && (s.look.w || 0) > 0) {
        let d = '';
        let run: Array<[number, number]> = [];
        const flush = () => {
          run.forEach((p, i) => {
            if (i === 0) d += ` M${p[0].toFixed(2)} ${p[1].toFixed(2)}`;
            else if (!s.smooth) d += ` L${p[0].toFixed(2)} ${p[1].toFixed(2)}`;
            else {
              const [a, b, c, e] = [run[i - 2] || run[i - 1], run[i - 1], p, run[i + 1] || p];
              d += ` C${(b[0] + (c[0] - a[0]) / 6).toFixed(2)} ${(b[1] + (c[1] - a[1]) / 6).toFixed(2)} ${(c[0] - (e[0] - b[0]) / 6).toFixed(2)} ${(c[1] - (e[1] - b[1]) / 6).toFixed(2)} ${c[0].toFixed(2)} ${c[1].toFixed(2)}`;
            }
          });
          run = [];
        };
        for (const p of pts) {
          if (p) run.push(p);
          else flush();
        }
        flush();
        if (d) shape(d.trim(), s.look);
      }
      if (s.marker !== 'none') {
        const autoKinds = ['diamond', 'square', 'triangle', 'x', 'star', 'circle'];
        for (const p of good) marker(p[0], p[1], 5, s.look.stroke && s.look.stroke !== 'none' ? s.look.stroke : auto(k), s.marker === 'auto' ? autoKinds[k % 6] : s.marker);
      }
      pts.forEach((p, i) => {
        const t = p ? labelText(s, i) : '';
        if (t) after.push(async () => text(await label(t, s.labels.run), p![0], p![1] - size * 0.8, 0.5));
      });
    }
  }

  // Axes and their labels
  const zero = place(mainScale, Math.max(mainScale.min, Math.min(mainScale.max, 0)), rev);
  if (primary.x && !primary.x.hidden) (flat ? line(zero, y1, zero, y2, primary.x.line) : line(x1, zero, x2, zero, primary.x.line));
  if (primary.y && !primary.y.hidden && kid(primary.y.el, 'spPr')) (flat ? line(x1, y2, x2, y2, primary.y.line) : line(x1, y1, x1, y2, primary.y.line));
  if (showVal) for (const t of mainTicks) (flat ? text(t.label, place(mainScale, t.v, rev), y2 + size * 0.9, 0.5) : text(t.label, x1 - 5, place(mainScale, t.v, rev), 1));
  if (second) for (const t of secondTicks) text(t.label, x2 + 5, place(scales.get(second)!, t.v, second.reversed), 0);
  if (showCat && isXY) for (const t of xTicks) text(t.label, xPlace(t.v), y2 + size * 0.9, 0.5);
  if (showCat && !isXY) {
    const every = turn ? Math.max(1, Math.ceil((size * 1.15) / slot)) : flat ? Math.max(1, Math.ceil((size * 1.15) / slot)) : 1;
    catLabels.forEach((l, i) => {
      if (i % every) return;
      if (flat) text(l, x1 - 5, catAt(i), 1);
      else if (turn) text(l, catAt(i) + (turn === -90 ? 0 : size * 0.2), y2 + size * 0.7, 1, turn);
      else text(l, catAt(i), y2 + size * 0.9, 0.5);
    });
  }
  for (const f of after) await f();
  return { w, h, draw: () => ops };
}
