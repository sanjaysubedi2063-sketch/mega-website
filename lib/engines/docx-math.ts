import { spanWidth } from './docx-layout';
import { attr, kid, kids, type RunProps } from './docx-model';
import type { Op, Span } from './docx-types';

/** Sets Word equations in two dimensions: fractions, roots, powers, sums, brackets and matrices. */

export interface MathBox {
  w: number;
  ascent: number;
  descent: number;
  /** Marks with (0, 0) at the left end of the baseline. */
  ops: Op[];
}

type Speller = (text: string, props: RunProps) => Promise<Array<{ text: string; span: Span }>>;

const EMPTY: MathBox = { w: 0, ascent: 0, descent: 0, ops: [] };
const RELATIONS = /[=<>\u2190-\u21FF\u2208-\u220D\u221D\u2223-\u2226\u223C-\u22BF\u22D0-\u22FF\u27F5-\u27FF:]/;
const BINARY = /[+\u2212\u00B1\u2213\u00D7\u00F7\u22C5\u2217\u2218\u2227-\u222A\u2295-\u2299*]/;
const LIMIT_OPERATORS = /[\u220F-\u2211\u22C0-\u22C3\u2A00-\u2A06]/;

const at = (box: MathBox, x: number, y: number): Op => ({ t: 'at', x, y, ops: box.ops });
const rule = (x1: number, x2: number, y: number, w: number, color: string): Op => ({ t: 'line', x1, y1: y, x2, y2: y, w, color });

function row(boxes: MathBox[]): MathBox {
  let x = 0;
  const ops: Op[] = [];
  for (const b of boxes) {
    if (b.ops.length > 0) ops.push(at(b, x, 0));
    x += b.w;
  }
  return { w: x, ascent: Math.max(0, ...boxes.map((b) => b.ascent)), descent: Math.max(0, ...boxes.map((b) => b.descent)), ops };
}

const space = (w: number): MathBox => ({ ...EMPTY, w });

class Typesetter {
  color = '#000000';

  constructor(private spell: Speller, private display: boolean) {}

  private async glyphs(text: string, size: number, props: RunProps): Promise<MathBox> {
    const parts = await this.spell(text, { size, complexSize: size, ...props });
    let x = 0;
    const ops: Op[] = [];
    let ascent = 0;
    let descent = 0;
    for (const p of parts) {
      this.color = p.span.color;
      ops.push({ t: 'text', x, y: 0, s: p.text, f: p.span });
      x += spanWidth(p.text, p.span);
      ascent = Math.max(ascent, p.span.size * 0.78);
      descent = Math.max(descent, p.span.size * 0.22);
    }
    return { w: x, ascent, descent, ops };
  }

  private async run(el: Element, size: number, first: boolean, plain: boolean): Promise<MathBox> {
    const mPr = kids(el, 'rPr').find((p) => kid(p, 'sty') || kid(p, 'nor') || kid(p, 'scr') || kid(p, 'lit'));
    const style = attr(kid(mPr, 'sty'), 'val') || (plain ? 'p' : 'i');
    const normal = Boolean(kid(mPr, 'nor'));
    const wPr = kids(el, 'rPr').find((p) => p !== mPr);
    const color = attr(kid(wPr, 'color'), 'val');
    const base: RunProps = { bold: /b/.test(style), ...(/^[0-9a-f]{6}$/i.test(color) ? { color: `#${color}` } : {}) };
    const text = kids(el, 't').map((t) => t.textContent || '').join('').normalize('NFKC');
    if (!text) return EMPTY;
    if (normal) return this.glyphs(text, size, { ...base, italic: false });
    const out: MathBox[] = [];
    // Letters are slanted, digits and signs are not, and signs get room on both sides
    for (const part of text.replace(/-/g, '\u2212').match(/\p{L}[\p{L}\p{M}]*|[\d.]+|\s+|./gsu) || []) {
      if (/^\s+$/.test(part)) {
        out.push(space(size * 0.25 * part.length));
        continue;
      }
      const slanted = /^\p{L}/u.test(part) && /i/.test(style) && !/^[\u0391-\u03A9]/.test(part);
      const box = await this.glyphs(part, size, { ...base, italic: slanted });
      if (RELATIONS.test(part)) out.push(space(size * 0.26), box, space(size * 0.26));
      else if (BINARY.test(part) && !(first && out.length === 0)) out.push(space(size * 0.2), box, space(size * 0.2));
      else if (/^[,;]$/.test(part)) out.push(box, space(size * 0.17));
      else out.push(box);
    }
    return row(out);
  }

  /** All children of an element side by side. */
  async list(parent: Element | undefined, size: number, plain = false): Promise<MathBox> {
    const out: MathBox[] = [];
    for (const el of kids(parent)) {
      const got = await this.node(el, size, out.length === 0, plain);
      if (got) out.push(got);
    }
    return row(out);
  }

  private async brackets(inner: MathBox, open: string, close: string, size: number): Promise<MathBox> {
    const tall = Math.max(inner.ascent - size * 0.25, inner.descent + size * 0.25) * 2;
    const side = async (ch: string): Promise<MathBox> => {
      if (!ch) return space(size * 0.05);
      const g = await this.glyphs(ch, size, { italic: false });
      const natural = size * 0.95;
      if (tall <= natural * 1.1) return g;
      const k = (tall * 1.02) / natural;
      // The middle of a bracket sits a quarter of the letter size above the baseline
      const m: [number, number, number, number, number, number] = [1 + Math.min(0.35, (k - 1) * 0.08), 0, 0, k, 0, -size * 0.25 + size * 0.25 * k];
      return { w: g.w * m[0], ascent: tall / 2 + size * 0.25, descent: tall / 2 - size * 0.25, ops: [{ t: 'group', m, ops: g.ops }] };
    };
    return row([await side(open), inner, await side(close)]);
  }

  private scripts(base: MathBox, sub: MathBox | null, sup: MathBox | null, size: number): MathBox {
    const up = sup ? Math.max(size * 0.36, base.ascent - size * 0.42 + sup.descent * 0.5) : 0;
    let down = sub ? Math.max(size * 0.16, base.descent + size * 0.02) : 0;
    if (sup && sub && up - sup.descent - (sub.ascent - down) < size * 0.08) down = sub.ascent + size * 0.08 - up + sup.descent;
    const x = base.w + size * 0.03;
    return {
      w: x + Math.max(sup?.w || 0, sub?.w || 0) + size * 0.04,
      ascent: Math.max(base.ascent, sup ? up + sup.ascent : 0),
      descent: Math.max(base.descent, sub ? down + sub.descent : 0),
      ops: [at(base, 0, 0), ...(sup ? [at(sup, x, -up)] : []), ...(sub ? [at(sub, x, down)] : [])],
    };
  }

  /** Limits below and above a base such as a sum sign. */
  private stacked(base: MathBox, under: MathBox | null, over: MathBox | null, size: number): MathBox {
    const w = Math.max(base.w, under?.w || 0, over?.w || 0);
    const gap = size * 0.12;
    const mid = (b: MathBox) => (w - b.w) / 2;
    return {
      w,
      ascent: base.ascent + (over ? gap + over.ascent + over.descent : 0),
      descent: base.descent + (under ? gap + under.ascent + under.descent : 0),
      ops: [
        at(base, mid(base), 0),
        ...(over ? [at(over, mid(over), -(base.ascent + gap + over.descent))] : []),
        ...(under ? [at(under, mid(under), base.descent + gap + under.ascent)] : []),
      ],
    };
  }

  private async grid(rows: Element[][], size: number, align: 'center' | 'left', gapX: number): Promise<MathBox> {
    const cells = await Promise.all(rows.map((r) => Promise.all(r.map((e) => this.list(e, size)))));
    const cols = Math.max(0, ...cells.map((r) => r.length));
    const widths = Array.from({ length: cols }, (_, c) => Math.max(0, ...cells.map((r) => r[c]?.w || 0)));
    const gapY = size * 0.35;
    const heights = cells.map((r) => ({ a: Math.max(size * 0.7, ...r.map((b) => b.ascent)), d: Math.max(size * 0.2, ...r.map((b) => b.descent)) }));
    const total = heights.reduce((s, h) => s + h.a + h.d, 0) + gapY * Math.max(0, rows.length - 1);
    const top = -(total / 2) - size * 0.25;
    const ops: Op[] = [];
    let y = top;
    cells.forEach((r, i) => {
      y += heights[i].a;
      let x = 0;
      r.forEach((b, c) => {
        ops.push(at(b, x + (align === 'center' ? (widths[c] - b.w) / 2 : 0), y));
        x += widths[c] + gapX;
      });
      y += heights[i].d + gapY;
    });
    return { w: widths.reduce((s, w) => s + w, 0) + gapX * Math.max(0, cols - 1), ascent: -top, descent: total + top, ops };
  }

  private async node(el: Element, size: number, first: boolean, plain: boolean): Promise<MathBox | null> {
    const small = Math.max(4, size * 0.7);
    const part = (name: string, s = size, p = plain) => this.list(kid(el, name), s, p);
    const filled = (b: MathBox) => (b.w > 0 ? b : null);
    const prop = (props: string, name: string, dflt: string) => {
      const c = kid(kid(el, props), name);
      return c ? attr(c, 'val') : dflt;
    };
    switch (el.localName) {
      case 'r':
        return this.run(el, size, first, plain);
      case 'f': {
        const type = prop('fPr', 'type', 'bar');
        const inner = this.display ? size : Math.max(4, size * 0.75);
        const [num, den] = [await part('num', type === 'lin' ? size : inner), await part('den', type === 'lin' ? size : inner)];
        if (type === 'lin' || type === 'skw') return row([num, await this.glyphs('/', size, { italic: false }), den]);
        const w = Math.max(num.w, den.w) + size * 0.2;
        const thick = Math.max(0.35, size * 0.05);
        const axis = size * 0.27;
        const gap = size * 0.14;
        const up = axis + gap + num.descent;
        const down = -axis + gap + den.ascent;
        const ops: Op[] = [at(num, (w - num.w) / 2, -up), at(den, (w - den.w) / 2, down)];
        if (type !== 'noBar') ops.push(rule(0, w, -axis, thick, this.color));
        return row([space(size * 0.06), { w, ascent: up + num.ascent, descent: down + den.descent, ops }, space(size * 0.06)]);
      }
      case 'sSup': return this.scripts(await part('e'), null, filled(await part('sup', small)), size);
      case 'sSub': return this.scripts(await part('e'), filled(await part('sub', small)), null, size);
      case 'sSubSup': return this.scripts(await part('e'), filled(await part('sub', small)), filled(await part('sup', small)), size);
      case 'sPre': return row([this.scripts(EMPTY, filled(await part('sub', small)), filled(await part('sup', small)), size), await part('e')]);
      case 'rad': {
        const inner = await part('e');
        const hidden = kid(kid(el, 'radPr'), 'degHide');
        const deg = hidden && !/^(0|off|false)$/.test(attr(hidden, 'val')) ? null : filled(await part('deg', Math.max(4, size * 0.6)));
        const top = Math.max(inner.ascent, size * 0.7) + size * 0.14;
        const low = Math.max(inner.descent, size * 0.12);
        const lead = Math.max(0, (deg?.w || 0) - size * 0.25);
        const sign = size * 0.55;
        const thick = Math.max(0.35, size * 0.05);
        const h = top + low;
        const x = lead;
        return {
          w: x + sign + inner.w + size * 0.1, ascent: Math.max(top + thick, deg ? h * 0.55 - low + deg.ascent + deg.descent : 0), descent: low,
          ops: [
            { t: 'path', d: `M${x} ${low - h * 0.42} L${x + sign * 0.25} ${low - h * 0.5} L${x + sign * 0.55} ${low} L${x + sign * 0.95} ${-top} L${x + sign + inner.w + size * 0.08} ${-top}`, stroke: this.color, w: thick },
            at(inner, x + sign, 0),
            ...(deg ? [at(deg, 0, low - h * 0.55 - deg.descent)] : []),
          ],
        };
      }
      case 'nary': {
        const chr = prop('naryPr', 'chr', '\u222B') || '\u222B';
        const big = size * (this.display ? 1.55 : 1.2);
        const g = await this.glyphs(chr, big, { italic: false });
        const shift = big * 0.28 - size * 0.27;
        const sign: MathBox = { w: g.w, ascent: big * 0.76 - shift, descent: big * 0.24 + shift, ops: [at(g, 0, shift)] };
        const loc = prop('naryPr', 'limLoc', LIMIT_OPERATORS.test(chr) ? 'undOvr' : 'subSup');
        const [sub, sup] = [filled(await part('sub', small)), filled(await part('sup', small))];
        const head = loc === 'undOvr' && this.display ? this.stacked(sign, sub, sup, size) : this.scripts(sign, sub, sup, size);
        return row([head, space(size * 0.14), await part('e')]);
      }
      case 'd': {
        const parts: MathBox[] = [];
        const sep = prop('dPr', 'sepChr', '|');
        for (const e of kids(el, 'e')) {
          if (parts.length > 0) parts.push(await this.glyphs(sep, size, { italic: false }));
          parts.push(await this.list(e, size, plain));
        }
        return this.brackets(row(parts), prop('dPr', 'begChr', '('), prop('dPr', 'endChr', ')'), size);
      }
      case 'm': return this.grid(kids(el, 'mr').map((r) => kids(r, 'e')), size, 'center', size * 0.8);
      case 'eqArr': return this.grid(kids(el, 'e').map((e) => [e]), size, 'left', 0);
      case 'func': return row([await part('fName', size, true), space(size * 0.17), await part('e')]);
      case 'fName': return this.list(el, size, true);
      case 'limLow': return this.stacked(await part('e'), filled(await part('lim', small)), null, size);
      case 'limUpp': return this.stacked(await part('e'), null, filled(await part('lim', small)), size);
      case 'acc': case 'bar': case 'groupChr': {
        const inner = await part('e');
        const under = el.localName !== 'acc' && prop(`${el.localName}Pr`, 'pos', el.localName === 'bar' ? 'top' : 'bot') === 'bot';
        const chr = el.localName === 'bar' ? '\u0305' : prop(`${el.localName}Pr`, 'chr', el.localName === 'acc' ? '\u0302' : '\u23DF');
        const w = Math.max(inner.w, size * 0.3);
        const thick = Math.max(0.35, size * 0.05);
        const y = under ? inner.descent + size * 0.12 : -(inner.ascent + size * 0.08);
        const mid = w / 2;
        const s = size * 0.12;
        const shapes: Record<string, string> = {
          '\u0302': `M${mid - s * 1.6} ${y} L${mid} ${y - s} L${mid + s * 1.6} ${y}`,
          '\u030C': `M${mid - s * 1.6} ${y - s} L${mid} ${y} L${mid + s * 1.6} ${y - s}`,
          '\u0303': `M${mid - s * 1.8} ${y} Q${mid - s} ${y - s * 1.6} ${mid} ${y - s * 0.5} T${mid + s * 1.8} ${y - s}`,
          '\u20D7': `M0 ${y - s * 0.5} H${w} M${w - s * 1.2} ${y - s * 1.3} L${w} ${y - s * 0.5} L${w - s * 1.2} ${y + s * 0.3}`,
          '\u0307': `M${mid - 0.01} ${y - s * 0.4} h0.02`,
          '\u23DF': `M0 ${y - s} Q0 ${y} ${s * 2} ${y} H${mid - s * 1.5} Q${mid} ${y} ${mid} ${y + s} Q${mid} ${y} ${mid + s * 1.5} ${y} H${w - s * 2} Q${w} ${y} ${w} ${y - s}`,
          '\u23DE': `M0 ${y + s} Q0 ${y} ${s * 2} ${y} H${mid - s * 1.5} Q${mid} ${y} ${mid} ${y - s} Q${mid} ${y} ${mid + s * 1.5} ${y} H${w - s * 2} Q${w} ${y} ${w} ${y + s}`,
        };
        const d = shapes[chr] || `M0 ${y} H${w}`;
        const dot = chr === '\u0307' || chr === '\u0308';
        const mark: Op[] = dot
          ? (chr === '\u0308' ? [-1, 1] : [0]).map((k): Op => ({ t: 'rect', x: mid + k * s - s * 0.35, y: y - s * 0.9, w: s * 0.7, h: s * 0.7, fill: this.color }))
          : [{ t: 'path', d, stroke: this.color, w: thick }];
        return { w, ascent: inner.ascent + (under ? 0 : size * 0.25), descent: inner.descent + (under ? size * 0.25 : 0), ops: [at(inner, (w - inner.w) / 2, 0), ...mark] };
      }
      case 'borderBox': {
        const inner = await part('e');
        const p = size * 0.15;
        const [t, b] = [inner.ascent + p, inner.descent + p];
        return { w: inner.w + 2 * p, ascent: t, descent: b, ops: [at(inner, p, 0), { t: 'path', d: `M0 ${-t} H${inner.w + 2 * p} V${b} H0 Z`, stroke: this.color, w: Math.max(0.35, size * 0.05) }] };
      }
      case 'phant': {
        const inner = await part('e');
        return /^(0|off|false)$/.test(prop('phantPr', 'show', '1')) ? { ...inner, ops: [] } : inner;
      }
      case 'box': case 'e': case 'num': case 'den': case 'oMath': case 'ins': case 'sdt': case 'sdtContent': case 'smartTag':
        return this.list(el.localName === 'box' ? kid(el, 'e') : el, size, plain);
      default:
        return null;
    }
  }
}

export async function typesetMath(el: Element, size: number, display: boolean, spell: Speller): Promise<MathBox> {
  const box = await new Typesetter(spell, display).list(el, size);
  // Keep the usual height of a text line around a small formula
  return { ...box, ascent: Math.max(box.ascent, size * 0.95), descent: Math.max(box.descent, size * 0.222) };
}
