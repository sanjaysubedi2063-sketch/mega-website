import type JSZip from 'jszip';
import { sanitizeXmlText } from '../sanitize';
import { readChart } from './docx-chart';
import { parseOoxmlOnOff } from './docx-draft-utils';
import { FALLBACK_FAMILY, PAINTED, ensureFont, fontMetrics, isLegacyNepaliFont, mapWordFont, segmentByFont } from './docx-fonts';
import type { DocxImages } from './docx-images';
import { borderLine, naturalWidth, spanWidth } from './docx-layout';
import { typesetMath } from './docx-math';
import {
  DocxModel, TWIPS_PER_PT, TableStyle, attr, byLocalName, formatNumber, isDark, kid, kids, measure, merge, mixColors, parseBorders, parseFill, parseMargins, parseXml, symbolChar,
  type BorderSide, type ParaProps, type RunProps,
} from './docx-model';
import { EMU_PER_PT, ShapeReader, VmlReader, cssLength, linkVmlBoxes, readColor, vmlStyle, type ShapeHost, type VmlBox } from './docx-shapes';
import type { Anchor, Art, AxisPosition, Block, Cell, DocumentBody, Op, Par, Piece, Row, Section, Span, Table, TextBox } from './docx-types';
import type { OfficePageSize } from './office-server-client';

/** Reads the body, headers, notes, tables and drawings of a Word package into blocks that are ready for layout. */

const flagOn = (el: Element | undefined) => Boolean(parseOoxmlOnOff(Boolean(el), attr(el, 'val')));
const twips = (el: Element | undefined, name: string) => (measure(attr(el, name)) || 0) / TWIPS_PER_PT;

interface Field {
  code: string;
  inResult: boolean;
  /** The converter wrote the value itself, so Word's stored result is skipped. */
  replaced: boolean;
  link?: string;
  checked?: boolean;
}

/** Where text is being read: the body, a header, a table cell, a text box and so on. */
interface Scope {
  rels: Map<string, string>;
  /** Width available, used to size pictures and tables. */
  width: number;
  /** Room between the text and the right edge of the paper. */
  edge?: number;
  /** The page, for shapes sized as a share of it. */
  sheet?: Pick<Section, 'width' | 'height' | 'margins'>;
  nested: boolean;
  /** Headers and footers, where page numbers are filled in per page. */
  story: boolean;
  fields: Field[];
  baseRun?: RunProps;
  basePara?: ParaProps;
  fill?: string;
  noteLabel?: string;
}

export interface ReadCounts {
  legacyNepali: number;
  pictures: number;
  charts: number;
  painted: number;
  fontsMissing: boolean;
}

export function parseRels(xml: string | null, folder = 'word'): Map<string, string> {
  const map = new Map<string, string>();
  if (!xml) return map;
  for (const rel of byLocalName(parseXml(xml), 'Relationship')) {
    const id = rel.getAttribute('Id') || '';
    const target = rel.getAttribute('Target') || '';
    if (!id || !target) continue;
    if (rel.getAttribute('TargetMode') === 'External' || /^[a-z]+:/i.test(target)) {
      map.set(id, target);
      continue;
    }
    if (target.startsWith('/')) {
      map.set(id, target.slice(1));
      continue;
    }
    const path = folder.split('/').filter(Boolean);
    for (const step of target.split('/')) {
      if (step === '..') path.pop();
      else if (step !== '.' && step) path.push(step);
    }
    map.set(id, path.join('/'));
  }
  return map;
}

/** Paragraphs and tables in order, looking inside content controls (tables of contents, cover pages, forms). */
function flattenBlocks(root: Element): Element[] {
  const out: Element[] = [];
  for (const ch of kids(root)) {
    if (/^(p|tbl|bookmarkStart)$/.test(ch.localName)) out.push(ch, ...(ch.localName === 'p' ? kids(ch, 'tbl') : []));
    else if (/^(sdt|sdtContent|customXml|ins|moveTo|smartTag)$/.test(ch.localName)) out.push(...flattenBlocks(ch));
    else if (ch.localName === 'AlternateContent') out.push(...flattenBlocks(kid(ch, 'Choice') || ch));
  }
  return out;
}

function flattenRows(tbl: Element, name: 'tr' | 'tc'): Element[] {
  return kids(tbl).flatMap((ch) =>
    ch.localName === name ? [ch] : /^(sdt|sdtContent|customXml|ins)$/.test(ch.localName) ? flattenRows(ch, name) : [],
  );
}

const COMPLEX = /[\u0590-\u08FF\u0900-\u109F\u1780-\u17FF\uFB1D-\uFDFF\uFE70-\uFEFC]/;
const RTL = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/;
const ASIAN = /[\u1100-\u11FF\u2E80-\u9FFF\uA960-\uA97F\uAC00-\uD7FF\uF900-\uFAFF\uFE30-\uFE4F\uFF01-\uFFEF]|[\u{20000}-\u{3FFFF}]/u;
const NO_LINE_START = /[!%),.:;?\]}\u00A2\u00B0\u2019\u201D\u2026\u3001\u3002\u3005\u3009\u300B\u300D\u300F\u3011\u3015\u3017\u301F\u3041\u3043\u3045\u3047\u3049\u3063\u3083\u3085\u3087\u308E\u30A1\u30A3\u30A5\u30A7\u30A9\u30C3\u30E3\u30E5\u30E7\u30EE\u30FB\u30FC\uFF01\uFF05\uFF09\uFF0C\uFF0E\uFF1A\uFF1B\uFF1F\uFF3D\uFF5D\uFF61\uFF63\uFF64]/;
const NO_LINE_END = /[$([{\u2018\u201C\u3008\u300A\u300C\u300E\u3010\u3014\u3016\u301D\uFF04\uFF08\uFF3B\uFF5B\uFF62]/;

/** Cut a word where a line may end inside it: after hyphens and dashes, and between Asian characters. */
function breakable(word: string): string[] {
  let bits = word.split(/(?<=[^\s\-\u2010\u2013\u2014][-\u2010\u2013\u2014])(?=[\p{L}\p{N}])/u);
  if (ASIAN.test(word)) {
    bits = bits.flatMap((bit) => {
      const chars = Array.from(bit);
      const out: string[] = [];
      chars.forEach((c, i) => {
        const prev = chars[i - 1];
        const cut = prev && (ASIAN.test(c) || ASIAN.test(prev)) && !NO_LINE_START.test(c) && !NO_LINE_END.test(prev) && !/\p{M}/u.test(c);
        if (i === 0 || cut) out.push(c);
        else out[out.length - 1] += c;
      });
      return out;
    });
  }
  if (/[\u0E00-\u0EFF\u1780-\u17FF\u1000-\u109F]/.test(word) && typeof Intl !== 'undefined' && 'Segmenter' in Intl) {
    const seg = new Intl.Segmenter('th', { granularity: 'word' });
    bits = bits.flatMap((bit) => Array.from(seg.segment(bit), (s) => s.segment));
  }
  return bits;
}

/** Width or height of the part of the page that a shape's size or place can be a share of. */
function sheetArea(sheet: NonNullable<Scope['sheet']>, from: string, across: boolean): number {
  const [l, t, r, b] = sheet.margins;
  const full = across ? sheet.width : sheet.height;
  if (/^(leftMargin|insideMargin|left-margin-area|inner-margin-area)$/.test(from)) return l;
  if (/^(rightMargin|outsideMargin|right-margin-area|outer-margin-area)$/.test(from)) return r;
  if (/^(topMargin|top-margin-area)$/.test(from)) return t;
  if (/^(bottomMargin|bottom-margin-area)$/.test(from)) return b;
  return from === 'page' ? full : full - (across ? l + r : t + b);
}

export function resolveSection(sectPr: Element | undefined, requested: OfficePageSize): Omit<Section, 'headers' | 'footers'> {
  const pgSz = kid(sectPr, 'pgSz');
  const rawW = twips(pgSz, 'w');
  const rawH = twips(pgSz, 'h');
  const known = rawW >= 36 && rawH >= 36;
  let [width, height] = known ? [Math.min(4000, rawW), Math.min(4000, rawH)] : attr(pgSz, 'orient') === 'landscape' ? [792, 612] : [612, 792];
  if (requested !== 'NATIVE') {
    const [short, long] = requested === 'LETTER' ? [612, 792] : [595.28, 841.89];
    [width, height] = width > height ? [long, short] : [short, long];
  }
  const pgMar = kid(sectPr, 'pgMar');
  const mar = (side: string, fallback: number, max: number) => {
    const raw = attr(pgMar, side);
    const v = raw ? Math.abs(measure(raw) ?? fallback * TWIPS_PER_PT) / TWIPS_PER_PT : fallback;
    return Math.max(0, Math.min(max, Number.isFinite(v) ? v : fallback));
  };
  const gutter = mar('gutter', 0, 144);
  const margins: Section['margins'] = [mar('left', 72, width * 0.45) + gutter, mar('top', 72, height * 0.6), mar('right', 72, width * 0.45), mar('bottom', 72, height * 0.6)];
  const text = Math.max(36, width - margins[0] - margins[2]);

  const cols = kid(sectPr, 'cols');
  const count = Math.max(1, Math.min(20, Number(attr(cols, 'num')) || 1));
  const gap = attr(cols, 'space') ? twips(cols, 'space') : 36;
  const own = kids(cols, 'col').map((c) => ({ w: twips(c, 'w'), gap: twips(c, 'space') })).filter((c) => c.w > 0);
  const uneven = /^(0|false|off)$/.test(attr(cols, 'equalWidth')) && own.length > 1;
  const each = Math.max(10, (text - gap * (count - 1)) / count);
  const columns = uneven ? own : Array.from({ length: count }, () => ({ w: each, gap }));

  const type = attr(kid(sectPr, 'type'), 'val');
  const num = kid(sectPr, 'pgNumType');
  const bordersEl = kid(sectPr, 'pgBorders');
  const sides = parseBorders(bordersEl);
  const vAlign = attr(kid(sectPr, 'vAlign'), 'val');
  return {
    width, height, margins, columns,
    headerDist: mar('header', 36, height * 0.5),
    footerDist: mar('footer', 36, height * 0.5),
    fixedTop: twips(pgMar, 'top') < 0,
    fixedBottom: twips(pgMar, 'bottom') < 0,
    start: /^(continuous|evenPage|oddPage|nextColumn)$/.test(type) ? (type as Section['start']) : 'nextPage',
    columnLine: /^(1|true|on)$/.test(attr(cols, 'sep')),
    rtl: flagOn(kid(sectPr, 'bidi')),
    grid: /^(lines|linesAndChars|snapToChars)$/.test(attr(kid(sectPr, 'docGrid'), 'type')) ? twips(kid(sectPr, 'docGrid'), 'linePitch') || undefined : undefined,
    vAlign: vAlign === 'center' ? 'center' : vAlign === 'bottom' ? 'bottom' : 'top',
    titlePage: flagOn(kid(sectPr, 'titlePg')),
    pageStart: attr(num, 'start') ? Number(attr(num, 'start')) : undefined,
    pageFormat: attr(num, 'fmt') || 'decimal',
    borders: sides && Object.values(sides).some((s) => s.on)
      ? { sides, fromPage: attr(bordersEl, 'offsetFrom') === 'page', pages: attr(bordersEl, 'display') || 'allPages', inFront: attr(bordersEl, 'zOrder') !== 'back' }
      : undefined,
  };
}

/** Where the parts of a Word package are. Most files use the usual names, but some programs choose others. */
export interface PackageParts {
  main: string;
  styles: string;
  numbering: string;
  settings: string;
  theme: string;
  footnotes: string;
  endnotes: string;
}

export async function findParts(zip: JSZip): Promise<PackageParts> {
  const read = async (path: string) => (await zip.file(path)?.async('text')) ?? null;
  const byType = async (relsPath: string, folder: string) => {
    const xml = await read(relsPath);
    const targets = parseRels(xml, folder);
    return new Map(xml ? byLocalName(parseXml(xml), 'Relationship').map((r) => [attr(r, 'Type').split('/').pop() || '', targets.get(attr(r, 'Id')) || '']) : []);
  };
  let main = 'word/document.xml';
  if (!zip.file(main)) main = (await byType('_rels/.rels', '')).get('officeDocument') || main;
  const folder = main.replace(/\/?[^/]+$/, '');
  const found = await byType(main.replace(/([^/]+)$/, '_rels/$1.rels'), folder);
  const part = (type: string) => found.get(type) || `${folder}/${type}.xml`;
  return {
    main, styles: part('styles'), numbering: part('numbering'), settings: part('settings'),
    theme: found.get('theme') || `${folder}/theme/theme1.xml`, footnotes: part('footnotes'), endnotes: part('endnotes'),
  };
}

export class DocxReader {
  readonly counts: ReadCounts = { legacyNepali: 0, pictures: 0, charts: 0, painted: 0, fontsMissing: false };
  private nextId = 1;
  private chains = new Map<string, NonNullable<TextBox['chain']>['boxes']>();
  private vmlBoxes = new Map<string, VmlBox>();
  private notes = new Map<string, Block[]>();
  private noteOrder: Record<'footnote' | 'endnote', string[]> = { footnote: [], endnote: [] };
  private noteFormat: Record<'footnote' | 'endnote', string> = { footnote: 'decimal', endnote: 'lowerRoman' };

  constructor(
    private zip: JSZip,
    private model: DocxModel,
    private images: DocxImages,
    private customFont: string | undefined,
    private pageSize: OfficePageSize,
    private parts: PackageParts,
  ) {}

  private async text(path: string): Promise<string | null> {
    return (await this.zip.file(path)?.async('text')) ?? null;
  }

  private async relsFor(path: string): Promise<Map<string, string>> {
    const folder = path.replace(/\/?[^/]+$/, '');
    return parseRels(await this.text(path.replace(/([^/]+)$/, '_rels/$1.rels')), folder);
  }

  // -------------------------------------------------------------- document
  async read(settingsXml: string | null): Promise<DocumentBody> {
    const doc = parseXml((await this.text(this.parts.main))!);
    const body = byLocalName(doc, 'body')[0];
    if (!body) throw new Error(`Could not find <w:body> inside ${this.parts.main}.`);
    const rels = await this.relsFor(this.parts.main);
    const settings = settingsXml ? parseXml(settingsXml).documentElement : undefined;
    for (const kind of ['footnote', 'endnote'] as const) {
      const fmt = attr(kid(kid(settings, `${kind}Pr`), 'numFmt'), 'val') || attr(kid(byLocalName(body, `${kind}Pr`)[0], 'numFmt'), 'val');
      if (fmt) this.noteFormat[kind] = fmt;
    }

    const els = flattenBlocks(body);
    const sectEls: Array<Element | undefined> = els.map((b) => (b.localName === 'p' ? kid(kid(b, 'pPr'), 'sectPr') : undefined)).filter((s): s is Element => Boolean(s));
    const last = kids(body, 'sectPr').pop();
    if (last || sectEls.length === 0) sectEls.push(last);
    const sections: Section[] = [];
    const refs: Record<'headerReference' | 'footerReference', Record<string, string | undefined>> = { headerReference: {}, footerReference: {} };
    const stories = new Map<string, Promise<Block[] | null>>();
    for (const el of sectEls) {
      const base = resolveSection(el, this.pageSize);
      const width = base.width - base.margins[0] - base.margins[2];
      const set = async (kind: keyof typeof refs) => {
        // A section without its own header keeps the one from the section before it
        for (const ref of kids(el, kind)) refs[kind][attr(ref, 'type') || 'default'] = rels.get(attr(ref, 'id'));
        const load = (which: string) => {
          const edge = base.margins[2];
          const path = refs[kind][which];
          if (!path) return Promise.resolve(null);
          const key = `${path}|${Math.round(width)}`;
          if (!stories.has(key)) stories.set(key, this.story(path, width, edge, base));
          return stories.get(key)!;
        };
        return { default: await load('default'), first: base.titlePage ? await load('first') : null, even: this.model.evenAndOdd ? await load('even') : null };
      };
      sections.push({ ...base, headers: await set('headerReference'), footers: await set('footerReference') });
    }

    // Tables and pictures are sized for the section they are in
    const blocks: Block[] = [];
    let from = 0;
    let section = 0;
    const flush = async (to: number) => {
      const s = sections[Math.min(section, sections.length - 1)];
      const got = await this.blocks(els.slice(from, to), { rels, width: Math.min(...s.columns.map((c) => c.w)), edge: s.columns.length > 1 ? 0 : s.margins[2], sheet: s, nested: false, story: false, fields: this.bodyFields }, els[to]);
      blocks.push(...got);
      from = to;
    };
    for (let i = 0; i < els.length; i++) {
      if (els[i].localName !== 'p' || !kid(kid(els[i], 'pPr'), 'sectPr')) continue;
      await flush(i + 1);
      const end = blocks[blocks.length - 1];
      if (end?.type === 'par') end.endsSection = section;
      section += 1;
    }
    await flush(els.length);
    await this.readNotes(blocks, sections[sections.length - 1]);
    linkVmlBoxes(this.vmlBoxes);

    const colour = attr(kid(doc.documentElement, 'background'), 'color');
    return {
      blocks, sections, notes: this.notes,
      background: /^[0-9a-f]{6}$/i.test(colour) && flagOn(kid(settings, 'displayBackgroundShape')) ? `#${colour}` : undefined,
      settings: {
        defaultTab: this.model.defaultTab, compat: this.model.wordCompat, collapseSpacing: this.model.collapseSpacing, evenAndOdd: this.model.evenAndOdd,
        stretchBrokenLines: this.model.stretchBrokenLines, mirrorMargins: flagOn(kid(settings, 'mirrorMargins')),
        splitPageBreak: flagOn(kid(kid(settings, 'compat'), 'splitPgBreakAndParaMark')),
      },
    };
  }

  private bodyFields: Field[] = [];

  private async story(path: string, width: number, edge: number, sheet: Scope['sheet']): Promise<Block[] | null> {
    const xml = await this.text(path);
    if (!xml) return null;
    return this.blocks(flattenBlocks(parseXml(xml).documentElement), { rels: await this.relsFor(path), width, edge, sheet, nested: false, story: true, fields: [] });
  }

  private async readNotes(blocks: Block[], section: Section): Promise<void> {
    const width = section.width - section.margins[0] - section.margins[2];
    for (const kind of ['footnote', 'endnote'] as const) {
      if (this.noteOrder[kind].length === 0) continue;
      const path = this.parts[kind === 'footnote' ? 'footnotes' : 'endnotes'];
      const xml = await this.text(path);
      const items = xml ? byLocalName(parseXml(xml), kind) : [];
      const rels = await this.relsFor(path);
      for (let i = 0; i < this.noteOrder[kind].length; i++) {
        const id = this.noteOrder[kind][i];
        const el = items.find((n) => attr(n, 'id') === id);
        if (!el) continue;
        const label = formatNumber(i + 1, this.noteFormat[kind]);
        const got = await this.blocks(flattenBlocks(el), { rels, width, nested: true, story: false, fields: [], noteLabel: label });
        if (kind === 'footnote') this.notes.set(id, got);
        else {
          if (i === 0) {
            const mark = (await this.spans(' ', { size: 10, font: 'Times New Roman' }, undefined))[0].span;
            const rule: Op = { t: 'line', x1: 0, y1: 0, x2: 144, y2: 0, w: 0.5, color: '#000000' };
            const bar: Piece = { kind: 'object', span: mark, text: '', w: 144, brk: true, object: { w: 144, ascent: 6, descent: 0, art: { w: 144, h: 6, draw: () => [rule] } } };
            blocks.push({ ...this.emptyPar(mark), pieces: [bar], before: 8, keepNext: true });
          }
          blocks.push(...got);
        }
      }
    }
  }

  private emptyPar(mark: Span): Par {
    return { type: 'par', pieces: [], left: 0, right: 0, first: 0, align: 'left', tabs: [], before: 0, after: 0, keepNext: false, keepLines: false, widow: true, breakBefore: false, bidi: false, snapToGrid: true, mark };
  }

  // ----------------------------------------------------------------- text
  /** Split text into stretches that share one font, size and look. */
  private async spans(text: string, run: RunProps, fill: string | undefined, link?: string): Promise<Array<{ text: string; span: Span }>> {
    if (isLegacyNepaliFont(run.font)) this.counts.legacyNepali += text.trim().length;
    const parts: Array<{ text: string; complex: boolean; small: boolean }> = [];
    const chars = Array.from(text);
    chars.forEach((c, i) => {
      const last = parts[parts.length - 1];
      const neutral = /[\s\u200b-\u200f\p{M}]/u.test(c);
      const complex = Boolean(run.rtl) || COMPLEX.test(c) || (neutral && Boolean(last?.complex) && (!/\s/.test(c) || COMPLEX.test(chars[i + 1] || '')));
      const small = Boolean(run.smallCaps) && !run.caps && /\p{Ll}/u.test(c);
      const shown = run.caps || small ? c.toUpperCase() : c;
      if (last && last.complex === complex && last.small === small) last.text += shown;
      else parts.push({ text: shown, complex, small });
    });

    const out: Array<{ text: string; span: Span }> = [];
    for (const part of parts) {
      const cs = part.complex;
      const name = (cs && run.complexFont) || run.font;
      const full = (cs ? run.complexSize ?? run.size : run.size) || 10;
      const bold = Boolean(cs ? run.complexBold : run.bold);
      const italic = Boolean(cs ? run.complexItalic : run.italic);
      const raised = run.vert === 'sup' || run.vert === 'sub';
      const size = full * (part.small ? 0.8 : 1) * (raised ? 0.65 : 1);
      const back = run.background || fill;
      const color = !run.color || run.color === 'auto' ? (back && isDark(back) ? '#FFFFFF' : '#000000') : run.color;
      for (const seg of segmentByFont(part.text, mapWordFont(name)).parts) {
        const painted = seg.family === PAINTED;
        if (painted) this.counts.painted += seg.text.length;
        let family = painted ? seg.family : this.customFont || seg.family;
        if (!painted && !(await ensureFont(family, bold, italic))) {
          this.counts.fontsMissing = true;
          family = FALLBACK_FAMILY;
        }
        const met = seg.family === 'NotoDevanagari' ? fontMetrics(undefined, 'NotoDevanagari') : fontMetrics(name);
        const span: Span = {
          font: painted ? (ASIAN.test(seg.text) && run.asianFont) || name || 'sans-serif' : family,
          bold, italic, size, color,
          // Devanagari and Arabic cannot be drawn correctly without their font features
          ...(seg.family === 'NotoDevanagari' || cs || painted ? {} : { features: { kern: full >= (run.kernFrom ?? Infinity), liga: Boolean(run.ligatures) } }),
          rise: (run.position || 0) + (run.vert === 'sup' ? full * 0.34 : run.vert === 'sub' ? -full * 0.14 : 0),
          spacing: run.spacing || 0,
          scale: (run.scale ?? 1) * (seg.family === mapWordFont(name) ? met.stretch : 1),
          ascent: met.ascent * full,
          descent: met.descent * full,
          ...(run.background ? { background: run.background } : {}),
          ...(run.underline && run.underline !== 'none' ? { underline: run.underline, underlineColor: run.underlineColor } : {}),
          ...(run.doubleStrike ? { strike: 2 as const } : run.strike ? { strike: 1 as const } : {}),
          ...(run.border?.on ? { frame: run.border } : {}),
          ...(link ? { link } : {}),
          ...(painted ? { painted: true } : {}),
          ...(RTL.test(seg.text) ? { rtl: true } : {}),
        };
        if (raised) {
          // Raised letters stay inside the height of the line they are in
          span.ascent = Math.max(span.size * met.ascent, met.ascent * full - Math.max(0, span.rise));
          span.descent = Math.max(span.size * met.descent, met.descent * full + Math.min(0, span.rise));
        }
        out.push({ text: seg.text, span });
      }
    }
    return out;
  }

  /** Cut text into words and spaces, measured and ready for line breaking. */
  private async pieces(text: string, run: RunProps, scope: Scope, link?: string): Promise<Piece[]> {
    const out: Piece[] = [];
    for (const { text: t, span } of await this.spans(text, run, scope.fill, link)) {
      for (const part of t.split(/(\n| +|\u200b|\u00ad|\u2011)/)) {
        if (!part) continue;
        const add = (kind: Piece['kind'], s: string, brk: boolean) => out.push({ kind, span, text: s, w: spanWidth(s, span), brk });
        if (part === '\n') add('newline', '', true);
        else if (part[0] === ' ') add('space', part, true);
        else if (part === '\u200b') out.push({ kind: 'space', span, text: '', w: 0, brk: true });
        else if (part === '\u00ad') {
          const last = out[out.length - 1];
          if (last?.kind === 'word') Object.assign(last, { brk: true, softHyphen: true });
        } else if (part === '\u2011') add('word', '-', false);
        else {
          const bits = breakable(part);
          bits.forEach((b, i) => {
            const end = Array.from(b).pop()!;
            add('word', b, i < bits.length - 1 || (ASIAN.test(end) && !NO_LINE_END.test(end)));
          });
        }
      }
    }
    return out;
  }

  private runOf(rPr: Element | undefined, paraStyle?: RunProps): RunProps {
    const id = attr(kid(rPr, 'rStyle'), 'val');
    const own = this.model.runProps(rPr);
    if (!id) return own;
    const style = this.model.styleRun(id);
    // Bold, italic and the like switch each other off when both the paragraph and the character style set them
    for (const k of ['bold', 'italic', 'caps', 'smallCaps', 'strike', 'hidden'] as const) if (style[k] && paraStyle?.[k]) style[k] = false;
    return merge(style, own);
  }

  /** Read the runs of a paragraph into measured pieces. */
  private async inlines(root: Element, scope: Scope, base: RunProps, style: RunProps, out: Piece[], info: { bookmarks: string[] }, link?: string): Promise<void> {
    const suppressed = () => scope.fields.some((f) => !f.inResult || f.replaced);
    const pageField = (code: string): Piece['field'] | undefined => {
      const name = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(code)?.[1].toUpperCase();
      return scope.story && name ? (name as Piece['field']) : undefined;
    };
    const putField = async (field: NonNullable<Piece['field']>, run: RunProps) => {
      const [p] = await this.pieces('0', run, scope);
      if (p) out.push({ ...p, field, text: field === 'PAGE' ? '0' : '00', w: p.w * (field === 'PAGE' ? 1 : 2) });
    };

    for (const el of kids(root)) {
      switch (el.localName) {
        case 'hyperlink': {
          const target = scope.rels.get(attr(el, 'id'));
          const place = attr(el, 'anchor');
          await this.inlines(el, scope, base, style, out, info, target && /^(https?|mailto|ftp|tel):/i.test(target) ? target : place ? `#${place}` : link);
          break;
        }
        case 'ins': case 'moveTo': case 'smartTag': case 'sdt': case 'sdtContent': case 'customXml': case 'dir': case 'bdo':
          await this.inlines(el, scope, base, style, out, info, link);
          break;
        case 'bookmarkStart':
          if (attr(el, 'name')) info.bookmarks.push(attr(el, 'name'));
          break;
        case 'fldSimple': {
          const field = pageField(attr(el, 'instr'));
          if (field) await putField(field, merge(base, this.runOf(kid(kid(el, 'r'), 'rPr'), style)));
          else await this.inlines(el, scope, base, style, out, info, link);
          break;
        }
        case 'oMathPara': case 'oMath':
          await this.math(el, base, scope, out);
          break;
        case 'r': {
          const rPr = kid(el, 'rPr');
          const run = merge(base, this.runOf(rPr, style));
          if (run.hidden) break;
          // Entries of a table of contents are links, but Word shows them in the plain style of the table
          if (/^hyperlink$/i.test(attr(kid(rPr, 'rStyle'), 'val')) && scope.fields.some((f) => /^\s*TOC\b/i.test(f.code))) {
            const own = this.model.runProps(rPr);
            Object.assign(run, { underline: own.underline ?? base.underline, color: own.color ?? base.color });
          }
          await readRun(this, el, run);
          break;
        }
      }
    }

    async function readRun(self: DocxReader, parent: Element, run: RunProps): Promise<void> {
      const put = async (t: string) => {
        if (t) out.push(...(await self.pieces(t, run, scope, link || scope.fields.map((f) => f.link).filter(Boolean).pop())));
      };
      const symbols = /wingdings|webdings|^symbol$/i.test(run.font || '');
      for (const ch of kids(parent)) {
        const top = scope.fields[scope.fields.length - 1];
        if (ch.localName === 'fldChar') {
          const type = attr(ch, 'fldCharType');
          if (type === 'begin') {
            const box = kid(kid(ch, 'ffData'), 'checkBox');
            const state = kid(box, 'checked') || kid(box, 'default');
            scope.fields.push({ code: '', inResult: false, replaced: false, checked: box ? flagOn(state) : undefined });
          } else if (top && (type === 'separate' || type === 'end')) {
            if (!top.inResult) {
              top.inResult = true;
              const visible = !scope.fields.slice(0, -1).some((f) => !f.inResult || f.replaced);
              const field = pageField(top.code);
              const jump = /^\s*HYPERLINK\s+(?:"([^"]+)")?\s*(?:\\l\s+"?([^"\s]+)"?)?/i.exec(top.code);
              const button = type === 'end' ? /^\s*MACROBUTTON\s+\S+\s+(.*)$/i.exec(top.code) : null;
              if (field && visible) {
                await putField(field, run);
                top.replaced = true;
              } else if (jump) top.link = jump[1] && /^(https?|mailto|ftp):/i.test(jump[1]) ? jump[1] : jump[2] ? `#${jump[2]}` : undefined;
              else if (/^\s*FORMCHECKBOX/i.test(top.code) && visible) await put(top.checked ? '\u2612' : '\u2610');
              else if (button && visible) await put(button[1]);
            }
            if (type === 'end') scope.fields.pop();
          }
          continue;
        }
        if (ch.localName === 'instrText') {
          if (top && !top.inResult) top.code += ch.textContent || '';
          continue;
        }
        if (suppressed()) continue;
        switch (ch.localName) {
          case 't': {
            // Some programs store tabs as characters inside the text instead of as <w:tab/>
            const cells = sanitizeXmlText(ch.textContent || '').replace(/[\r\n]+/g, ' ').split('\t');
            for (const [i, raw] of cells.entries()) {
              if (i > 0) await self.tab(run, scope, out);
              await put(symbols || /[\uF000-\uF0FF]/.test(raw) ? Array.from(raw).map((c) => (c === ' ' ? c : symbols || c >= '\uF000' ? symbolChar(c.codePointAt(0)!, run.font) : c)).join('') : raw);
            }
            break;
          }
          case 'tab':
            await self.tab(run, scope, out);
            break;
          case 'ptab': {
            const al = attr(ch, 'alignment');
            await self.tab(run, scope, out, al === 'right' ? 'right' : al === 'center' ? 'center' : 'left');
            break;
          }
          case 'br': {
            const type = attr(ch, 'type');
            if (type === 'page' || type === 'column') {
              const [p] = await self.pieces(' ', run, scope);
              if (p && !scope.nested) out.push({ ...p, kind: type === 'page' ? 'pageBreak' : 'columnBreak', text: '', w: 0 });
              else await put('\n');
            } else await put('\n');
            break;
          }
          case 'cr':
            await put('\n');
            break;
          case 'noBreakHyphen':
            await put('\u2011');
            break;
          case 'softHyphen':
            await put('\u00ad');
            break;
          case 'sym': {
            const code = parseInt(attr(ch, 'char'), 16);
            if (code) await put(symbolChar(code, attr(ch, 'font')));
            break;
          }
          case 'ruby':
            await self.ruby(ch, run, scope, style, out);
            break;
          case 'footnoteReference': case 'endnoteReference': {
            if (scope.story) break;
            const kind = ch.localName === 'footnoteReference' ? 'footnote' : 'endnote';
            const id = attr(ch, 'id');
            const custom = /^(1|true|on)$/.test(attr(ch, 'customMarkFollows'));
            if (!self.noteOrder[kind].includes(id)) self.noteOrder[kind].push(id);
            const label = custom ? '\u200b' : formatNumber(self.noteOrder[kind].indexOf(id) + 1, self.noteFormat[kind]);
            const mark = await self.pieces(label, { ...run, vert: run.vert ?? 'sup' }, scope);
            if (mark[0] && kind === 'footnote') mark[0].note = id;
            out.push(...mark);
            break;
          }
          case 'footnoteRef': case 'endnoteRef':
            if (scope.noteLabel) out.push(...(await self.pieces(scope.noteLabel, { ...run, vert: run.vert ?? 'sup' }, scope)));
            break;
          case 'drawing':
            await self.drawing(ch, run, scope, out, link);
            break;
          case 'pict': case 'object':
            await self.vml(ch, run, scope, out, link);
            break;
          case 'AlternateContent': {
            // The same picture or text box is stored twice; use the modern copy when it holds a drawing
            const choice = kids(ch, 'Choice').find((c) => byLocalName(c, 'drawing').length > 0);
            const pick = choice || kid(ch, 'Fallback');
            if (pick) await readRun(self, pick, run);
            break;
          }
        }
      }
    }
  }

  private async tab(run: RunProps, scope: Scope, out: Piece[], align?: Piece['tabAlign']): Promise<void> {
    const [p] = await this.pieces(' ', { ...run, vert: 'base' }, scope);
    if (p) out.push({ ...p, kind: 'tab', text: '', w: 0, brk: true, ...(align ? { tabAlign: align } : {}) });
  }

  /** Small guide text above its base text, as used in Japanese and Chinese. */
  private async ruby(el: Element, run: RunProps, scope: Scope, style: RunProps, out: Piece[]): Promise<void> {
    const read = async (name: string) => {
      const r = kid(kid(el, name), 'r');
      return this.pieces(byLocalName(kid(el, name) || el, 't').map((t) => t.textContent || '').join(''), merge(run, this.runOf(kid(r, 'rPr'), style)), scope);
    };
    const [base, over] = [await read('rubyBase'), await read('rt')];
    if (!base[0]) return;
    const width = (list: Piece[]) => list.reduce((s, p) => s + p.w, 0);
    const [bw, ow] = [width(base), width(over)];
    const w = Math.max(bw, ow);
    const raise = base[0].span.ascent * 0.92;
    const row = (list: Piece[], x: number, y: number): Op[] => list.map((p) => ({ t: 'text', x: (x += p.w) - p.w, y, s: p.text, f: p.span }));
    const top = raise + (over[0]?.span.ascent || 0);
    const art: Art = { w, h: top, draw: () => [...row(base, (w - bw) / 2, top), ...row(over, (w - ow) / 2, top - raise)] };
    out.push({ kind: 'object', span: base[0].span, text: '', w, brk: true, object: { w, ascent: top, descent: base[0].span.descent, art } });
  }

  private async math(el: Element, base: RunProps, scope: Scope, out: Piece[]): Promise<void> {
    const display = el.localName === 'oMathPara';
    const list = display ? kids(el, 'oMath') : [el];
    for (const [i, eq] of list.entries()) {
      const box = await typesetMath(eq, base.size || 11, display, async (text, props) => this.spans(text, { ...base, font: 'Cambria', kernFrom: undefined, ...props }, scope.fill));
      const span = (await this.spans(' ', base, scope.fill))[0].span;
      if (i > 0) out.push({ kind: 'newline', span, text: '', w: 0, brk: true });
      out.push({ kind: 'object', span, text: '', w: box.w, brk: true, object: { w: box.w, ascent: box.ascent, descent: box.descent, art: { w: box.w, h: box.ascent + box.descent, draw: () => [{ t: 'at', x: 0, y: box.ascent, ops: box.ops }] } } });
    }
  }

  // -------------------------------------------------------------- drawings
  private host(scope: Scope): ShapeHost {
    return {
      palette: this.model.palette,
      themeRoot: this.model.themeRoot,
      image: async (id, crop, size) => {
        const target = scope.rels.get(id);
        if (!target) return null;
        const key = await this.images.load(target, crop, size);
        if (!key) this.counts.pictures += 1;
        return key;
      },
      text: (content, base, width, fill) =>
        content.localName === 'txBody'
          ? this.slideText(content, base, scope, fill)
          : this.blocks(flattenBlocks(content), { ...scope, width, nested: true, fields: [], baseRun: merge<RunProps>(scope.baseRun, base), basePara: undefined, fill: fill ?? scope.fill }),
    };
  }

  /** Text of a SmartArt or chart shape, which uses PowerPoint's format instead of Word's. */
  private async slideText(body: Element, base: RunProps, scope: Scope, fill?: string): Promise<Block[]> {
    const out: Block[] = [];
    for (const p of kids(body, 'p')) {
      const pieces: Piece[] = [];
      const props = (el: Element | undefined): RunProps => {
        const c = readColor(kid(el, 'solidFill'), this.model.palette)?.hex;
        return { size: Number(attr(el, 'sz')) / 100 || undefined, bold: attr(el, 'b') ? attr(el, 'b') === '1' : undefined, italic: attr(el, 'i') ? attr(el, 'i') === '1' : undefined, color: c };
      };
      const start = merge<RunProps>({ font: 'Calibri', size: 12, color: 'auto' }, base, props(kid(kid(p, 'pPr'), 'defRPr')));
      for (const r of kids(p)) {
        if (r.localName === 'br') pieces.push(...(await this.pieces('\n', start, scope)));
        if (r.localName !== 'r' && r.localName !== 'fld') continue;
        pieces.push(...(await this.pieces(kid(r, 't')?.textContent || '', merge(start, props(kid(r, 'rPr'))), { ...scope, fill })));
      }
      const algn = attr(kid(p, 'pPr'), 'algn');
      const mark = (await this.spans(' ', start, fill))[0].span;
      out.push({ ...this.emptyPar(mark), pieces, align: algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left', line: 216, lineRule: 'auto' });
    }
    return out;
  }

  private async drawing(el: Element, run: RunProps, scope: Scope, out: Piece[], link?: string): Promise<void> {
    for (const frame of kids(el)) {
      if (frame.localName !== 'inline' && frame.localName !== 'anchor') continue;
      const extent = kid(frame, 'extent');
      let w = Number(attr(extent, 'cx')) / EMU_PER_PT || 0;
      let h = Number(attr(extent, 'cy')) / EMU_PER_PT || 0;
      const docPr = kid(frame, 'docPr');
      if (/^(1|true|on)$/.test(attr(docPr, 'hidden'))) continue;
      const data = kids(kid(frame, 'graphic'))[0];
      if (!data) continue;
      const floating = frame.localName === 'anchor';
      const share = (name: string) => {
        const el2 = kid(frame, name);
        const pct = (Number(kids(el2)[0]?.textContent) || 0) / 100000;
        return pct > 0 && scope.sheet ? pct * sheetArea(scope.sheet, attr(el2, 'relativeFrom'), name === 'sizeRelH') : 0;
      };
      const body = byLocalName(data, 'bodyPr')[0];
      const upright = /^(|horz)$/.test(attr(body, 'vert'));
      // A shape that fits itself to its text ignores the share of the page given for that direction
      const fits = Boolean(kid(body, 'spAutoFit'));
      if (floating) [w, h] = [(!(fits && !upright) && share('sizeRelH')) || w, (!(fits && upright) && share('sizeRelV')) || h];
      const room = scope.nested ? scope.width : Infinity;
      const inner = kids(data)[0];
      let art: Art | null = null;
      if (inner?.localName === 'chart') art = await this.chart(attr(inner, 'id'), w, h, scope);
      else if (inner?.localName === 'relIds') art = await this.smartArt(attr(inner, 'dm'), w, h, scope);
      else if (inner) {
        const lone = inner.localName === 'pic' ? kid(kid(kid(inner, 'spPr'), 'xfrm'), 'ext') : undefined;
        if ((!w || !h) && lone) [w, h] = [Number(attr(lone, 'cx')) / EMU_PER_PT || w, Number(attr(lone, 'cy')) / EMU_PER_PT || h];
        // A picture that is wider than its table cell is shown smaller, so that nothing is cut off
        if (!floating && w > room + 1) [w, h] = [room, (h * room) / w];
        art = await new ShapeReader(this.host(scope), this.chains).read(inner, w, h);
      }
      if (!art && inner?.localName === 'pic') art = await this.missingPicture(w, h, attr(docPr, 'descr') || attr(docPr, 'title'), scope);
      if (!art || (w <= 0 && h <= 0)) continue;
      const jump = kid(docPr, 'hlinkClick');
      const target = jump ? scope.rels.get(attr(jump, 'id')) : undefined;
      const [glue] = await this.pieces(' ', run, scope, target && /^https?:/i.test(target) ? target : link);
      if (!glue) continue;
      const span = { ...glue.span, underline: undefined, strike: undefined };
      if (!floating) {
        const fx = kid(frame, 'effectExtent');
        const turned = Boolean(Number(attr(byLocalName(data, 'xfrm')[0], 'rot')));
        const [el2, et, er, eb] = ['l', 't', 'r', 'b'].map((s) => (turned ? Math.max(0, Number(attr(fx, s)) || 0) / EMU_PER_PT : 0));
        const own = art;
        const full: Art = turned ? { w: w + el2 + er, h: h + et + eb, parts: [{ m: [1, 0, 0, 1, el2, et], art: own }] } : own;
        out.push({ kind: 'object', span, text: '', w: full.w, brk: true, object: { w: full.w, ascent: full.h, descent: 0, art: full } });
        continue;
      }
      out.push({ kind: 'anchor', span, text: '', w: 0, brk: true, anchor: this.readAnchor(frame, art, w, h) });
    }
  }

  private readAnchor(frame: Element, art: Art, w: number, h: number): Anchor {
    const axis = (name: string): AxisPosition => {
      const el = kid(frame, name) || kids(frame, 'AlternateContent').flatMap((a) => kids(a, 'Choice')).map((c) => kid(c, name)).find(Boolean);
      const pct = kids(el).find((k) => /^pctPos/.test(k.localName));
      return {
        from: attr(el, 'relativeFrom') || 'column',
        align: kid(el, 'align')?.textContent?.trim() || undefined,
        offset: (Number(kid(el, 'posOffset')?.textContent) || 0) / EMU_PER_PT,
        percent: pct ? (Number(pct.textContent) || 0) / 100000 : undefined,
      };
    };
    const wrapEl = kids(frame).find((k) => /^wrap/.test(k.localName));
    const kind = wrapEl?.localName || 'wrapNone';
    const dist = (['distL', 'distT', 'distR', 'distB'] as const).map((d) => (Number(attr(wrapEl, d) || attr(frame, d)) || 0) / EMU_PER_PT) as Anchor['gap'];
    const side = attr(wrapEl, 'wrapText');
    const poly = kid(wrapEl, 'wrapPolygon');
    const points = poly ? kids(poly).map((p): [number, number] => [(Number(attr(p, 'x')) || 0) / 21600, (Number(attr(p, 'y')) || 0) / 21600]) : [];
    const simple = /^(1|true|on)$/.test(attr(frame, 'simplePos'));
    const at = kid(frame, 'simplePos');
    return {
      id: this.nextId++,
      art: { ...art, w, h },
      h: simple ? { from: 'page', offset: Number(attr(at, 'x')) / EMU_PER_PT || 0 } : axis('positionH'),
      v: simple ? { from: 'page', offset: Number(attr(at, 'y')) / EMU_PER_PT || 0 } : axis('positionV'),
      wrap: kind === 'wrapSquare' ? 'square' : kind === 'wrapTight' || kind === 'wrapThrough' ? 'tight' : kind === 'wrapTopAndBottom' ? 'topAndBottom' : 'none',
      side: side === 'left' || side === 'right' || side === 'largest' ? side : 'both',
      gap: dist,
      ...(points.length > 2 ? { polygon: points } : {}),
      behind: /^(1|true|on)$/.test(attr(frame, 'behindDoc')),
      z: Number(attr(frame, 'relativeHeight')) || 0,
    };
  }

  /** A grey frame with the picture's description, for files that no browser can open. */
  private async missingPicture(w: number, h: number, label: string, scope: Scope): Promise<Art | null> {
    if (w < 4 || h < 4) return null;
    const note = `[Picture not shown${label ? `: ${label.slice(0, 80)}` : ''}]`;
    const run: RunProps = { size: Math.max(5, Math.min(9, h / 2, w / 8)), italic: true, color: '#64748B', font: 'Arial' };
    const mark = (await this.spans(' ', run, undefined))[0].span;
    return {
      w, h,
      draw: (dw, dh) => [{ t: 'path', d: `M0 0 H${dw} V${dh} H0 Z`, stroke: '#CBD5E1', w: 0.5 }],
      text: { blocks: [{ ...this.emptyPar(mark), pieces: await this.pieces(note, run, scope), align: 'center' }], inset: [1, 1, 1, 1], anchor: 'center' },
    };
  }

  private async chart(relId: string, w: number, h: number, scope: Scope): Promise<Art | null> {
    const path = scope.rels.get(relId);
    const xml = path ? await this.text(path) : null;
    if (!xml) return null;
    const label = async (text: string, props: RunProps) => {
      const parts = await this.spans(text, merge<RunProps>({ font: 'Calibri', size: 10, color: '#595959' }, props), undefined);
      return { w: parts.reduce((s, p) => s + spanWidth(p.text, p.span), 0), parts };
    };
    try {
      const art = await readChart(parseXml(xml), w, h, this.model.palette, label);
      if (art) return art;
    } catch {
      // Shown as a labelled frame below
    }
    this.counts.charts += 1;
    return this.missingPicture(w, h, 'chart', scope);
  }

  /** SmartArt files include a ready drawing made of plain shapes. */
  private async smartArt(dataRel: string, w: number, h: number, scope: Scope): Promise<Art | null> {
    const dataPath = scope.rels.get(dataRel);
    const xml = dataPath ? await this.text(dataPath) : null;
    const id = xml ? attr(byLocalName(parseXml(xml), 'dataModelExt')[0], 'relId') : '';
    const path = (id && scope.rels.get(id)) || dataPath?.replace(/data(\d*\.xml)$/, 'drawing$1');
    const drawing = path ? await this.text(path) : null;
    const tree = drawing ? byLocalName(parseXml(drawing), 'spTree')[0] : undefined;
    if (!tree) {
      this.counts.charts += 1;
      return this.missingPicture(w, h, 'diagram', scope);
    }
    return new ShapeReader({ ...this.host({ ...scope, rels: await this.relsFor(path!) }) }).read(tree, w, h);
  }

  private async vml(el: Element, run: RunProps, scope: Scope, out: Piece[], link?: string): Promise<void> {
    const reader = new VmlReader(this.host(scope), this.vmlBoxes);
    reader.wordArt = (text, props, alpha, w, h, hollow) => this.wordArt(text, props, alpha, w, h, hollow);
    for (const shape of kids(el)) {
      if (!/^(shape|rect|roundrect|oval|line|group)$/.test(shape.localName)) continue;
      const css = vmlStyle(shape);
      if (/hidden/.test(css.visibility || '')) continue;
      const rule = /^(t|true|1)$/i.test(attr(shape, 'hr'));
      let w = cssLength(css.width) || 0;
      let h = cssLength(css.height) || 0;
      let [x, y] = [(cssLength(css['margin-left']) || 0) + (cssLength(css.left) || 0), (cssLength(css['margin-top']) || 0) + (cssLength(css.top) || 0)];
      if (shape.localName === 'line') {
        const pair = (raw: string) => raw.split(',').map((v) => cssLength(v) || 0);
        const [a, b] = [pair(attr(shape, 'from')), pair(attr(shape, 'to'))];
        [x, y, w, h] = [x + a[0], y + (a[1] || 0), b[0] - a[0], (b[1] || 0) - (a[1] || 0)];
      }
      if (rule) {
        const pct = Number(attr(shape, 'hrpct'));
        w = w || (scope.width * (pct > 0 ? pct / 1000 : 1));
        h = h || 1.5;
      }
      if (!w && !h) continue;
      const floating = /absolute/.test(css.position || '') || shape.localName === 'line';
      // Newer files also give the place and size as a share of the page, in tenths of a percent
      const share = (n: string) => (Number(css[`mso-${n}-percent`]) || 0) / 1000;
      if (floating && scope.sheet) {
        if (share('width') > 0) w = share('width') * sheetArea(scope.sheet, css['mso-width-relative'] || 'page', true);
        if (share('height') > 0) h = share('height') * sheetArea(scope.sheet, css['mso-height-relative'] || 'page', false);
      }
      if (!floating && w > scope.width + 1 && scope.nested) [w, h] = [scope.width, (h * scope.width) / w];
      let art = await reader.read(shape, w, h);
      if (!art) art = await this.missingPicture(w, h, attr(kid(shape, 'imagedata'), 'title'), scope);
      const [glue] = await this.pieces(' ', run, scope, link);
      if (!art || !glue) continue;
      const span = { ...glue.span, underline: undefined, strike: undefined };
      if (!floating) {
        out.push({ kind: 'object', span, text: '', w, brk: true, object: { w, ascent: h, descent: 0, art } });
        continue;
      }
      const hRel = css['mso-position-horizontal-relative'] || 'text';
      const vRel = css['mso-position-vertical-relative'] || 'text';
      const hAt = css['mso-position-horizontal'];
      const vAt = css['mso-position-vertical'];
      const wrapEl = kids(shape).find((k) => k.localName === 'wrap');
      const wrap = attr(wrapEl, 'type');
      const side = attr(wrapEl, 'side');
      const dist = (n: string, d: number) => cssLength(css[`mso-wrap-distance-${n}`]) ?? d;
      const from = (rel: string, own: string) => (rel === 'margin' || rel === 'page' ? rel : /-margin-area$/.test(rel) ? `${rel.split('-')[0]}Margin` : own);
      out.push({
        kind: 'anchor', span, text: '', w: 0, brk: true,
        anchor: {
          id: this.nextId++, art: { ...art, w, h },
          h: { from: from(hRel, 'column'), align: hAt && hAt !== 'absolute' ? hAt : undefined, offset: x, percent: css['mso-left-percent'] && share('left') ? share('left') : undefined },
          v: { from: from(vRel, vRel === 'line' ? 'line' : 'paragraph'), align: vAt && vAt !== 'absolute' ? vAt : undefined, offset: y, percent: css['mso-top-percent'] && share('top') ? share('top') : undefined },
          wrap: wrap === 'square' ? 'square' : wrap === 'tight' || wrap === 'through' ? 'tight' : wrap === 'topAndBottom' ? 'topAndBottom' : 'none',
          side: side === 'left' || side === 'right' || side === 'largest' ? side : 'both',
          gap: [dist('left', 9), dist('top', 0), dist('right', 9), dist('bottom', 0)],
          behind: Number(css['z-index']) < 0,
          z: Number(css['z-index']) || 0,
        },
      });
    }
  }

  /** Text stretched over its whole frame, such as a watermark. */
  private async wordArt(text: string, run: RunProps, alpha: number, w: number, h: number, hollow: boolean): Promise<Art> {
    const lines = text.split(/\r?\n/);
    const color = mixColors(run.color && run.color !== 'auto' ? run.color : '#C0C0C0', '#FFFFFF', alpha);
    const rows = await Promise.all(lines.map((t) => this.spans(t, { ...run, color }, undefined)));
    const size = run.size || 40;
    const widths = rows.map((r) => r.reduce((s, p) => s + spanWidth(p.text, p.span), 0));
    const full = Math.max(1, ...widths);
    const rowH = size * 0.95;
    return {
      w, h,
      draw: () => [{
        t: 'group',
        m: [w / full, 0, 0, h / (rowH * rows.length), 0, 0],
        ops: rows.flatMap((r, i) => {
          let x = (full - widths[i]) / 2;
          return r.map((p): Op => ({ t: 'text', x: (x += spanWidth(p.text, p.span)) - spanWidth(p.text, p.span), y: rowH * i + size * 0.74, s: p.text, f: p.span, ...(hollow ? { outline: (0.75 * full) / w } : {}) }));
        }),
      }],
    };
  }

  // ------------------------------------------------------------ paragraphs
  private async paragraph(p: Element, scope: Scope, near: { prevStyle?: string; nextStyle?: string; first?: boolean; last?: boolean }, bookmarks: string[]): Promise<Par> {
    const { model } = this;
    const pPr = kid(p, 'pPr');
    const styleId = model.paraStyleId(p);
    const own = model.paraProps(pPr);
    const fromStyle = model.stylePara(styleId);
    const numId = own.numId ?? fromStyle.numId;
    const listed = Boolean(numId && numId !== '0');
    const ilvl = own.ilvl ?? fromStyle.ilvl ?? 0;
    const list = listed ? model.levelPara(numId!, ilvl) : undefined;
    const para = merge<ParaProps>(model.defaultPara, scope.basePara, ...(own.numId ? [fromStyle, list] : [list, fromStyle]), own);
    const style = model.styleRun(styleId);
    const base = merge<RunProps>(model.defaultRun, scope.baseRun, style);
    const here: Scope = para.fill ? { ...scope, fill: para.fill } : scope;

    const info = { bookmarks: [...bookmarks] };
    const pieces: Piece[] = [];
    await this.inlines(p, here, base, style, pieces, info);
    // A hyphen at the end of one run may end the line even when the word goes on in the next run
    pieces.forEach((q, i) => {
      const next = pieces[i + 1];
      if (q.kind === 'word' && !q.brk && next?.kind === 'word' && /[^\s\-\u2010\u2013\u2014][-\u2010\u2013\u2014]$/.test(q.text) && /^[\p{L}\p{N}]/u.test(next.text)) q.brk = true;
    });
    const markRun = merge<RunProps>(base, this.runOf(kid(pPr, 'rPr'), style));
    const mark = (await this.spans(' ', { ...markRun, vert: 'base' }, here.fill))[0].span;

    let before = para.before || 0;
    let after = para.after || 0;
    if (para.contextual) {
      if (near.prevStyle === styleId) before = 0;
      if (near.nextStyle === styleId) after = 0;
    }
    if (para.beforeAuto && (near.first || (listed && near.prevStyle === styleId))) before = 0;
    if (para.afterAuto && ((near.last && scope.nested) || (listed && near.nextStyle === styleId))) after = 0;
    const left = Math.min(para.left || 0, scope.width * 0.9);
    const right = Math.min(para.right || 0, scope.width * 0.8);
    let first = para.firstLine || 0;

    if (listed) {
      const marker = model.nextMarker(numId!, ilvl);
      if (marker?.text) {
        const run = merge<RunProps>(base, this.runOf(kid(pPr, 'rPr'), style), marker.run, { underline: marker.run.underline ?? '', strike: marker.run.strike ?? markRun.strike, vert: 'base', background: marker.run.background ?? null });
        const lead = await this.pieces(marker.text, run, here);
        const w = lead.reduce((s, q) => s + q.w, 0);
        if (marker.align === 'right' || marker.align === 'end') first -= w;
        else if (marker.align === 'center') first -= w / 2;
        for (const q of lead) q.brk = false;
        if (marker.suffix === 'tab') await this.tab(run, here, lead);
        else if (marker.suffix === 'space') lead.push(...(await this.pieces(' ', run, here)));
        pieces.unshift(...lead);
      }
    }

    const b = para.borders || {};
    const boxed = Boolean(para.fill) || Object.values(b).some((s) => s?.on);
    const align = para.align || 'left';
    const bidi = Boolean(para.bidi);
    const level = para.outlineLevel;
    const words = pieces.map((q) => (q.kind === 'space' || q.kind === 'tab' || q.kind === 'newline' ? ' ' : q.text)).join('').replace(/\s+/g, ' ').trim();
    return {
      type: 'par',
      pieces,
      left: bidi ? right : left,
      right: bidi ? left : right,
      first: bidi ? 0 : first,
      // In right-to-left paragraphs Word's "left" means the side where the text starts
      align: bidi ? (align === 'left' ? 'right' : align === 'right' ? 'left' : align) : align,
      line: para.line, lineRule: para.lineRule,
      tabs: (para.tabs || []).filter((t) => t.kind !== 'clear').sort((x, y) => x.pos - y.pos),
      before, after,
      keepNext: Boolean(para.keepNext), keepLines: Boolean(para.keepLines), widow: para.widowControl !== false,
      breakBefore: Boolean(para.pageBreakBefore),
      bidi, mark, snapToGrid: para.snapToGrid !== false,
      ...(boxed ? { box: { key: JSON.stringify([para.fill, b, left + Math.min(0, first), right]), fill: para.fill || undefined, left: b.left, right: b.right, top: b.top, bottom: b.bottom, between: b.between } } : {}),
      ...(info.bookmarks.length ? { bookmarks: info.bookmarks } : {}),
      ...(level !== undefined && level < 9 && words && !scope.nested && !scope.story ? { heading: { level: level + 1, text: words.slice(0, 200) } } : {}),
    };
  }

  /** Read paragraphs and tables in order. `follow` is the element after them, if any. */
  private async blocks(els: Element[], scope: Scope, follow?: Element): Promise<Block[]> {
    const out: Block[] = [];
    const real = els.filter((e) => e.localName !== 'bookmarkStart');
    let runIn: Par | null = null;
    const styleAt = (el: Element | undefined) => (el?.localName === 'p' ? this.model.paraStyleId(el) : undefined);
    let waiting: Piece[] = [];
    let marks: string[] = [];
    let frame: { key: string; el: Element; blocks: Block[] } | null = null;
    const closeFrame = async () => {
      if (!frame) return;
      const piece = await this.frame(frame.el, frame.blocks, scope);
      frame = null;
      waiting.push(piece);
    };
    for (const el of els) {
      if (el.localName === 'bookmarkStart') {
        if (attr(el, 'name')) marks.push(attr(el, 'name'));
        continue;
      }
      const i = real.indexOf(el);
      if (el.localName === 'tbl') {
        await closeFrame();
        const table = await this.table(el, scope);
        if (!table) continue;
        const float = kid(kid(el, 'tblPr'), 'tblpPr');
        const next = real.slice(i + 1).find((e) => e.localName === 'p' || !kid(kid(e, 'tblPr'), 'tblpPr')) || follow;
        const total = table.widths.reduce((a, c) => a + c, 0);
        const wide = total >= scope.width * 0.85;
        if (float && !scope.nested && (!next || next.localName === 'p')) {
          waiting.push(await this.floatingTable(float, table, total, wide));
          continue;
        }
        if (float && !scope.nested) this.placeWideTable(float, table, total, scope.width);
        out.push(table);
        continue;
      }
      const style = this.model.paraStyleId(el);
      const framePr = this.framePr(el, style);
      // Word ignores frames inside tables, apart from large first letters
      const inFrame = framePr && (!scope.nested || /^(drop|margin)$/.test(attr(framePr, 'dropCap'))) && (attr(framePr, 'w') || attr(framePr, 'dropCap') || attr(framePr, 'hAnchor') || attr(framePr, 'x') || attr(framePr, 'xAlign') || attr(framePr, 'wrap')) && !(attr(framePr, 'dropCap') === 'none' && framePr.attributes.length === 1);
      const key = inFrame ? Array.from(framePr!.attributes).map((a) => `${a.localName}=${a.value}`).sort().join('|') : '';
      if (frame && (frame as { key: string }).key !== key) await closeFrame();
      const par = await this.paragraph(el, inFrame ? { ...scope, width: twips(framePr, 'w') || scope.width, nested: true } : scope, { prevStyle: styleAt(real[i - 1]), nextStyle: styleAt(real[i + 1] || follow), first: i === 0, last: i === real.length - 1 }, marks);
      marks = [];
      if (inFrame) {
        frame ??= { key, el: framePr!, blocks: [] };
        (frame as { blocks: Block[] }).blocks.push(par);
        continue;
      }
      if (waiting.length > 0) {
        par.pieces.unshift(...waiting);
        waiting = [];
      }
      if (runIn) {
        // The paragraph before has a hidden mark, so this one goes on in the same line
        const lead: Par = runIn;
        runIn = null;
        Object.assign(lead, { pieces: [...lead.pieces, ...par.pieces], after: par.after, keepNext: par.keepNext, mark: par.mark, bookmarks: [...(lead.bookmarks || []), ...(par.bookmarks || [])] });
        if (this.hidesMark(el)) runIn = lead;
        continue;
      }
      if (this.hidesMark(el) && real[i + 1]?.localName === 'p' && !kid(kid(el, 'pPr'), 'sectPr')) runIn = par;
      // Word requires a paragraph after a nested table; it is not meant to be seen
      if (scope.nested && i === real.length - 1 && i > 0 && real[i - 1].localName === 'tbl' && par.pieces.length === 0) par.filler = true;
      out.push(par);
    }
    await closeFrame();
    if (waiting.length > 0) {
      const last = [...out].reverse().find((b): b is Par => b.type === 'par' && !b.filler);
      if (last) last.pieces.push(...waiting);
      else out.push({ ...this.emptyPar((await this.spans(' ', this.model.defaultRun, undefined))[0].span), pieces: waiting });
    }

    // Neighbours with the same frame or shading are drawn as one box, as Word does
    out.forEach((b, i) => {
      const next = out[i + 1];
      if (b.type === 'par' && next?.type === 'par' && b.box && next.box && b.box.key === next.box.key) {
        b.joinsNext = true;
        next.joinsPrev = true;
      }
    });
    return out;
  }

  /** Frame settings of a paragraph, with those of its style filled in. */
  private framePr(p: Element, style: string): Element | undefined {
    const layers = [...this.model.chain(style), p].map((s) => kid(kid(s, 'pPr'), 'framePr')).filter((f): f is Element => Boolean(f));
    if (layers.length < 2) return layers[0];
    const all = layers[0].cloneNode(false) as Element;
    for (const f of layers.slice(1)) for (const a of Array.from(f.attributes)) all.setAttributeNS(a.namespaceURI, a.name, a.value);
    return all;
  }

  /** The paragraph mark itself is hidden, which joins the paragraph to the next one. */
  private hidesMark(p: Element): boolean {
    const rPr = kid(kid(p, 'pPr'), 'rPr');
    return flagOn(kid(rPr, 'vanish')) || flagOn(kid(rPr, 'specVanish'));
  }

  private async frame(el: Element, blocks: Block[], scope: Scope): Promise<Piece> {
    const drop = attr(el, 'dropCap');
    const cap = drop === 'drop' || drop === 'margin';
    const natural = naturalWidth(blocks);
    const w = twips(el, 'w') || Math.min(scope.width, natural.max);
    const fixed = attr(el, 'hRule') === 'exact';
    const h = attr(el, 'hRule') === 'auto' ? 0 : twips(el, 'h');
    const rel = (raw: string, own: string) => (raw === 'page' || raw === 'margin' ? raw : own);
    const [hs, vs] = [twips(el, 'hSpace'), twips(el, 'vSpace')];
    const wrap = attr(el, 'wrap');
    const anchorH = attr(el, 'hAnchor') || 'text';
    const art: Art = { w, h: h || 0, text: { blocks, inset: [0, 0, 0, 0], anchor: 'top', grows: !fixed } };
    const pars = blocks.filter((b): b is Par => b.type === 'par');
    const box = pars[0]?.box;
    if (h > 0 && box && pars.length === blocks.length && pars.every((p) => p.box?.key === box.key)) {
      // The border goes around the whole frame, not only around the lines of text in it
      for (const p of pars) p.box = undefined;
      const out = (s: BorderSide | undefined) => (s?.on ? s.space + s.width / 2 : 0);
      art.draw = (dw, dh) => {
        const [l, t, r, b] = [-out(box.left), -out(box.top), dw + out(box.right), dh + out(box.bottom)];
        return [
          ...(box.fill ? [{ t: 'rect' as const, x: l, y: t, w: r - l, h: b - t, fill: box.fill }] : []),
          ...(box.top?.on ? borderLine(box.top, l, t, r, t) : []), ...(box.bottom?.on ? borderLine(box.bottom, l, b, r, b) : []),
          ...(box.left?.on ? borderLine(box.left, l, t, l, b) : []), ...(box.right?.on ? borderLine(box.right, r, t, r, b) : []),
        ];
      };
    }
    const mark = (await this.spans(' ', this.model.defaultRun, undefined))[0].span;
    return {
      kind: 'anchor', span: mark, text: '', w: 0, brk: true,
      anchor: {
        id: this.nextId++, art,
        h: { from: rel(anchorH, 'column'), align: attr(el, 'xAlign') || undefined, offset: drop === 'margin' ? -w - hs : twips(el, 'x') },
        v: { from: cap ? 'paragraph' : rel(attr(el, 'vAnchor') || 'margin', 'paragraph'), align: cap ? undefined : attr(el, 'yAlign') || undefined, offset: cap ? 0 : twips(el, 'y') },
        wrap: wrap === 'none' ? 'none' : drop === 'margin' ? 'none' : cap || /^(around|tight|through|auto)$/.test(wrap) ? 'square' : wrap === 'notBeside' || !wrap ? (w > scope.width * 0.7 ? 'topAndBottom' : 'square') : 'square',
        side: 'both', gap: [cap ? 0 : hs, vs, hs, vs], behind: false, z: 0,
      },
    };
  }

  private async floatingTable(el: Element, table: Table, w: number, wide: boolean): Promise<Piece> {
    const rel = (raw: string, own: string) => (raw === 'page' || raw === 'margin' ? raw : own);
    const mark = (await this.spans(' ', this.model.defaultRun, undefined))[0].span;
    const pad = table.rows[0]?.cells[0]?.pad[0] || 0;
    return {
      kind: 'anchor', span: mark, text: '', w: 0, brk: true,
      anchor: {
        id: this.nextId++,
        art: { w, h: 0, text: { blocks: [{ ...table, x: 0, align: 'left' }], inset: [0, 0, 0, 0], anchor: 'top', grows: true } },
        h: { from: rel(attr(el, 'horzAnchor'), 'column'), align: attr(el, 'tblpXSpec') || undefined, offset: twips(el, 'tblpX') - (this.model.wordCompat < 15 ? pad : 0) },
        v: { from: rel(attr(el, 'vertAnchor') || 'margin', 'paragraph'), align: attr(el, 'tblpYSpec') && attr(el, 'tblpYSpec') !== 'inline' ? attr(el, 'tblpYSpec') : undefined, offset: twips(el, 'tblpY') },
        wrap: wide ? 'topAndBottom' : 'square', side: 'both',
        gap: [twips(el, 'leftFromText'), twips(el, 'topFromText'), twips(el, 'rightFromText'), twips(el, 'bottomFromText')],
        behind: false, z: 0, table,
      },
    };
  }

  /** A floating table that leaves no room for text beside it is laid out like an ordinary one. */
  private placeWideTable(el: Element, table: Table, total: number, width: number): void {
    const spec = attr(el, 'tblpXSpec');
    if (spec === 'center') table.x = (width - total) / 2;
    else if (spec === 'right') table.x = width - total;
    else if (attr(el, 'horzAnchor') !== 'page') table.x = twips(el, 'tblpX');
    table.align = 'left';
  }

  // ---------------------------------------------------------------- tables
  private async table(tbl: Element, scope: Scope): Promise<Table | null> {
    const { model } = this;
    const tblPr = kid(tbl, 'tblPr');
    const rowEls = flattenRows(tbl, 'tr').filter((r) => flattenRows(r, 'tc').length > 0);
    if (rowEls.length === 0) return null;
    const style = new TableStyle(model, tblPr);
    const pads = { left: 5.4, right: 5.4, top: 0, bottom: 0, ...style.cellMargins };
    const layoutFixed = attr(kid(tblPr, 'tblLayout'), 'type') === 'fixed';

    const source = rowEls.map((r) => {
      const trPr = kid(r, 'trPr');
      const skip = (name: string) => Math.max(0, Number(attr(kid(trPr, name), 'val')) || 0);
      return {
        trPr,
        before: skip('gridBefore'),
        after: skip('gridAfter'),
        cells: flattenRows(r, 'tc').map((tc) => {
          const tcPr = kid(tc, 'tcPr');
          const w = kid(tcPr, 'tcW');
          return {
            tc, tcPr,
            span: Math.max(1, Math.min(200, Number(attr(kid(tcPr, 'gridSpan'), 'val')) || 1)),
            w: attr(w, 'type') === 'dxa' || !attr(w, 'type') ? twips(w, 'w') : 0,
          };
        }),
      };
    });
    const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => twips(g, 'w'));
    let cols = Math.max(1, ...source.map((r) => r.before + r.after + r.cells.reduce((s, c) => s + c.span, 0)));
    const uneven = source.some((r) => r.before + r.after + r.cells.reduce((s, c) => s + c.span, 0) < cols);
    if (uneven && source.every((r) => r.before + r.after === 0 && r.cells.every((c) => c.w > 0))) {
      // Rows that do not share one grid: build it from the widths of all their cells
      const edges = [0];
      const add = (x: number) => {
        if (!edges.some((e) => Math.abs(e - x) < 1.5)) edges.push(x);
      };
      for (const r of source) r.cells.reduce((x, c) => (add(x + c.w), x + c.w), 0);
      edges.sort((a, b) => a - b);
      const nearest = (x: number) => edges.reduce((best, e, i) => (Math.abs(e - x) < Math.abs(edges[best] - x) ? i : best), 0);
      for (const r of source) {
        let x = 0;
        for (const c of r.cells) {
          const from = nearest(x);
          x += c.w;
          c.span = Math.max(1, nearest(x) - from);
        }
      }
      cols = edges.length - 1;
      grid.splice(0, grid.length, ...edges.slice(1).map((e, i) => e - edges[i]));
    }

    // Column widths: the grid Word saved, else the widths of the cells, else what the contents need
    let widths = grid.slice(0, cols);
    let measured = false;
    const tblW = kid(tblPr, 'tblW');
    const asked = attr(tblW, 'type') === 'dxa' ? twips(tblW, 'w') : 0;
    const gridSum = widths.reduce((a, b) => a + b, 0);
    const stale = !layoutFixed && asked > 0 && Math.abs(gridSum - asked) > asked * 0.05;
    if (widths.length < cols || widths.some((w) => w <= 0) || stale) {
      const known = Array.from({ length: cols }, () => 0);
      for (const r of source) {
        let c = r.before;
        for (const cell of r.cells) {
          if (cell.w > 0) for (let k = c; k < Math.min(cols, c + cell.span); k++) known[k] = known[k] || (cell.span === 1 ? cell.w : 0);
          c += cell.span;
        }
      }
      const open = known.filter((w) => w <= 0).length;
      const left = asked - known.reduce((a, b) => a + b, 0);
      if (open > 0 && open < cols && left > open * 6) known.forEach((w, i) => (known[i] = w || left / open));
      const knownSum = known.reduce((a, b) => a + b, 0);
      // Some files keep an old grid; the widths of the cells then add up to the width the table asks for
      if (known.every((w) => w > 0) && (!stale || Math.abs(knownSum - asked) < Math.abs(gridSum - asked))) widths = known;
      else if (!stale || widths.length < cols) {
        widths = Array.from({ length: cols }, () => scope.width / cols);
        measured = !layoutFixed;
      }
    }
    let total = widths.reduce((a, b) => a + b, 0);
    const wanted = attr(tblW, 'type') === 'pct' ? (attr(tblW, 'w').endsWith('%') ? parseFloat(attr(tblW, 'w')) / 100 : Number(attr(tblW, 'w')) / 5000) * scope.width : measured ? asked : 0;
    if (wanted > 0 && wanted <= scope.width * 1.5) total = wanted;
    const indent = kid(tblPr, 'tblInd') || style.tableProp('tblInd');
    // A table never runs off the paper, where its last columns would be lost
    const loose = Boolean(kid(tblPr, 'tblpPr')) && scope.sheet && !scope.nested;
    const room = loose ? scope.sheet!.width - 8 : scope.nested ? scope.width : scope.width + Math.max(0, (scope.edge || 0) - 4) - Math.min(0, twips(indent, 'w'));
    total = Math.max(12, Math.min(total, room));
    const scale = total / (widths.reduce((a, b) => a + b, 0) || 1);
    widths = widths.map((w) => Math.max(1, w * scale));

    const rows: Row[] = [];
    const open: Array<Cell | null> = Array.from({ length: cols }, () => null);
    for (let r = 0; r < source.length; r++) {
      const { trPr, before, cells: cellEls } = source[r];
      const trH = kid(trPr, 'trHeight');
      const cells: Cell[] = [];
      let col = before;
      for (let c = 0; c < before; c++) open[c] = null;
      for (const { tc, tcPr, span: raw } of cellEls) {
        if (col >= cols) break;
        const span = Math.min(raw, cols - col);
        const vMerge = kid(tcPr, 'vMerge');
        const anchor = open[col];
        if (vMerge && attr(vMerge, 'val') !== 'restart' && anchor && anchor.col === col) {
          anchor.rowSpan += 1;
          const b = parseBorders(kid(tcPr, 'tcBorders'));
          if (b?.bottom) anchor.bottom = b.bottom;
          else if (r === source.length - 1 && !parseBorders(kid(tcPr, 'tcBorders'))?.bottom) anchor.bottom = anchor.bottom?.on ? anchor.bottom : style.whole.borders?.bottom;
          col += span;
          continue;
        }

        const layers = style.layers(r, col, span, source.length, cols);
        const own = parseBorders(kid(tcPr, 'tcBorders'));
        const edge = (side: 'left' | 'top' | 'right' | 'bottom'): BorderSide | undefined => {
          const outer = side === 'left' ? col === 0 : side === 'top' ? r === 0 : side === 'right' ? col + span >= cols : r === source.length - 1;
          const inside = side === 'left' || side === 'right' ? 'insideV' : 'insideH';
          let found = outer ? style.whole.borders?.[side] : style.whole.borders?.[inside];
          for (const { name, layer } of layers) {
            // A row style's left and right belong to the ends of the row; a column style's top and bottom to its ends
            const within =
              (/Row$|Horz$/.test(name) && ((side === 'left' && col > 0) || (side === 'right' && col + span < cols))) ||
              (/Col$|Vert$/.test(name) && ((side === 'top' && r > 0) || (side === 'bottom' && r < source.length - 1)));
            const v = within ? layer.borders?.[inside] : layer.borders?.[side];
            if (v) found = v;
          }
          return own?.[side] || found;
        };

        let fill = style.whole.fill;
        for (const { layer } of layers) if (layer.fill) fill = layer.fill;
        const shd = kid(tcPr, 'shd');
        if (shd) fill = parseFill(shd) || (attr(shd, 'fill') === 'auto' ? undefined : fill);

        const mar = { ...pads, ...parseMargins(kid(tcPr, 'tcMar')) };
        const cellW = widths.slice(col, col + span).reduce((a, b) => a + b, 0);
        if (mar.left + mar.right > cellW - 6) [mar.left, mar.right] = [Math.min(mar.left, cellW * 0.1), Math.min(mar.right, cellW * 0.1)];
        const inner = Math.max(8, cellW - mar.left - mar.right);
        const dir = attr(kid(tcPr, 'textDirection'), 'val');
        const vAlign = attr(kid(tcPr, 'vAlign'), 'val');
        const cell: Cell = {
          col, span, rowSpan: 1,
          blocks: await this.blocks(flattenBlocks(tc), {
            ...scope, width: /^(btLr|tbRl)/.test(dir) ? 400 : inner, nested: true,
            baseRun: merge<RunProps>(scope.baseRun, style.whole.run, ...layers.map((l) => l.layer.run)),
            basePara: merge<ParaProps>(style.whole.para, ...layers.map((l) => l.layer.para)),
            fill: fill ?? scope.fill,
          }),
          pad: [mar.left, mar.top, mar.right, mar.bottom],
          left: edge('left'), top: edge('top'), right: edge('right'), bottom: edge('bottom'),
          fill,
          align: vAlign === 'center' ? 'center' : vAlign === 'bottom' ? 'bottom' : 'top',
          ...(/^btLr/.test(dir) ? { direction: 'ccw' as const } : /^tbRl/.test(dir) ? { direction: 'cw' as const } : {}),
        };
        cells.push(cell);
        for (let c = col; c < col + span; c++) open[c] = null;
        if (vMerge) open[col] = cell;
        col += span;
      }
      for (let c = col; c < cols; c++) open[c] = null;
      const lead = cells[0]?.blocks[0];
      rows.push({
        cells, height: Math.min(1400, twips(trH, 'val')), exact: attr(trH, 'hRule') === 'exact' && twips(trH, 'val') > 0,
        cantSplit: flagOn(kid(trPr, 'cantSplit')), keepNext: lead?.type === 'par' && lead.keepNext,
        breakBefore: lead?.type === 'par' && lead.breakBefore,
      });
    }

    if (measured) this.fitColumns(rows, widths, wanted > 0 ? total : 0, scope.width);
    total = widths.reduce((a, b) => a + b, 0);
    if (flagOn(kid(tblPr, 'bidiVisual'))) {
      widths.reverse();
      for (const row of rows) {
        for (const c of row.cells) {
          c.col = cols - c.col - c.span;
          [c.left, c.right] = [c.right, c.left];
        }
      }
    }

    let headerRows = 0;
    while (headerRows < rows.length - 1 && flagOn(kid(source[headerRows].trPr, 'tblHeader'))) headerRows++;
    if (headerRows === 0 && rows.length > 1 && style.repeatsHeader) headerRows = 1;
    if (rows.slice(0, headerRows).some((row, r) => row.cells.some((c) => r + c.rowSpan > headerRows))) headerRows = 0;

    const jc = attr(kid(tblPr, 'jc'), 'val') || attr(style.tableProp('jc'), 'val');
    let ind = attr(indent, 'type') === 'pct' ? 0 : twips(indent, 'w');
    if (ind + total > room) ind = Math.max(0, Math.min(ind, room - total));
    // Up to Word 2010 the text of the first column lines up with the margin; later versions line up the border
    const shift = scope.nested || model.wordCompat >= 15 ? 0 : -pads.left;
    const align = jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : 'left';
    return { type: 'table', widths, x: align === 'left' ? ind + shift : 0, align, rows, headerRows };
  }

  /** Share the width out by what each column holds, for tables saved without column widths. */
  private fitColumns(rows: Row[], widths: number[], wanted: number, room: number): void {
    const min = widths.map(() => 6);
    const max = widths.map(() => 6);
    for (const row of rows) {
      for (const cell of row.cells) {
        if (cell.span > 1) continue;
        const got = naturalWidth(cell.blocks);
        min[cell.col] = Math.max(min[cell.col], got.min + cell.pad[0] + cell.pad[2]);
        max[cell.col] = Math.max(max[cell.col], got.max + cell.pad[0] + cell.pad[2]);
      }
    }
    const sum = (list: number[]) => list.reduce((a, b) => a + b, 0);
    const target = wanted || Math.min(room, sum(max));
    const spare = target - sum(min);
    const flex = sum(max) - sum(min);
    for (let c = 0; c < widths.length; c++) {
      widths[c] = spare <= 0 ? (min[c] * target) / sum(min) : sum(max) <= target ? (max[c] * target) / sum(max) : min[c] + (flex > 0 ? (spare * (max[c] - min[c])) / flex : spare / widths.length);
    }
  }
}
