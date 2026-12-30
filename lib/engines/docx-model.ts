import { parseOoxmlOnOff } from './docx-draft-utils';

/** Reads formatting (styles, numbering, theme) out of a Word package. No PDF code here. */

export const TWIPS_PER_PT = 20;

export function byLocalName(root: Document | Element, localName: string): Element[] {
  return Array.from(root.getElementsByTagName('*')).filter((el) => el.localName === localName);
}

export function kids(el: Element | undefined, localName?: string): Element[] {
  if (!el) return [];
  const all = Array.from(el.children);
  return localName ? all.filter((k) => k.localName === localName) : all;
}

export function kid(el: Element | undefined, localName: string): Element | undefined {
  return kids(el, localName)[0];
}

export function attr(el: Element | undefined, name: string): string {
  if (!el) return '';
  for (const a of Array.from(el.attributes)) {
    if (a.localName === name || a.name === name) return a.value;
  }
  return '';
}

function num(raw: string): number | undefined {
  if (!raw.trim()) return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

/** A length in twips. Files in Word's "strict" format write units instead, such as 28.35pt. */
export function measure(raw: string): number | undefined {
  const m = /^\s*(-?[\d.]+)(pt|cm|mm|in|pc|pi)\s*$/.exec(raw);
  if (!m) return num(raw);
  return Number(m[1]) * { pt: 20, cm: 566.93, mm: 56.693, in: 1440, pc: 240, pi: 240 }[m[2]]!;
}

function pt(el: Element | undefined, ...names: string[]): number | undefined {
  for (const n of names) {
    const v = measure(attr(el, n));
    if (v !== undefined) return v / TWIPS_PER_PT;
  }
  return undefined;
}

export function parseXml(xml: string): Document {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length > 0) {
    throw new Error('This Word file is damaged (its contents are not valid XML). Open it in Word, save it again, and retry.');
  }
  return doc;
}

export function hexColor(raw: string): string | undefined {
  const c = raw.replace('#', '').trim();
  return /^[0-9a-fA-F]{6}$/.test(c) ? `#${c}` : undefined;
}

const HIGHLIGHTS: Record<string, string> = {
  yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF', blue: '#0000FF', red: '#FF0000',
  darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000',
  darkYellow: '#808000', darkGray: '#808080', lightGray: '#C0C0C0', black: '#000000', white: '#FFFFFF',
};

export interface RunProps {
  font?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  /** Word keeps separate settings for scripts such as Devanagari and Arabic. */
  complexFont?: string;
  complexSize?: number;
  complexBold?: boolean;
  complexItalic?: boolean;
  asianFont?: string;
  /** Line style, or an empty string for none. */
  underline?: string;
  underlineColor?: string;
  strike?: boolean;
  doubleStrike?: boolean;
  /** A hex colour, or `auto` for black that turns white on a dark background. */
  color?: string;
  /** Extra space after each letter, in points. */
  spacing?: number;
  /** Raised (or lowered) by this many points. */
  position?: number;
  /** Horizontal stretch, 1 is normal. */
  scale?: number;
  border?: BorderSide | null;
  rtl?: boolean;
  background?: string | null;
  caps?: boolean;
  smallCaps?: boolean;
  hidden?: boolean;
  vert?: 'sup' | 'sub' | 'base';
  /** Kern letter pairs from this font size upwards; Word leaves kerning off when a document does not ask for it. */
  kernFrom?: number;
  ligatures?: boolean;
}

export interface BorderSide {
  on: boolean;
  color: string;
  width: number;
  /** Gap between the line and the text, in points. */
  space: number;
  style?: 'double' | 'dotted' | 'dashed' | 'dotDash';
}

export type Borders = Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'insideH' | 'insideV' | 'between', BorderSide>>;

export interface TabStop {
  pos: number;
  kind: 'left' | 'center' | 'right' | 'decimal' | 'clear';
  leader: string;
}

export interface ParaProps {
  align?: 'left' | 'center' | 'right' | 'justify';
  before?: number;
  after?: number;
  /** Spacing follows web page rules: none above the first or below the last paragraph of a box. */
  beforeAuto?: boolean;
  afterAuto?: boolean;
  line?: number;
  lineRule?: 'auto' | 'exact' | 'atLeast';
  left?: number;
  right?: number;
  firstLine?: number;
  pageBreakBefore?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  contextual?: boolean;
  numId?: string;
  ilvl?: number;
  tabs?: TabStop[];
  fill?: string;
  borders?: Borders;
  bidi?: boolean;
  /** Lines keep to the document grid used in East Asian documents. */
  snapToGrid?: boolean;
  outlineLevel?: number;
}

/** Later layers win; properties a layer does not mention are inherited. */
export function merge<T extends object>(...layers: Array<T | undefined>): T {
  const out: Record<string, unknown> = {};
  for (const layer of layers) {
    if (!layer) continue;
    for (const [k, v] of Object.entries(layer)) {
      if (v === undefined) continue;
      if (k === 'tabs' && Array.isArray(out.tabs)) {
        const added = v as TabStop[];
        out.tabs = [...(out.tabs as TabStop[]).filter((t) => !added.some((a) => Math.abs(a.pos - t.pos) < 0.6)), ...added];
      } else if (k === 'borders' && out.borders && v) {
        out.borders = { ...(out.borders as Borders), ...(v as Borders) };
      } else out[k] = v;
    }
  }
  return out as T;
}

export function parseBorder(b: Element): BorderSide {
  const val = attr(b, 'val');
  const style = /double|triple|thinThick|thickThin/i.test(val)
    ? 'double'
    : val === 'dotted'
    ? 'dotted'
    : /dash/i.test(val) && /dot/i.test(val)
    ? 'dotDash'
    : /dash/i.test(val)
    ? 'dashed'
    : undefined;
  return {
    on: Boolean(val && val !== 'none' && val !== 'nil'),
    color: hexColor(attr(b, 'color')) || '#000000',
    width: Math.max(0.25, Math.min(6, (num(attr(b, 'sz')) ?? 4) / 8)),
    space: Math.min(31, num(attr(b, 'space')) ?? 0),
    ...(style ? { style } : {}),
  };
}

export function parseBorders(el: Element | undefined): Borders | undefined {
  if (!el) return undefined;
  const out: Borders = {};
  for (const b of kids(el)) {
    const name = b.localName === 'start' ? 'left' : b.localName === 'end' ? 'right' : b.localName;
    if (/^(top|bottom|left|right|insideH|insideV|between)$/.test(name)) out[name as keyof Borders] = parseBorder(b);
  }
  return out;
}

/** Background colour. Patterns such as 25 percent grey become the colour they look like from a distance. */
export function parseFill(shd: Element | undefined): string | undefined {
  if (!shd) return undefined;
  const back = hexColor(attr(shd, 'fill'));
  const val = attr(shd, 'val');
  const share = val === 'solid' ? 1 : /^pct\d+$/.test(val) ? Number(val.slice(3)) / 100 : /Stripe|Cross/.test(val) ? (/^thin/.test(val) ? 0.25 : 0.5) : 0;
  if (share === 0) return back;
  const front = hexColor(attr(shd, 'color')) || '#000000';
  return mixColors(front, back || '#FFFFFF', share);
}

export function mixColors(a: string, b: string, share: number): string {
  const at = (c: string, i: number) => parseInt(c.slice(1 + i * 2, 3 + i * 2), 16);
  return `#${[0, 1, 2].map((i) => Math.round(at(a, i) * share + at(b, i) * (1 - share)).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
}

export function isDark(color: string): boolean {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(color.slice(i, i + 2), 16));
  return (r * 77 + g * 151 + b * 28) / 256 <= 64;
}

export class DocxModel {
  readonly defaultRun: RunProps;
  readonly defaultPara: ParaProps;
  readonly defaultTab: number;
  readonly wordCompat: number;
  readonly evenAndOdd: boolean;
  /** Between paragraphs, use the larger of the two spacings instead of adding them, as Word does unless told otherwise. */
  readonly collapseSpacing: boolean;
  /** Expand the spaces of a justified line that ends with a manual line break. */
  readonly stretchBrokenLines: boolean;
  /** Theme colours by name, such as accent1. */
  readonly palette: Record<string, string> = {};
  readonly themeRoot?: Document;
  private theme: Record<'major' | 'minor', { latin?: string; ea?: string; cs?: string }> = { major: {}, minor: {} };
  private styleEls = new Map<string, Element>();
  private chains = new Map<string, Element[]>();
  private defaultParaStyle = '';
  private abstracts = new Map<string, Element>();
  private nums = new Map<string, { abs: string; overrides: Map<number, Element> }>();
  private counters = new Map<string, number[]>();
  private startedNums = new Set<string>();

  constructor(src: { styles: string | null; numbering: string | null; theme: string | null; settings: string | null }) {
    if (src.theme) {
      const t = parseXml(src.theme);
      this.themeRoot = t;
      const faces = (n: string) => {
        const el = byLocalName(t, n)[0];
        const face = (k: string) => attr(kid(el, k), 'typeface') || undefined;
        return { latin: face('latin'), ea: face('ea'), cs: face('cs') };
      };
      this.theme = { major: faces('majorFont'), minor: faces('minorFont') };
      for (const c of kids(byLocalName(t, 'clrScheme')[0])) {
        const v = kids(c)[0];
        const hex = hexColor(attr(v, v?.localName === 'sysClr' ? 'lastClr' : 'val'));
        if (hex) this.palette[c.localName] = hex;
      }
    }

    let docRun: RunProps = {};
    let docPara: ParaProps = {};
    if (src.styles) {
      const doc = parseXml(src.styles);
      const defaults = byLocalName(doc, 'docDefaults')[0];
      docRun = this.runProps(kid(kid(defaults, 'rPrDefault'), 'rPr'));
      docPara = this.paraProps(kid(kid(defaults, 'pPrDefault'), 'pPr'));
      for (const st of kids(doc.documentElement, 'style')) {
        const id = attr(st, 'styleId');
        if (!id) continue;
        this.styleEls.set(id, st);
        if (attr(st, 'type') === 'paragraph' && parseOoxmlOnOff(Boolean(attr(st, 'default')), attr(st, 'default'))) {
          this.defaultParaStyle = id;
        }
      }
    }
    // Word's own fallbacks when a document does not define defaults
    this.defaultRun = merge<RunProps>({ size: 10, complexSize: 10, color: 'auto' }, docRun);
    this.defaultPara = merge<ParaProps>({ before: 0, after: 0, left: 0, right: 0, firstLine: 0 }, docPara);

    let tab = 36;
    let compat = 12;
    let evenOdd = false;
    let additive = false;
    let stretch = true;
    if (src.settings) {
      const s = parseXml(src.settings).documentElement;
      tab = pt(kid(s, 'defaultTabStop'), 'val') || 36;
      const mode = byLocalName(s, 'compatSetting').find((c) => attr(c, 'name') === 'compatibilityMode');
      compat = Number(attr(mode, 'val')) || 12;
      const add = byLocalName(s, 'doNotUseHTMLParagraphAutoSpacing')[0];
      additive = Boolean(parseOoxmlOnOff(Boolean(add), attr(add, 'val')));
      const eo = kid(s, 'evenAndOddHeaders');
      evenOdd = Boolean(parseOoxmlOnOff(Boolean(eo), attr(eo, 'val')));
      const plain = byLocalName(s, 'doNotExpandShiftReturn')[0];
      stretch = !parseOoxmlOnOff(Boolean(plain), attr(plain, 'val'));
    }
    this.defaultTab = tab;
    this.wordCompat = compat;
    this.evenAndOdd = evenOdd;
    this.collapseSpacing = !additive;
    this.stretchBrokenLines = stretch;

    if (src.numbering) {
      const root = parseXml(src.numbering).documentElement;
      for (const a of kids(root, 'abstractNum')) this.abstracts.set(attr(a, 'abstractNumId'), a);
      for (const n of kids(root, 'num')) {
        const overrides = new Map<number, Element>();
        for (const o of kids(n, 'lvlOverride')) overrides.set(Number(attr(o, 'ilvl')) || 0, o);
        this.nums.set(attr(n, 'numId'), { abs: attr(kid(n, 'abstractNumId'), 'val'), overrides });
      }
    }
  }

  /** Word does not use the highlighter colour of a style, only the one set on the text itself. */
  runProps(rPr: Element | undefined, inStyle = false): RunProps {
    if (!rPr) return {};
    const flag = (tag: string) => {
      const el = kid(rPr, tag);
      return parseOoxmlOnOff(Boolean(el), attr(el, 'val'));
    };
    const u = kid(rPr, 'u');
    const uVal = attr(u, 'val');
    const out: RunProps = {
      bold: flag('b'),
      italic: flag('i'),
      complexBold: flag('bCs'),
      complexItalic: flag('iCs'),
      underline: !u ? undefined : uVal === 'none' ? '' : uVal || undefined,
      underlineColor: hexColor(attr(u, 'color')),
      strike: flag('strike'),
      doubleStrike: flag('dstrike'),
      caps: flag('caps'),
      smallCaps: flag('smallCaps'),
      hidden: flag('vanish'),
      rtl: flag('rtl'),
      spacing: pt(kid(rPr, 'spacing'), 'val'),
      position: kid(rPr, 'position') ? (num(attr(kid(rPr, 'position'), 'val')) ?? 0) / 2 : undefined,
    };
    const stretch = num(attr(kid(rPr, 'w'), 'val').replace('%', ''));
    if (stretch) out.scale = Math.max(0.05, Math.min(6, stretch / 100));
    const bdr = kid(rPr, 'bdr');
    if (bdr) out.border = parseBorder(bdr).on ? parseBorder(bdr) : null;
    const fonts = kid(rPr, 'rFonts');
    if (fonts) {
      const pick = (face: 'latin' | 'ea' | 'cs', themeAttrs: string[], names: string[]) => {
        const themed = themeAttrs.map((n) => attr(fonts, n)).find(Boolean);
        return (themed && this.theme[/^major/.test(themed) ? 'major' : 'minor'][face]) || names.map((n) => attr(fonts, n)).find(Boolean) || undefined;
      };
      out.font = pick('latin', ['asciiTheme', 'hAnsiTheme'], ['ascii', 'hAnsi']);
      out.complexFont = pick('cs', ['cstheme'], ['cs']);
      out.asianFont = pick('ea', ['eastAsiaTheme'], ['eastAsia']);
    }
    const half = (raw: string) => (/[a-z]$/.test(raw) ? (measure(raw) || 0) / 10 : num(raw));
    const sz = half(attr(kid(rPr, 'sz'), 'val'));
    if (sz && sz > 0) out.size = Math.max(1, Math.min(1000, sz / 2));
    const szCs = half(attr(kid(rPr, 'szCs'), 'val'));
    if (szCs && szCs > 0) out.complexSize = Math.max(1, Math.min(1000, szCs / 2));
    const kern = num(attr(kid(rPr, 'kern'), 'val'));
    if (kern !== undefined) out.kernFrom = kern > 0 ? kern / 2 : Infinity;
    const liga = attr(kid(rPr, 'ligatures'), 'val');
    if (liga) out.ligatures = /standard|all/i.test(liga);
    const color = attr(kid(rPr, 'color'), 'val');
    if (color) out.color = hexColor(color) || 'auto';
    const hl = kid(rPr, 'highlight');
    const shd = kid(rPr, 'shd');
    if (hl && !inStyle) out.background = HIGHLIGHTS[attr(hl, 'val')] || null;
    else if (shd) out.background = parseFill(shd) || null;
    const va = attr(kid(rPr, 'vertAlign'), 'val');
    if (va) out.vert = va === 'superscript' ? 'sup' : va === 'subscript' ? 'sub' : 'base';
    return out;
  }

  paraProps(pPr: Element | undefined): ParaProps {
    if (!pPr) return {};
    const flag = (tag: string) => {
      const el = kid(pPr, tag);
      return parseOoxmlOnOff(Boolean(el), attr(el, 'val'));
    };
    const jc = attr(kid(pPr, 'jc'), 'val');
    const sp = kid(pPr, 'spacing');
    const ind = kid(pPr, 'ind');
    const hanging = pt(ind, 'hanging');
    const numPr = kid(pPr, 'numPr');
    const isAuto = (side: 'before' | 'after') => /^(1|true|on)$/.test(attr(sp, `${side}Autospacing`));
    const auto = (side: 'before' | 'after') => (isAuto(side) ? 14 : pt(sp, side));
    const rule = attr(sp, 'lineRule');
    const tabsEl = kid(pPr, 'tabs');
    const out: ParaProps = {
      align: !jc
        ? undefined
        : jc === 'center'
        ? 'center'
        : jc === 'right' || jc === 'end'
        ? 'right'
        : /^(both|distribute|thaiDistribute|.*Kashida)$/.test(jc)
        ? 'justify'
        : 'left',
      before: sp ? auto('before') : undefined,
      after: sp ? auto('after') : undefined,
      beforeAuto: attr(sp, 'beforeAutospacing') ? isAuto('before') : undefined,
      afterAuto: attr(sp, 'afterAutospacing') ? isAuto('after') : undefined,
      line: measure(attr(sp, 'line')),
      lineRule: rule === 'exact' ? 'exact' : rule === 'atLeast' ? 'atLeast' : attr(sp, 'line') ? 'auto' : undefined,
      left: pt(ind, 'left', 'start'),
      right: pt(ind, 'right', 'end'),
      firstLine: hanging !== undefined ? -hanging : pt(ind, 'firstLine'),
      pageBreakBefore: flag('pageBreakBefore'),
      keepNext: flag('keepNext'),
      keepLines: flag('keepLines'),
      widowControl: flag('widowControl'),
      contextual: flag('contextualSpacing'),
      bidi: flag('bidi'),
      snapToGrid: flag('snapToGrid'),
      outlineLevel: num(attr(kid(pPr, 'outlineLvl'), 'val')),
      fill: kid(pPr, 'shd') ? parseFill(kid(pPr, 'shd')) || '' : undefined,
      borders: parseBorders(kid(pPr, 'pBdr')),
    };
    if (numPr) {
      out.numId = attr(kid(numPr, 'numId'), 'val') || undefined;
      const lvl = attr(kid(numPr, 'ilvl'), 'val');
      out.ilvl = lvl ? Number(lvl) || 0 : undefined;
    }
    if (tabsEl) {
      out.tabs = kids(tabsEl, 'tab').filter((t) => attr(t, 'val') !== 'bar').map((t) => {
        const v = attr(t, 'val');
        const leader = attr(t, 'leader');
        return {
          pos: pt(t, 'pos') || 0,
          kind: v === 'clear' ? 'clear' : v === 'right' || v === 'end' ? 'right' : v === 'decimal' ? 'decimal' : v === 'center' ? 'center' : 'left',
          leader: leader === 'underscore' || leader === 'heavy' ? '_' : leader === 'hyphen' ? '-' : leader === 'middleDot' ? '\u00B7' : leader && leader !== 'none' ? '.' : '',
        } as TabStop;
      });
    }
    return out;
  }

  /** The style element followed back through basedOn, oldest ancestor first. */
  chain(styleId: string): Element[] {
    const cached = this.chains.get(styleId);
    if (cached) return cached;
    const out: Element[] = [];
    const seen = new Set<string>();
    let id = styleId;
    while (id && !seen.has(id)) {
      seen.add(id);
      const el = this.styleEls.get(id);
      if (!el) break;
      out.unshift(el);
      id = attr(kid(el, 'basedOn'), 'val');
    }
    this.chains.set(styleId, out);
    return out;
  }

  paraStyleId(p: Element): string {
    const id = attr(kid(kid(p, 'pPr'), 'pStyle'), 'val');
    return id && this.styleEls.has(id) ? id : this.defaultParaStyle;
  }

  styleRun(styleId: string): RunProps {
    return merge<RunProps>(...this.chain(styleId).map((s) => this.runProps(kid(s, 'rPr'), true)));
  }

  stylePara(styleId: string): ParaProps {
    return merge<ParaProps>(...this.chain(styleId).map((s) => this.paraProps(kid(s, 'pPr'))));
  }

  private level(numId: string, ilvl: number): { lvl: Element; absId: string; startOverride?: number } | null {
    const n = this.nums.get(numId);
    if (!n) return null;
    let absId = n.abs;
    let abs = this.abstracts.get(absId);
    const link = attr(kid(abs, 'numStyleLink'), 'val');
    if (link) {
      for (const [id, a] of this.abstracts) {
        if (attr(kid(a, 'styleLink'), 'val') === link) {
          absId = id;
          abs = a;
        }
      }
    }
    const over = n.overrides.get(ilvl);
    const lvl =
      kid(over, 'lvl') || kids(abs, 'lvl').find((l) => (Number(attr(l, 'ilvl')) || 0) === ilvl);
    if (!lvl) return null;
    return { lvl, absId, startOverride: num(attr(kid(over, 'startOverride'), 'val')) };
  }

  /** Advance the list counter and return the marker for this paragraph. */
  nextMarker(numId: string, ilvl: number): { text: string; run: RunProps; suffix: string; align: string } | null {
    const found = this.level(numId, ilvl);
    if (!found) return null;
    const { lvl, absId } = found;
    const startOf = (l: number) => {
      const f = this.level(numId, l);
      return f ? f.startOverride ?? num(attr(kid(f.lvl, 'start'), 'val')) ?? 1 : 1;
    };
    const counts = this.counters.get(absId) || [];
    this.counters.set(absId, counts);
    const key = `${numId}:${ilvl}`;
    if (!this.startedNums.has(key)) {
      this.startedNums.add(key);
      if (found.startOverride !== undefined) counts.length = Math.min(counts.length, ilvl);
    }
    for (let l = 0; l < ilvl; l++) if (counts[l] === undefined) counts[l] = startOf(l);
    counts[ilvl] = counts[ilvl] === undefined ? startOf(ilvl) : counts[ilvl] + 1;
    counts.length = ilvl + 1;

    const fmt = attr(kid(lvl, 'numFmt'), 'val') || 'decimal';
    const template = attr(kid(lvl, 'lvlText'), 'val');
    const run = this.runProps(kid(lvl, 'rPr'));
    let text = '';
    if (fmt === 'bullet') {
      text = bulletChar(template, run.font);
      run.font = 'Arial';
    } else if (fmt !== 'none') {
      const lgl = kid(lvl, 'isLgl');
      const legal = Boolean(parseOoxmlOnOff(Boolean(lgl), attr(lgl, 'val')));
      text = template.replace(/%(\d)/g, (_, d: string) => {
        const l = Number(d) - 1;
        const f = l === ilvl ? fmt : attr(kid(this.level(numId, l)?.lvl, 'numFmt'), 'val') || 'decimal';
        return formatNumber(counts[l] ?? 1, legal && f !== 'none' ? 'decimal' : f);
      });
    }
    return { text, run, suffix: attr(kid(lvl, 'suff'), 'val') || 'tab', align: attr(kid(lvl, 'lvlJc'), 'val') };
  }

  levelPara(numId: string, ilvl: number): ParaProps {
    return this.paraProps(kid(this.level(numId, ilvl)?.lvl, 'pPr'));
  }
}

export function formatNumber(n: number, fmt: string): string {
  if (fmt === 'lowerLetter' || fmt === 'upperLetter') {
    if (n < 1) return '';
    const s = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
    return fmt === 'upperLetter' ? s.toUpperCase() : s;
  }
  if (fmt === 'lowerRoman' || fmt === 'upperRoman') {
    const vals = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
    const syms = ['M', 'CM', 'D', 'CD', 'C', 'XC', 'L', 'XL', 'X', 'IX', 'V', 'IV', 'I'];
    let left = Math.min(3999, Math.max(0, n));
    let out = '';
    vals.forEach((v, i) => {
      while (left >= v) {
        out += syms[i];
        left -= v;
      }
    });
    return fmt === 'lowerRoman' ? out.toLowerCase() : out;
  }
  if (fmt === 'decimalZero') return n < 10 ? `0${n}` : String(n);
  if (fmt === 'ordinal') {
    const t = n % 100;
    const suffix = t >= 11 && t <= 13 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] || 'th';
    return `${n}${suffix}`;
  }
  if (fmt === 'none') return '';
  if (fmt === 'cardinalText' || fmt === 'ordinalText') {
    const words = numberWords(n, fmt === 'ordinalText');
    return words.charAt(0).toUpperCase() + words.slice(1);
  }
  if (fmt === 'numberInDash') return `- ${n} -`;
  if (/^decimalEnclosedCircle/.test(fmt) && n >= 1 && n <= 20) return String.fromCharCode(0x2460 + n - 1);
  if (fmt === 'decimalEnclosedParen') return `(${n})`;
  if (fmt === 'decimalEnclosedFullstop') return `${n}.`;
  if (fmt === 'decimalFullWidth' || fmt === 'decimalFullWidth2') return String(n).replace(/\d/g, (d) => String.fromCharCode(0xff10 + Number(d)));
  if (fmt === 'chicago') return ['*', '\u2020', '\u2021', '\u00A7'][(n - 1) % 4].repeat(Math.floor((n - 1) / 4) + 1);
  if (/^(chineseCounting|chineseCountingThousand|taiwaneseCounting|taiwaneseCountingThousand|japaneseCounting|ideographDigital|koreanCounting|koreanDigital2)$/.test(fmt) && n > 0 && n < 100) {
    const d = '\u3007\u4E00\u4E8C\u4E09\u56DB\u4E94\u516D\u4E03\u516B\u4E5D';
    if (fmt === 'ideographDigital' || fmt === 'koreanDigital2') return String(n).replace(/\d/g, (c) => d[Number(c)]);
    const tens = Math.floor(n / 10);
    return `${tens > 1 ? d[tens] : ''}${tens > 0 ? '\u5341' : ''}${n % 10 ? d[n % 10] : ''}`;
  }
  if (fmt === 'ideographTraditional') return '\u7532\u4E59\u4E19\u4E01\u620A\u5DF1\u5E9A\u8F9B\u58EC\u7678'[n - 1] || String(n);
  if (fmt === 'ideographZodiac') return '\u5B50\u4E11\u5BC5\u536F\u8FB0\u5DF3\u5348\u672A\u7533\u9149\u620C\u4EA5'[n - 1] || String(n);
  if (/^aiueo/.test(fmt)) return '\u30A2\u30A4\u30A6\u30A8\u30AA\u30AB\u30AD\u30AF\u30B1\u30B3\u30B5\u30B7\u30B9\u30BB\u30BD\u30BF\u30C1\u30C4\u30C6\u30C8'[(n - 1) % 20] || String(n);
  if (/^iroha/.test(fmt)) return '\u30A4\u30ED\u30CF\u30CB\u30DB\u30D8\u30C8\u30C1\u30EA\u30CC\u30EB\u30F2\u30EF\u30AB\u30E8\u30BF\u30EC\u30BD\u30C4\u30CD'[(n - 1) % 20] || String(n);
  if (fmt === 'russianLower' || fmt === 'russianUpper') {
    const c = '\u0430\u0431\u0432\u0433\u0434\u0435\u0436\u0437\u0438\u043A\u043B\u043C\u043D\u043E\u043F\u0440\u0441\u0442\u0443\u0444\u0445\u0446\u0447\u0448\u0449\u044B\u044D\u044E\u044F'[(n - 1) % 29].repeat(Math.floor((n - 1) / 29) + 1);
    return fmt === 'russianUpper' ? c.toUpperCase() : c;
  }
  if (fmt === 'arabicAlpha' || fmt === 'arabicAbjad') return '\u0623\u0628\u062A\u062B\u062C\u062D\u062E\u062F\u0630\u0631\u0632\u0633\u0634\u0635\u0636\u0637\u0638\u0639\u063A\u0641\u0642\u0643\u0644\u0645\u0646\u0647\u0648\u064A'[(n - 1) % 28] || String(n);
  if (fmt === 'hebrew1' || fmt === 'hebrew2') return '\u05D0\u05D1\u05D2\u05D3\u05D4\u05D5\u05D6\u05D7\u05D8\u05D9\u05DB\u05DC\u05DE\u05E0\u05E1\u05E2\u05E4\u05E6\u05E7\u05E8\u05E9\u05EA'[(n - 1) % 22] || String(n);
  if (fmt === 'hindiVowels' || fmt === 'hindiConsonants') return '\u0915\u0916\u0917\u0918\u0919\u091A\u091B\u091C\u091D\u091E\u091F\u0920\u0921\u0922\u0923\u0924\u0925\u0926\u0927\u0928\u092A\u092B\u092C\u092D\u092E\u092F\u0930\u0932\u0935\u0936\u0937\u0938\u0939'[(n - 1) % 33] || String(n);
  if (fmt === 'hindiNumbers') return String(n).replace(/\d/g, (d) => String.fromCharCode(0x966 + Number(d)));
  return String(n);
}

function numberWords(n: number, ordinal: boolean): string {
  const ones = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
  const tens = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
  const say = (v: number): string => {
    if (v < 20) return ones[v];
    if (v < 100) return tens[Math.floor(v / 10)] + (v % 10 ? `-${ones[v % 10]}` : '');
    if (v < 1000) return `${ones[Math.floor(v / 100)]} hundred${v % 100 ? ` ${say(v % 100)}` : ''}`;
    return `${say(Math.floor(v / 1000))} thousand${v % 1000 ? ` ${say(v % 1000)}` : ''}`;
  };
  const words = say(Math.max(0, Math.min(999_999, n)));
  if (!ordinal) return words;
  const irregular: Record<string, string> = { one: 'first', two: 'second', three: 'third', five: 'fifth', eight: 'eighth', nine: 'ninth', twelve: 'twelfth' };
  return words.replace(/[a-z]+$/, (w) => irregular[w] || (w.endsWith('y') ? `${w.slice(0, -1)}ieth` : `${w}th`));
}

/** Symbol and Wingdings store pictures at private character codes; translate them to Unicode. Codes start at 0x21. */
const WINGDINGS =
  '\u270F\u2702\u2701\u{1F453}\u{1F56D}\u{1F56E}\u{1F56F}\u260E\u2706\u2709\u{1F583}\u{1F4EA}\u{1F4EB}\u{1F4EC}\u{1F4ED}\u{1F4C1}\u{1F4C2}\u{1F4C4}\u{1F5CF}\u{1F5D0}\u{1F5C4}\u231B\u{1F5AE}\u{1F5B0}\u{1F5B2}\u{1F5B3}\u{1F5B4}\u{1F5AB}\u{1F5AC}\u2707\u270D' +
  '\u{1F58E}\u270C\u{1F44C}\u{1F44D}\u{1F44E}\u261C\u261E\u261D\u261F\u{1F590}\u263A\u{1F610}\u2639\u{1F4A3}\u2620\u{1F3F3}\u{1F3F1}\u2708\u263C\u{1F4A7}\u2744\u{1F546}\u271E\u{1F548}\u2720\u2721\u262A\u262F\u0950\u2638\u2648' +
  '\u2649\u264A\u264B\u264C\u264D\u264E\u264F\u2650\u2651\u2652\u2653&&\u25CF\u274D\u25A0\u25A1\u25A1\u2751\u2752\u2B27\u29EB\u25C6\u2756\u2B25\u2327\u2353\u2318\u2740\u273F\u275D\u275E\u25AF' +
  '\u24EA\u2460\u2461\u2462\u2463\u2464\u2465\u2466\u2467\u2468\u2469\u24FF\u2776\u2777\u2778\u2779\u277A\u277B\u277C\u277D\u277E\u277F\u{1F662}\u{1F660}\u{1F661}\u{1F663}\u{1F65E}\u{1F65C}\u{1F65D}\u{1F65F}\u00B7\u2022' +
  '\u25AA\u25CB\u25CB\u25CB\u25C9\u25CE\u274D\u25AA\u25FB\u{1F7C2}\u2726\u2605\u2736\u2734\u2739\u2735\u2BD0\u2316\u27E1\u2311\u2BD1\u272A\u2730\u{1F550}\u{1F551}\u{1F552}\u{1F553}\u{1F554}\u{1F555}\u{1F556}\u{1F557}' +
  '\u{1F558}\u{1F559}\u{1F55A}\u{1F55B}\u2BB0\u2BB1\u2BB2\u2BB3\u2BB4\u2BB5\u2BB6\u2BB7\u{1F66A}\u{1F66B}\u{1F655}\u{1F654}\u{1F657}\u{1F656}\u{1F650}\u{1F651}\u{1F652}\u{1F653}\u232B\u2326\u2B98\u27A2\u2B99\u2B9B\u2B88\u2B8A\u2B89' +
  '\u2B8B\u{1F868}\u2192\u2191\u2193\u2196\u2197\u2199\u2198\u2B05\u2794\u2B06\u2B07\u2B09\u2B08\u2B0B\u2B0A\u21E6\u21E8\u21E7\u21E9\u2B04\u21F3\u2B00\u2B01\u2B03\u2B02\u25AD\u25AB\u2717\u2713\u2612\u2611';
const WINGDINGS_CHARS = Array.from(WINGDINGS);
/** Signs that few fonts have, shown as their closest common relatives. */
const PLAIN_SIGNS: Record<string, string> = {
  '\u2B27': '\u25C6', '\u29EB': '\u25C6', '\u2B25': '\u25C6', '\u{1F868}': '\u2190', '\u2B05': '\u21E6', '\u2B06': '\u21E7', '\u2B07': '\u21E9', '\u2B04': '\u21D4', '\u25FB': '\u25A1',
  '\u2BD0': '\u2316', '\u2BD1': '\u2316', '\u{1F7C2}': '\u25B4', '\u2B98': '\u25C4', '\u2B99': '\u25B2', '\u2B9B': '\u25BC',
};
const SYMBOL_HIGH: Record<number, string> = {
  0xa1: '\u03D2', 0xa2: '\u2032', 0xa3: '\u2264', 0xa4: '\u2044', 0xa5: '\u221E', 0xa6: '\u0192', 0xa7: '\u2663', 0xa8: '\u2666', 0xa9: '\u2665', 0xaa: '\u2660', 0xab: '\u2194', 0xac: '\u2190',
  0xad: '\u2191', 0xae: '\u2192', 0xaf: '\u2193', 0xb0: '\u00B0', 0xb1: '\u00B1', 0xb2: '\u2033', 0xb3: '\u2265', 0xb4: '\u00D7', 0xb5: '\u221D', 0xb6: '\u2202', 0xb7: '\u2022', 0xb8: '\u00F7',
  0xb9: '\u2260', 0xba: '\u2261', 0xbb: '\u2248', 0xbc: '\u2026', 0xbd: '|', 0xbe: '\u2014', 0xbf: '\u21B5', 0xc0: '\u2135', 0xc1: '\u2111', 0xc2: '\u211C', 0xc3: '\u2118', 0xc4: '\u2297',
  0xc5: '\u2295', 0xc6: '\u2205', 0xc7: '\u2229', 0xc8: '\u222A', 0xc9: '\u2283', 0xca: '\u2287', 0xcb: '\u2284', 0xcc: '\u2282', 0xcd: '\u2286', 0xce: '\u2208', 0xcf: '\u2209', 0xd0: '\u2220',
  0xd1: '\u2207', 0xd2: '\u00AE', 0xd3: '\u00A9', 0xd4: '\u2122', 0xd5: '\u220F', 0xd6: '\u221A', 0xd7: '\u22C5', 0xd8: '\u00AC', 0xd9: '\u2227', 0xda: '\u2228', 0xdb: '\u21D4', 0xdc: '\u21D0',
  0xdd: '\u21D1', 0xde: '\u21D2', 0xdf: '\u21D3', 0xe0: '\u25CA', 0xe1: '\u2329', 0xe5: '\u2211', 0xf1: '\u232A', 0xf2: '\u222B', 0x22: '\u2200', 0x24: '\u2203', 0x27: '\u220B', 0x2a: '\u2217',
  0x2d: '\u2212', 0x40: '\u2245', 0x5c: '\u2234', 0x5e: '\u22A5', 0x7e: '\u223C',
};
const WINGDINGS2: Record<number, string> = { 0x50: '\u2713', 0x4f: '\u2717', 0x51: '\u2612', 0x52: '\u2611', 0x53: '\u2612', 0x54: '\u2612', 0xa3: '\u25A1', 0x97: '\u25CF', 0x98: '\u2022', 0xa1: '\u25AA', 0xae: '\u25C6' };
const WINGDINGS3: Record<number, string> = {
  0x67: '\u2190', 0x68: '\u2192', 0x69: '\u2191', 0x6a: '\u2193', 0x70: '\u25B2', 0x71: '\u25BC', 0x72: '\u25B3', 0x73: '\u25BD', 0x74: '\u25C4', 0x75: '\u25BA', 0x76: '\u25C1', 0x77: '\u25B7', 0x7d: '\u25B6', 0x84: '\u25C0', 0x22: '\u2192', 0x21: '\u2190',
};
const WEBDINGS: Record<number, string> = { 0x33: '\u25C4', 0x34: '\u25BA', 0x35: '\u25B2', 0x36: '\u25BC', 0x3c: '\u25A0', 0x3d: '\u25CF', 0x61: '\u2713', 0x63: '\u25A1', 0x67: '\u25A0', 0x6e: '\u25CF', 0x72: '\u2717', 0x59: '\u2665', 0xc8: '\u260E', 0x9b: '\u2709' };

export function symbolChar(code: number, font: string | undefined): string {
  const low = code >= 0xf000 && code <= 0xf0ff ? code - 0xf000 : code;
  const name = (font || '').toLowerCase();
  if (low > 0xff) return String.fromCodePoint(code);
  if (name === 'symbol') {
    const greek = '\u0391\u0392\u03A7\u0394\u0395\u03A6\u0393\u0397\u0399\u03D1\u039A\u039B\u039C\u039D\u039F\u03A0\u0398\u03A1\u03A3\u03A4\u03A5\u03C2\u03A9\u039E\u03A8\u0396';
    const small = '\u03B1\u03B2\u03C7\u03B4\u03B5\u03C6\u03B3\u03B7\u03B9\u03D5\u03BA\u03BB\u03BC\u03BD\u03BF\u03C0\u03B8\u03C1\u03C3\u03C4\u03C5\u03D6\u03C9\u03BE\u03C8\u03B6';
    if (low >= 0x41 && low <= 0x5a) return greek[low - 0x41];
    if (low >= 0x61 && low <= 0x7a) return small[low - 0x61];
    return SYMBOL_HIGH[low] || String.fromCharCode(low);
  }
  const plain = (c: string | undefined) => (c ? PLAIN_SIGNS[c] || c : '\u2022');
  if (/wingdings 2/.test(name)) return plain(WINGDINGS2[low]);
  if (/wingdings 3/.test(name)) return plain(WINGDINGS3[low]);
  if (/webdings/.test(name)) return plain(WEBDINGS[low]);
  if (/wingdings/.test(name)) return low <= 0x20 ? ' ' : plain(WINGDINGS_CHARS[low - 0x21]);
  // A private code without its font: most often the round bullet or a tick
  if (code >= 0xf000) return low === 0xb7 ? '\u2022' : low >= 0x20 && low < 0x7f ? String.fromCharCode(low) : plain(WINGDINGS_CHARS[low - 0x21]);
  return String.fromCodePoint(code);
}

function bulletChar(template: string, font: string | undefined): string {
  if (!template) return '';
  if (/courier/i.test(font || '') && template === 'o') return '\u25CB';
  return Array.from(template)
    .map((c) => {
      const cp = c.codePointAt(0)!;
      return (cp >= 0xf000 && cp <= 0xf0ff) || /wingdings|webdings|^symbol$/i.test(font || '') ? symbolChar(cp, font) : c;
    })
    .join('');
}

export interface TableStyleLayer {
  run: RunProps;
  para: ParaProps;
  fill?: string;
  borders?: Borders;
}

export class TableStyle {
  readonly whole: TableStyleLayer;
  readonly cellMargins: Partial<Record<'top' | 'bottom' | 'left' | 'right', number>>;
  private parts = new Map<string, TableStyleLayer>();
  private chain: Element[];
  private look: Record<'firstRow' | 'lastRow' | 'firstColumn' | 'lastColumn' | 'noHBand' | 'noVBand', boolean>;

  constructor(model: DocxModel, tblPr: Element | undefined) {
    const chain = model.chain(attr(kid(tblPr, 'tblStyle'), 'val'));
    this.chain = chain;
    const layer = (els: Element[]): TableStyleLayer => ({
      run: merge<RunProps>(...els.map((e) => model.runProps(kid(e, 'rPr')))),
      para: merge<ParaProps>(...els.map((e) => model.paraProps(kid(e, 'pPr')))),
      fill: els.map((e) => parseFill(kid(kid(e, 'tcPr'), 'shd'))).filter(Boolean).pop(),
      borders: Object.assign({}, ...els.map((e) => parseBorders(kid(kid(e, 'tblPr'), 'tblBorders'))), ...els.map((e) => parseBorders(kid(kid(e, 'tcPr'), 'tcBorders')))),
    });
    this.whole = layer(chain);
    this.whole.borders = { ...this.whole.borders, ...parseBorders(kid(tblPr, 'tblBorders')) };
    const names = new Set(chain.flatMap((s) => kids(s, 'tblStylePr').map((p) => attr(p, 'type'))));
    for (const n of names) {
      this.parts.set(n, layer(chain.flatMap((s) => kids(s, 'tblStylePr').filter((p) => attr(p, 'type') === n))));
    }
    const margins: Partial<Record<'top' | 'bottom' | 'left' | 'right', number>> = {};
    for (const src of [...chain.map((s) => kid(kid(s, 'tblPr'), 'tblCellMar')), kid(tblPr, 'tblCellMar')]) {
      Object.assign(margins, parseMargins(src));
    }
    this.cellMargins = margins;

    const lookEl = kid(tblPr, 'tblLook');
    const bits = parseInt(attr(lookEl, 'val') || '0', 16) || 0;
    const on = (name: string, bit: number) => {
      const v = attr(lookEl, name);
      return v ? v === '1' || v === 'true' || v === 'on' : Boolean(bits & bit);
    };
    this.look = {
      firstRow: on('firstRow', 0x20),
      lastRow: on('lastRow', 0x40),
      firstColumn: on('firstColumn', 0x80),
      lastColumn: on('lastColumn', 0x100),
      noHBand: on('noHBand', 0x200),
      noVBand: on('noVBand', 0x400),
    };
  }

  /** The style repeats the first row at the top of each page. */
  get repeatsHeader(): boolean {
    return this.look.firstRow && this.chain.some((s) => kids(s, 'tblStylePr').some((p) => attr(p, 'type') === 'firstRow' && Boolean(kid(kid(p, 'trPr'), 'tblHeader'))));
  }

  /** A table property set by the style itself, such as its indent. */
  tableProp(name: string): Element | undefined {
    return this.chain.map((s) => kid(kid(s, 'tblPr'), name)).filter(Boolean).pop();
  }

  /** Conditional layers for a cell, weakest first (banding, columns, then rows). */
  layers(row: number, col: number, span: number, rows: number, cols: number): Array<{ name: string; layer: TableStyleLayer }> {
    const out: Array<{ name: string; layer: TableStyleLayer }> = [];
    const add = (name: string) => {
      const layer = this.parts.get(name);
      if (layer) out.push({ name, layer });
    };
    const isFirstRow = this.look.firstRow && row === 0;
    const isLastRow = this.look.lastRow && row === rows - 1 && rows > 1;
    const isFirstCol = this.look.firstColumn && col === 0;
    const isLastCol = this.look.lastColumn && col + span >= cols;
    const band = (at: number, size: string) => Math.floor(at / Math.max(1, num(attr(this.tableProp(size), 'val')) || 1)) % 2 === 0;
    if (!this.look.noHBand && !isFirstRow && !isLastRow) add(band(row - (this.look.firstRow ? 1 : 0), 'tblStyleRowBandSize') ? 'band1Horz' : 'band2Horz');
    if (!this.look.noVBand && !isFirstCol && !isLastCol) add(band(col - (this.look.firstColumn ? 1 : 0), 'tblStyleColBandSize') ? 'band1Vert' : 'band2Vert');
    if (isLastCol) add('lastCol');
    if (isFirstCol) add('firstCol');
    if (isLastRow) add('lastRow');
    if (isFirstRow) add('firstRow');
    if (isFirstRow && isFirstCol) add('nwCell');
    if (isFirstRow && isLastCol) add('neCell');
    if (isLastRow && isFirstCol) add('swCell');
    if (isLastRow && isLastCol) add('seCell');
    return out;
  }
}

export function parseMargins(el: Element | undefined): Partial<Record<'top' | 'bottom' | 'left' | 'right', number>> {
  const out: Partial<Record<'top' | 'bottom' | 'left' | 'right', number>> = {};
  for (const m of kids(el)) {
    const side = m.localName === 'start' ? 'left' : m.localName === 'end' ? 'right' : m.localName;
    const v = pt(m, 'w');
    if (v !== undefined && /^(top|bottom|left|right)$/.test(side)) out[side as 'top'] = v;
  }
  return out;
}
