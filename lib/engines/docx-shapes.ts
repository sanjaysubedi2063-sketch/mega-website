import { customOutline, presetOutline, type Outline } from './docx-geometry';
import { attr, byLocalName, hexColor, kid, kids, mixColors, type RunProps } from './docx-model';
import type { Art, Block, Gradient, Matrix, Op, TextBox } from './docx-types';

/** Turns Word's drawings (DrawingML shapes, groups and pictures, and the older VML ones) into marks to draw. */

export const EMU_PER_PT = 12700;
const emu = (raw: string) => (Number(raw) || 0) / EMU_PER_PT;

export interface ShapeHost {
  palette: Record<string, string>;
  themeRoot?: Document;
  /** Loads a picture of the package and returns its key, or null when it cannot be shown. */
  image: (relId: string, crop: [number, number, number, number], size: [number, number]) => Promise<string | null>;
  /** Reads the text of a shape. `base` is the text colour the shape asks for. */
  text: (content: Element, base: RunProps, width: number, fill?: string) => Promise<Block[]>;
}

interface Color {
  hex: string;
  alpha: number;
}

interface Look {
  fill?: string | Gradient;
  fillAlpha?: number;
  /** Picture used as a fill, and how far it stays inside the box on each side, as shares of its size. */
  image?: string;
  imageRect?: number[];
  stroke?: string;
  strokeAlpha?: number;
  w: number;
  dash?: number[];
  head?: string;
  tail?: string;
}

const PRESET_COLORS: Record<string, string> = {
  black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#008000', blue: '#0000FF', yellow: '#FFFF00', orange: '#FFA500', gray: '#808080',
  grey: '#808080', silver: '#C0C0C0', maroon: '#800000', olive: '#808000', purple: '#800080', navy: '#000080', teal: '#008080', aqua: '#00FFFF',
  lime: '#00FF00', fuchsia: '#FF00FF', cyan: '#00FFFF', magenta: '#FF00FF', brown: '#A52A2A', pink: '#FFC0CB', gold: '#FFD700', ltGray: '#D3D3D3',
  lightGray: '#D3D3D3', dkGray: '#A9A9A9', darkGray: '#A9A9A9', dkBlue: '#00008B', darkBlue: '#00008B', dkRed: '#8B0000', darkRed: '#8B0000',
  dkGreen: '#006400', darkGreen: '#006400', skyBlue: '#87CEEB', lightBlue: '#ADD8E6', ltBlue: '#ADD8E6', window: '#FFFFFF', windowText: '#000000',
};

function toHsl(hex: string): [number, number, number] {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const [hi, lo] = [Math.max(r, g, b), Math.min(r, g, b)];
  const l = (hi + lo) / 2;
  const d = hi - lo;
  if (d === 0) return [0, 0, l];
  const s = l > 0.5 ? d / (2 - hi - lo) : d / (hi + lo);
  const h = hi === r ? (g - b) / d + (g < b ? 6 : 0) : hi === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}

function fromHsl(h: number, s: number, l: number): string {
  const c = (v: number) => Math.max(0, Math.min(1, v));
  [s, l] = [c(s), c(l)];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const at = (t: number) => {
    t = ((t % 1) + 1) % 1;
    return t < 1 / 6 ? p + (q - p) * 6 * t : t < 0.5 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p;
  };
  return `#${[at(h + 1 / 3), at(h), at(h - 1 / 3)].map((v) => Math.round(v * 255).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
}

/** Colour inside a fill or line element, with Word's lighter and darker adjustments applied. */
export function readColor(parent: Element | undefined, palette: Record<string, string>, placeholder?: Color): Color | undefined {
  const el = kids(parent).find((k) => /Clr$/.test(k.localName));
  if (!el) return undefined;
  let hex: string | undefined;
  let alpha = 1;
  const val = attr(el, 'val');
  if (el.localName === 'srgbClr') hex = hexColor(val);
  else if (el.localName === 'sysClr') hex = hexColor(attr(el, 'lastClr')) || PRESET_COLORS[val];
  else if (el.localName === 'prstClr') hex = PRESET_COLORS[val] || PRESET_COLORS[val.replace(/^dark/, 'dk')] || '#000000';
  else if (el.localName === 'scrgbClr') hex = `#${['r', 'g', 'b'].map((k) => Math.round(255 * Math.pow(Math.max(0, parseFloat(attr(el, k)) / 100000), 1 / 2.2)).toString(16).padStart(2, '0')).join('')}`;
  else if (el.localName === 'hslClr') hex = fromHsl(Number(attr(el, 'hue')) / 21600000, parseFloat(attr(el, 'sat')) / 100000, parseFloat(attr(el, 'lum')) / 100000);
  else if (val === 'phClr') {
    hex = placeholder?.hex;
    alpha = placeholder?.alpha ?? 1;
  } else {
    const name = ({ tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' } as Record<string, string>)[val] || val;
    hex = palette[name] || ({ dk1: '#000000', lt1: '#FFFFFF', dk2: '#1F497D', lt2: '#EEECE1' } as Record<string, string>)[name] || '#4472C4';
  }
  if (!hex) return undefined;
  for (const mod of kids(el)) {
    const v = parseFloat(attr(mod, 'val')) / (attr(mod, 'val').endsWith('%') ? 100 : 100000);
    const [h, s, l] = toHsl(hex);
    switch (mod.localName) {
      case 'alpha': alpha = v; break;
      case 'alphaMod': alpha *= v; break;
      case 'lumMod': hex = fromHsl(h, s, l * v); break;
      case 'lumOff': hex = fromHsl(h, s, l + v); break;
      case 'lum': hex = fromHsl(h, s, v); break;
      case 'satMod': hex = fromHsl(h, s * v, l); break;
      case 'satOff': hex = fromHsl(h, s + v, l); break;
      case 'hueOff': hex = fromHsl(h + parseFloat(attr(mod, 'val')) / 21600000, s, l); break;
      case 'shade': hex = mixColors(hex, '#000000', Math.pow(v, 1 / 1.6)); break;
      case 'tint': hex = mixColors(hex, '#FFFFFF', Math.pow(v, 1.2)); break;
      case 'gray': hex = fromHsl(h, 0, l); break;
      case 'inv': hex = `#${[1, 3, 5].map((i) => (255 - parseInt(hex!.slice(i, i + 2), 16)).toString(16).padStart(2, '0')).join('')}`; break;
    }
  }
  return { hex, alpha: Math.max(0, Math.min(1, alpha)) };
}

export function readFill(props: Element | Element[] | undefined, palette: Record<string, string>, placeholder?: Color): Pick<Look, 'fill' | 'fillAlpha'> | null {
  for (const el of Array.isArray(props) ? props : kids(props)) {
    if (el.localName === 'noFill') return {};
    if (el.localName === 'solidFill') {
      const c = readColor(el, palette, placeholder);
      return c ? { fill: c.hex, fillAlpha: c.alpha } : {};
    }
    if (el.localName === 'gradFill') {
      const stops = kids(kid(el, 'gsLst'), 'gs')
        .map((g) => ({ at: (parseFloat(attr(g, 'pos')) || 0) / 100000, c: readColor(g, palette, placeholder) }))
        .filter((s) => s.c)
        .sort((a, b) => a.at - b.at)
        .map((s) => ({ at: s.at, color: s.c!.hex, alpha: s.c!.alpha }));
      if (stops.length === 0) return {};
      const lin = kid(el, 'lin');
      const radial = Boolean(kid(el, 'path'));
      return { fill: { angle: (Number(attr(lin, 'ang')) || 0) / 60000, radial, stops } };
    }
    if (el.localName === 'pattFill') {
      const [fg, bg] = [readColor(kid(el, 'fgClr'), palette, placeholder), readColor(kid(el, 'bgClr'), palette, placeholder)];
      const pct = /^pct(\d+)$/.exec(attr(el, 'prst'));
      return { fill: mixColors(fg?.hex || '#000000', bg?.hex || '#FFFFFF', pct ? Number(pct[1]) / 100 : 0.35) };
    }
  }
  return null;
}

const DASHES: Record<string, number[]> = {
  dash: [4, 3], dot: [1, 3], dashDot: [4, 3, 1, 3], lgDash: [8, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

export function readLine(ln: Element | undefined, palette: Record<string, string>, placeholder?: Color): Partial<Look> {
  if (!ln) return {};
  const out: Partial<Look> = {};
  // A width of zero still draws the thinnest line
  if (attr(ln, 'w')) out.w = Math.max(0.25, emu(attr(ln, 'w')));
  const fill = readFill(ln, palette, placeholder);
  if (fill) {
    out.stroke = typeof fill.fill === 'string' ? fill.fill : fill.fill?.stops[0]?.color;
    out.strokeAlpha = fill.fillAlpha;
    if (!out.stroke) out.w = 0;
  }
  const dash = DASHES[attr(kid(ln, 'prstDash'), 'val')];
  if (dash) out.dash = dash;
  const own = kids(kid(ln, 'custDash'), 'ds').flatMap((d) => ['d', 'sp'].map((n) => parseFloat(attr(d, n)) / (attr(d, n).endsWith('%') ? 100 : 100000)));
  if (own.length > 0 && own.every((v) => v > 0)) out.dash = own;
  const end = (n: string) => {
    const t = attr(kid(ln, n), 'type');
    return t && t !== 'none' ? t : undefined;
  };
  out.head = end('headEnd');
  out.tail = end('tailEnd');
  return out;
}

const rotate = (deg: number, w: number, h: number, flipH = false, flipV = false): Matrix => {
  const a = (deg * Math.PI) / 180;
  const [c, s] = [Math.cos(a), Math.sin(a)];
  const [fx, fy] = [flipH ? -1 : 1, flipV ? -1 : 1];
  const m: Matrix = [c * fx, s * fx, -s * fy, c * fy, 0, 0];
  m[4] = w / 2 - (m[0] * w) / 2 - (m[2] * h) / 2;
  m[5] = h / 2 - (m[1] * w) / 2 - (m[3] * h) / 2;
  return m;
};

/** Arrow heads for the two ends of a simple line path. */
function arrowHeads(d: string, look: Look): Op[] {
  const nums = Array.from(d.matchAll(/-?\d+(?:\.\d+)?/g)).map((m) => Number(m[0]));
  if (nums.length < 4 || !look.stroke) return [];
  const size = Math.max(3.5, look.w * 3.2);
  const head = (x: number, y: number, fx: number, fy: number, type: string): Op => {
    const a = Math.atan2(y - fy, x - fx);
    const at = (back: number, side: number) => `${(x - Math.cos(a) * back - Math.sin(a) * side).toFixed(2)} ${(y - Math.sin(a) * back + Math.cos(a) * side).toFixed(2)}`;
    if (type === 'arrow') return { t: 'path', d: `M${at(size, size / 2)} L${x} ${y} L${at(size, -size / 2)}`, stroke: look.stroke, w: look.w };
    if (type === 'oval') return { t: 'path', d: `M${x - size / 2} ${y} A${size / 2} ${size / 2} 0 1 1 ${x + size / 2} ${y} A${size / 2} ${size / 2} 0 1 1 ${x - size / 2} ${y} Z`, fill: look.stroke };
    if (type === 'diamond') return { t: 'path', d: `M${at(-size / 2, 0)} L${at(0, size / 2)} L${at(size / 2, 0)} L${at(0, -size / 2)} Z`, fill: look.stroke };
    return { t: 'path', d: `M${x} ${y} L${at(size, size / 2)} L${at(type === 'stealth' ? size * 0.7 : size, 0)} L${at(size, -size / 2)} Z`, fill: look.stroke };
  };
  const n = nums.length;
  return [
    ...(look.head ? [head(nums[0], nums[1], nums[2], nums[3], look.head)] : []),
    ...(look.tail ? [head(nums[n - 2], nums[n - 1], nums[n - 4], nums[n - 3], look.tail)] : []),
  ];
}

function drawOutlines(outlines: Outline[], look: Look, w: number, h: number, flip?: Matrix): Op[] {
  const ops: Op[] = [];
  for (const o of outlines) {
    const line: { stroke?: string; strokeAlpha?: number; w?: number; dash?: number[] } = look.stroke && look.w > 0 ? { stroke: look.stroke, strokeAlpha: look.strokeAlpha, w: look.w, ...(look.dash ? { dash: look.dash.map((v) => v * Math.max(0.75, look.w)) } : {}) } : {};
    const fill: { fill?: Look['fill']; fillAlpha?: number; box?: [number, number] } = look.fill && !o.open && !look.image ? { fill: look.fill, fillAlpha: look.fillAlpha, box: [w, h] } : {};
    if (look.image && !o.open) {
      const [l, t, r, b] = look.imageRect || [0, 0, 0, 0];
      ops.push({ t: 'group', m: [1, 0, 0, 1, 0, 0], clip: o.d, ops: [{ t: 'image', x: l * w, y: t * h, w: w * (1 - l - r), h: h * (1 - t - b), key: look.image, alpha: look.fillAlpha }] });
    }
    if (fill.fill || line.stroke) ops.push({ t: 'path', d: o.d, ...fill, ...line, ...(o.evenOdd ? { evenOdd: true } : {}) });
    if (o.lines && line.stroke) ops.push({ t: 'path', d: o.lines, ...line });
    if (o.open && (look.head || look.tail)) ops.push(...arrowHeads(o.d, look));
  }
  return flip ? [{ t: 'group', m: flip, ops }] : ops;
}

type Chain = NonNullable<TextBox['chain']>['boxes'];

export class ShapeReader {
  /** `chains` collects linked text boxes of the whole document by their id. */
  constructor(private host: ShapeHost, private chains: Map<string, Chain> = new Map()) {}

  private get palette() {
    return this.host.palette;
  }

  /** Fill, line and text colour that a shape takes from the document theme. */
  private themed(style: Element | undefined): { look: Partial<Look>; text?: string } {
    if (!style) return { look: {} };
    const root = this.host.themeRoot;
    const pick = (ref: string, list: string) => {
      const el = kid(style, ref);
      const idx = Number(attr(el, 'idx')) || 0;
      const lists = root ? byLocalName(root, list)[0] : undefined;
      return { idx, color: readColor(el, this.palette), item: idx > 0 && idx < 1000 ? kids(lists)[idx - 1] : undefined };
    };
    const look: Partial<Look> = {};
    const fill = pick('fillRef', 'fillStyleLst');
    if (fill.idx > 0 && fill.color) {
      const got = fill.item ? readFill([fill.item], this.palette, fill.color) : null;
      Object.assign(look, got?.fill ? got : { fill: fill.color.hex, fillAlpha: fill.color.alpha });
    }
    const line = pick('lnRef', 'lnStyleLst');
    if (line.idx > 0 && line.color) {
      const got = readLine(line.item, this.palette, line.color);
      Object.assign(look, { stroke: got.stroke || line.color.hex, strokeAlpha: line.color.alpha, w: got.w ?? 0.75 });
    }
    return { look, text: readColor(kid(style, 'fontRef'), this.palette)?.hex };
  }

  private outlines(spPr: Element | undefined, w: number, h: number): Outline[] {
    const custom = kid(spPr, 'custGeom');
    if (custom) return customOutline(custom, w, h);
    const prst = kid(spPr, 'prstGeom');
    const adj: Record<string, number> = {};
    for (const g of kids(kid(prst, 'avLst'), 'gd')) adj[attr(g, 'name')] = Number(attr(g, 'fmla').replace('val', '').trim()) || 0;
    return [presetOutline(attr(prst, 'prst') || 'rect', w, h, adj)];
  }

  /** A shape, picture, group or canvas of the given size. Rotation is applied around its own centre. */
  async read(el: Element, w: number, h: number): Promise<Art | null> {
    switch (el.localName) {
      case 'wsp': case 'sp': case 'cxnSp': return this.shape(el, w, h);
      case 'pic': return this.picture(el, w, h);
      case 'wgp': case 'grpSp': case 'wpc': case 'spTree': case 'lockedCanvas': return this.group(el, w, h);
      default: return null;
    }
  }

  private xfrm(el: Element): { rot: number; flipH: boolean; flipV: boolean; x: number; y: number; w: number; h: number; chX: number; chY: number; chW: number; chH: number } {
    const holder = kid(el, 'spPr') || kid(el, 'grpSpPr');
    const x = kid(holder, 'xfrm') || kid(el, 'xfrm');
    const at = (n: string, a: string) => Number(attr(kid(x, n), a)) || 0;
    const on = (a: string) => /^(1|true|on)$/.test(attr(x, a));
    return {
      rot: (Number(attr(x, 'rot')) || 0) / 60000, flipH: on('flipH'), flipV: on('flipV'),
      x: at('off', 'x'), y: at('off', 'y'), w: at('ext', 'cx'), h: at('ext', 'cy'),
      chX: at('chOff', 'x'), chY: at('chOff', 'y'), chW: at('chExt', 'cx'), chH: at('chExt', 'cy'),
    };
  }

  private async group(el: Element, w: number, h: number): Promise<Art> {
    const box = this.xfrm(el);
    const members = kids(el).filter((k) => /^(wsp|sp|cxnSp|pic|wgp|grpSp)$/.test(k.localName));
    const [cw, ch] = [box.chW || box.w || w * EMU_PER_PT, box.chH || box.h || h * EMU_PER_PT];
    const [sx, sy] = [w / cw, h / ch];
    const parts: NonNullable<Art['parts']> = [];
    for (const m of members) {
      const at = this.xfrm(m);
      const art = await this.read(m, Math.max(0, at.w * sx), Math.max(0, at.h * sy));
      if (art) parts.push({ m: [1, 0, 0, 1, (at.x - box.chX) * sx, (at.y - box.chY) * sy], art });
    }
    if (!box.rot && !box.flipH && !box.flipV) return { w, h, parts };
    return { w, h, parts: [{ m: rotate(box.rot, w, h, box.flipH, box.flipV), art: { w, h, parts } }] };
  }

  private turned(art: Art, rot: number): Art {
    return rot ? { w: art.w, h: art.h, parts: [{ m: rotate(rot, art.w, art.h), art }] } : art;
  }

  private async picture(el: Element, w: number, h: number): Promise<Art | null> {
    const fillEl = kid(el, 'blipFill');
    const blip = kid(fillEl, 'blip') || byLocalName(el, 'blip')[0];
    const src = kid(fillEl, 'srcRect');
    const raw = ['l', 't', 'r', 'b'].map((s) => (Number(attr(src, s)) || 0) / 100000);
    const crop = raw.map((c) => Math.max(0, Math.min(0.99, c))) as [number, number, number, number];
    const svg = byLocalName(blip || el, 'svgBlip')[0];
    const key = (svg && (await this.host.image(attr(svg, 'embed'), crop, [w, h]))) || (blip && (await this.host.image(attr(blip, 'embed') || attr(blip, 'link'), crop, [w, h])));
    const spPr = kid(el, 'spPr');
    const box = this.xfrm(el);
    if (!key) return null;
    // A negative crop leaves an empty margin inside the frame
    const [ml, mt, mr, mb] = raw.map((c) => Math.max(0, -c));
    const [tw, th] = [1 + ml + mr, 1 + mt + mb];
    const alphaEl = kid(blip, 'alphaModFix');
    const lum = kid(blip, 'lum');
    // More brightness with less contrast is Word's washed-out look, the same as a see-through picture on white
    const faded = Number(attr(lum, 'bright')) > 30000 && Number(attr(lum, 'contrast')) < -30000 ? 1 + Number(attr(lum, 'contrast')) / 100000 : undefined;
    const alpha = alphaEl ? (Number(attr(alphaEl, 'amt')) || 0) / 100000 : faded;
    const look: Look = { w: 0, ...readFill(spPr, this.palette), ...readLine(kid(spPr, 'ln'), this.palette) };
    if (kid(spPr, 'ln') && look.stroke && !attr(kid(spPr, 'ln'), 'w')) look.w = 0.75;
    const shaped = kid(spPr, 'custGeom') || !/^(rect|)$/.test(attr(kid(spPr, 'prstGeom'), 'prst'));
    const flip = box.flipH || box.flipV ? rotate(0, w, h, box.flipH, box.flipV) : undefined;
    const draw = (): Op[] => {
      const outlines = this.outlines(spPr, w, h);
      const image: Op = { t: 'image', x: (ml / tw) * w, y: (mt / th) * h, w: w / tw, h: h / th, key, alpha };
      const placed: Op = shaped || flip ? { t: 'group', m: flip || [1, 0, 0, 1, 0, 0], ops: [image], ...(shaped && outlines[0] ? { clip: outlines.map((o) => o.d).join(' ') } : {}) } : image;
      return [...(look.fill ? drawOutlines(outlines, { ...look, w: 0 }, w, h) : []), placed, ...(look.stroke && look.w > 0 ? drawOutlines(outlines, { ...look, fill: undefined }, w, h) : [])];
    };
    return this.turned({ w, h, draw }, box.rot);
  }

  private async shape(el: Element, w: number, h: number): Promise<Art> {
    const spPr = kid(el, 'spPr');
    const box = this.xfrm(el);
    const theme = this.themed(kid(el, 'style'));
    const look: Look = { w: 0.75, ...theme.look, ...readFill(spPr, this.palette), ...readLine(kid(spPr, 'ln'), this.palette) };
    if (kid(spPr, 'noFill')) look.fill = undefined;
    if (kid(spPr, 'ln') && !attr(kid(spPr, 'ln'), 'w') && !theme.look.w) look.w = look.stroke ? 0.75 : 0;
    const blip = kid(kid(spPr, 'blipFill'), 'blip');
    if (blip) {
      const holder = kid(spPr, 'blipFill');
      const sides = (el2: Element | undefined) => ['l', 't', 'r', 'b'].map((n) => (Number(attr(el2, n)) || 0) / 100000);
      const crop = sides(kid(holder, 'srcRect')).map((c) => Math.max(0, Math.min(0.99, c))) as [number, number, number, number];
      look.image = (await this.host.image(attr(blip, 'embed'), crop, [w, h])) || undefined;
      look.imageRect = sides(kid(kid(holder, 'stretch'), 'fillRect'));
      if (look.image) look.fillAlpha = undefined;
    }
    const flip = box.flipH || box.flipV ? rotate(0, w, h, box.flipH, box.flipV) : undefined;
    const draw = (dw: number, dh: number) => drawOutlines(this.outlines(spPr, dw, dh), look, dw, dh, flip);

    const body = kid(el, 'bodyPr') || kid(kid(el, 'txBody'), 'bodyPr');
    const content = kid(kid(el, 'txbx'), 'txbxContent') || kid(el, 'txBody');
    const art: Art = { w, h, draw };
    const link = kid(el, 'linkedTxbx');
    const chainId = attr(link || kid(el, 'txbx'), 'id');
    if ((content || link) && (content?.localName !== 'txBody' || (content.textContent || '').trim())) {
      const inset = ([['lIns', 7.2], ['tIns', 3.6], ['rIns', 7.2], ['bIns', 3.6]] as const).map(([n, d]) => (attr(body, n) ? emu(attr(body, n)) : d));
      const area = this.outlines(spPr, w, h)[0]?.text || [0, 0, 0, 0];
      const vert = attr(body, 'vert');
      const vertical = /^(vert|eaVert)$/.test(vert) ? 'cw' : vert === 'vert270' ? 'ccw' : undefined;
      const anchor = attr(body, 'anchor');
      const full: TextBox['inset'] = [inset[0] + area[0] * w, inset[1] + area[1] * h, inset[2] + area[2] * w, inset[3] + area[3] * h];
      art.text = {
        blocks: !content ? [] : await this.host.text(content, { color: theme.text }, Math.max(10, (vertical ? h : w) - full[0] - full[2]), typeof look.fill === 'string' && (look.fillAlpha ?? 1) > 0.5 ? look.fill : undefined),
        inset: vertical === 'cw' ? [full[1], full[2], full[3], full[0]] : vertical === 'ccw' ? [full[3], full[0], full[1], full[2]] : full,
        anchor: anchor === 'ctr' ? 'center' : anchor === 'b' ? 'bottom' : 'top',
        vertical,
        grows: Boolean(kid(body, 'spAutoFit')),
        noWrap: attr(body, 'wrap') === 'none',
      };
      if (chainId && !vertical) {
        const boxes = this.chains.get(chainId) || [];
        this.chains.set(chainId, boxes);
        const index = link ? Number(attr(link, 'seq')) || boxes.length : 0;
        boxes[index] = { blocks: art.text.blocks, width: w - full[0] - full[2], height: h - full[1] - full[3] };
        art.text.chain = { boxes, index };
        if (index > 0) art.text.grows = false;
      }
    }
    return this.turned(art, box.rot);
  }
}

// -------------------------------------------------------------------- VML

export function cssLength(raw: string | undefined): number | undefined {
  const m = /^\s*(-?[\d.]+)\s*(pt|in|px|cm|mm|pc|emu|)\s*$/.exec(raw || '');
  if (!m) return undefined;
  return Number(m[1]) * ({ pt: 1, in: 72, px: 0.75, cm: 28.3465, mm: 2.83465, pc: 12, emu: 1 / EMU_PER_PT, '': 1 } as Record<string, number>)[m[2]];
}

export function vmlStyle(el: Element | undefined): Record<string, string> {
  return Object.fromEntries(attr(el, 'style').split(';').map((p) => p.split(/:(.*)/s).map((s) => s.trim())).filter((p) => p.length > 1 && p[0]).map((p) => [p[0].toLowerCase(), p[1]]));
}

function vmlColor(raw: string): string | undefined {
  const c = raw.trim().split(/\s+/)[0];
  if (/^#[0-9a-f]{3}$/i.test(c)) return `#${c.slice(1).split('').map((x) => x + x).join('')}`;
  return hexColor(c) || PRESET_COLORS[c];
}

const VML_SHAPES: Record<string, string> = {
  1: 'rect', 2: 'roundRect', 3: 'ellipse', 4: 'diamond', 5: 'triangle', 6: 'rtTriangle', 7: 'parallelogram', 8: 'trapezoid', 9: 'hexagon', 10: 'octagon',
  11: 'plus', 12: 'star5', 13: 'rightArrow', 15: 'homePlate', 16: 'cube', 19: 'arc', 20: 'line', 21: 'plaque', 22: 'can', 23: 'donut', 32: 'line', 33: 'bentConnector2',
  34: 'bentConnector3', 55: 'chevron', 56: 'pentagon', 57: 'noSmoking', 58: 'star8', 59: 'star16', 60: 'star32', 61: 'wedgeRectCallout', 62: 'wedgeRoundRectCallout',
  63: 'wedgeEllipseCallout', 64: 'wave', 65: 'foldedCorner', 66: 'leftArrow', 67: 'downArrow', 68: 'upArrow', 69: 'leftRightArrow', 70: 'upDownArrow', 71: 'irregularSeal1',
  72: 'irregularSeal2', 73: 'lightningBolt', 74: 'heart', 84: 'bevel', 85: 'leftBracket', 86: 'rightBracket', 87: 'leftBrace', 88: 'rightBrace', 92: 'star24',
  96: 'smileyFace', 106: 'cloudCallout', 109: 'rect', 110: 'diamond', 111: 'flowChartInputOutput', 112: 'flowChartPredefinedProcess', 114: 'flowChartDocument',
  116: 'flowChartTerminator', 117: 'flowChartPreparation', 120: 'ellipse', 132: 'can', 176: 'flowChartAlternateProcess', 183: 'sun', 184: 'moon', 185: 'bracketPair', 187: 'star4',
};

/** Values that a VML shape calculates for its outline, from its adjustments. */
function vmlFormulas(type: Element | undefined, adjust: string, size: [number, number]): (token: string) => number {
  const own = adjust.split(',').map((v) => (v.trim() === '' ? NaN : Number(v)));
  const base = attr(type, 'adj').split(',').map(Number);
  const adj = (i: number) => (Number.isFinite(own[i]) ? own[i] : base[i] || 0);
  const named: Record<string, number> = { width: size[0], height: size[1], xcenter: size[0] / 2, ycenter: size[1] / 2, xlimo: size[0] / 2, ylimo: size[1] / 2, pixelwidth: size[0], pixelheight: size[1], emuwidth: size[0], emuheight: size[1] };
  const done: number[] = [];
  const val = (t: string | undefined): number => {
    if (!t) return 0;
    if (t[0] === '#') return adj(Number(t.slice(1)));
    if (t[0] === '@') return done[Number(t.slice(1))] || 0;
    return named[t.toLowerCase()] ?? (Number(t) || 0);
  };
  const turn = (v: number) => (v / 65536) * (Math.PI / 180);
  for (const f of kids(kid(type, 'formulas'), 'f')) {
    const [op, x, y, z] = attr(f, 'eqn').trim().split(/\s+/);
    const [a, b, c] = [val(x), val(y), val(z)];
    const calc: Record<string, () => number> = {
      val: () => a, sum: () => a + b - c, prod: () => (a * b) / (c || 1), mid: () => (a + b) / 2, abs: () => Math.abs(a), min: () => Math.min(a, b), max: () => Math.max(a, b),
      if: () => (a > 0 ? b : c), mod: () => Math.sqrt(a * a + b * b + c * c), sqrt: () => Math.sqrt(Math.max(0, a)), atan2: () => (Math.atan2(b, a) * 180 * 65536) / Math.PI,
      sin: () => a * Math.sin(turn(b)), cos: () => a * Math.cos(turn(b)), tan: () => a * Math.tan(turn(b)),
      cosatan2: () => a * Math.cos(Math.atan2(c, b)), sinatan2: () => a * Math.sin(Math.atan2(c, b)), sumangle: () => a + b * 65536 - c * 65536, ellipse: () => c * Math.sqrt(Math.max(0, 1 - (a / (b || 1)) ** 2)),
    };
    done.push(calc[op]?.() ?? 0);
  }
  return val;
}

/** Outline written in VML's own path language, scaled to the shape's box. */
function vmlPath(raw: string, w: number, h: number, size: [number, number], origin: [number, number], value: (token: string) => number): Outline[] {
  const tokens = raw.toLowerCase().match(/nf|ns|wa|wr|at|ar|al|ae|qx|qy|qb|h[a-i]|[mlcxervt]|[@#]\d+|-?\d+(?:\.\d+)?|,/g) || [];
  const sx = w / size[0];
  const sy = h / size[1];
  const at = (x: number, y: number) => `${((x - origin[0]) * sx).toFixed(3)} ${((y - origin[1]) * sy).toFixed(3)}`;
  const out: Outline[] = [];
  let d = '';
  let [cx, cy, x0, y0] = [0, 0, 0, 0];
  let filled = true;
  let closed = false;
  const finish = () => {
    if (d) out.push({ d: d.trim(), open: !filled || !closed, evenOdd: true });
    d = '';
    filled = true;
    closed = false;
  };
  const arc = (l: number, t: number, r: number, b: number, from: number, sweep: number, join: boolean) => {
    const [mx, my, rx, ry] = [(l + r) / 2, (t + b) / 2, Math.abs(r - l) / 2, Math.abs(b - t) / 2];
    const point = (a: number): [number, number] => [mx + rx * Math.cos(a), my + ry * Math.sin(a)];
    const start = point(from);
    d += ` ${join && d ? 'L' : 'M'}${at(...start)}`;
    const steps = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-6));
    for (let i = 1; i <= steps; i++) {
      [cx, cy] = point(from + (sweep * i) / steps);
      d += ` A${(rx * sx).toFixed(3)} ${(ry * sy).toFixed(3)} 0 0 ${sweep > 0 ? 1 : 0} ${at(cx, cy)}`;
    }
  };
  let i = 0;
  while (i < tokens.length) {
    const cmd = tokens[i++];
    const n: number[] = [];
    let blank = true;
    // A comma with nothing before it stands for zero
    while (i < tokens.length && /^[@#\d,.-]/.test(tokens[i])) {
      if (tokens[i] === ',') {
        if (blank) n.push(0);
        blank = true;
      } else {
        n.push(value(tokens[i]));
        blank = false;
      }
      i++;
    }
    if (blank && n.length > 0) n.push(0);
    const go = (letter: string, group: number[], relative: boolean) => {
      const pts: string[] = [];
      let [x, y] = [cx, cy];
      for (let k = 0; k + 1 < group.length; k += 2) {
        [x, y] = relative ? [cx + group[k], cy + group[k + 1]] : [group[k], group[k + 1]];
        pts.push(at(x, y));
      }
      if (pts.length === 0) return;
      d += ` ${letter}${pts.join(' ')}`;
      [cx, cy] = [x, y];
    };
    if (cmd === 'm' || cmd === 't') {
      go('M', n.length ? n.slice(0, 2) : [0, 0], cmd === 't');
      [x0, y0] = [cx, cy];
    } else if (cmd === 'l' || cmd === 'r') for (let k = 0; k + 1 < n.length; k += 2) go('L', n.slice(k, k + 2), cmd === 'r');
    else if (cmd === 'c' || cmd === 'v') for (let k = 0; k + 5 < n.length; k += 6) go('C', n.slice(k, k + 6), cmd === 'v');
    else if (cmd === 'x') {
      d += ' Z';
      closed = true;
      [cx, cy] = [x0, y0];
    } else if (cmd === 'e') finish();
    else if (cmd === 'nf') filled = false;
    else if (/^(at|ar|wa|wr)$/.test(cmd)) {
      for (let k = 0; k + 7 < n.length; k += 8) {
        const [l, t, r, b, sX, sY, eX, eY] = n.slice(k, k + 8);
        const [mx, my, rx, ry] = [(l + r) / 2, (t + b) / 2, Math.abs(r - l) / 2 || 1, Math.abs(b - t) / 2 || 1];
        const [a1, a2] = [Math.atan2((sY - my) / ry, (sX - mx) / rx), Math.atan2((eY - my) / ry, (eX - mx) / rx)];
        const clockwise = cmd[0] === 'w';
        let sweep = a2 - a1;
        if (clockwise && sweep <= 0) sweep += 2 * Math.PI;
        if (!clockwise && sweep >= 0) sweep -= 2 * Math.PI;
        arc(l, t, r, b, a1, sweep, /[ta]$/.test(cmd) && cmd !== 'ar');
      }
    } else if (cmd === 'al' || cmd === 'ae') {
      for (let k = 0; k + 5 < n.length; k += 6) {
        const [mx, my, rx, ry, a1, a2] = n.slice(k, k + 6);
        arc(mx - rx, my - ry, mx + rx, my + ry, (-a1 / 65536) * (Math.PI / 180), (-a2 / 65536) * (Math.PI / 180), cmd === 'ae');
      }
    } else if (cmd === 'qx' || cmd === 'qy') {
      for (let k = 0; k + 1 < n.length; k += 2) {
        const [x, y] = [n[k], n[k + 1]];
        const alongX = (cmd === 'qx') === ((k / 2) % 2 === 0);
        const clockwise = (x - cx) * (y - cy) > 0 === alongX;
        d += ` A${(Math.abs(x - cx) * sx).toFixed(3)} ${(Math.abs(y - cy) * sy).toFixed(3)} 0 0 ${clockwise ? 1 : 0} ${at(x, y)}`;
        [cx, cy] = [x, y];
      }
    }
  }
  finish();
  return out.filter((o) => o.d.startsWith('M'));
}

/** An older text box and the one its text goes on in. */
export interface VmlBox {
  text: TextBox;
  width: number;
  height: number;
  next?: string;
}

/** Join older text boxes that point to each other. The text is stored in the first one. */
export function linkVmlBoxes(boxes: Map<string, VmlBox>): void {
  const taken = new Set<string>();
  for (const [id, box] of boxes) {
    if (box.text.blocks.length === 0 || !box.next || taken.has(id)) continue;
    const list = [box];
    const seen = new Set([id]);
    for (let next: string | undefined = box.next; next && !seen.has(next); next = boxes.get(next)?.next) {
      const found = boxes.get(next);
      if (!found || found.text.blocks.length > 0) break;
      seen.add(next);
      list.push(found);
    }
    if (list.length < 2) continue;
    seen.forEach((s) => taken.add(s));
    const shared = list.map((b) => ({ blocks: b.text.blocks, width: b.width, height: b.height }));
    list.forEach((b, index) => Object.assign(b.text, { chain: { boxes: shared, index }, grows: index === 0 && b.text.grows }));
  }
}

export class VmlReader {
  constructor(private host: ShapeHost, private boxes: Map<string, VmlBox> = new Map()) {}

  async read(el: Element, w: number, h: number): Promise<Art | null> {
    if (el.localName === 'group') return this.group(el, w, h);
    const css = vmlStyle(el);
    const type = this.typeOf(el);
    const rot = parseFloat(css.rotation || '0') * (/fd$/.test(css.rotation || '') ? 1 / 65536 : 1) || 0;
    const flip = /x|y/.test(css.flip || '') ? rotate(0, w, h, /x/.test(css.flip), /y/.test(css.flip)) : undefined;
    const art: Art = { w, h };

    const data = kid(el, 'imagedata');
    let key: string | null = null;
    if (data) {
      const share = (n: string) => {
        const raw = attr(data, n);
        return Math.max(0, Math.min(0.99, raw.endsWith('f') ? Number(raw.slice(0, -1)) / 65536 : Number(raw) || 0));
      };
      key = await this.host.image(attr(data, 'id') || attr(data, 'pict') || attr(data, 'relid'), [share('cropleft'), share('croptop'), share('cropright'), share('cropbottom')], [w, h]);
      if (!key && !kid(el, 'textbox')) return null;
    }

    const off = (raw: string) => /^(f|false|0)$/i.test(raw);
    const [fillEl, strokeEl] = [kid(el, 'fill'), kid(el, 'stroke')];
    const isLine = el.localName === 'line' || type.name === 'line';
    // Without a unit the line width is in EMU
    const weight = (raw: string) => (/^\d+$/.test(raw.trim()) && Number(raw) > 100 ? Number(raw) / EMU_PER_PT : cssLength(raw) ?? 0.75);
    const alpha = (raw: string) => (raw.endsWith('f') ? Number(raw.slice(0, -1)) / 65536 : raw.endsWith('%') ? parseFloat(raw) / 100 : raw ? Number(raw) : 1);
    const filled = !isLine && !off(attr(el, 'filled') || attr(type.el, 'filled')) && !off(attr(fillEl, 'on')) && type.name !== 'picture';
    const stroked = !off(attr(el, 'stroked') || attr(type.el, 'stroked')) && !off(attr(strokeEl, 'on')) && type.name !== 'picture';
    const look: Look = {
      w: stroked ? weight(attr(el, 'strokeweight') || attr(strokeEl, 'weight')) : 0,
      stroke: stroked ? vmlColor(attr(el, 'strokecolor') || attr(strokeEl, 'color')) || '#000000' : undefined,
      dash: DASHES[({ '1 1': 'sysDot', shortdash: 'sysDash', shortdot: 'sysDot', longdash: 'lgDash', dashdot: 'dashDot' } as Record<string, string>)[attr(strokeEl, 'dashstyle').toLowerCase()] || attr(strokeEl, 'dashstyle')],
      head: attr(strokeEl, 'startarrow') && attr(strokeEl, 'startarrow') !== 'none' ? 'triangle' : undefined,
      tail: attr(strokeEl, 'endarrow') && attr(strokeEl, 'endarrow') !== 'none' ? 'triangle' : undefined,
    };
    if (filled) {
      const color = vmlColor(attr(el, 'fillcolor') || attr(fillEl, 'color')) || '#FFFFFF';
      look.fillAlpha = alpha(attr(fillEl, 'opacity') || attr(el, 'opacity'));
      const second = vmlColor(attr(fillEl, 'color2'));
      look.fill = /^gradient/.test(attr(fillEl, 'type')) && second
        ? { angle: 90 - (parseFloat(attr(fillEl, 'angle')) || 0), radial: attr(fillEl, 'type') === 'gradientRadial', stops: [{ at: 0, color, alpha: 1 }, { at: 1, color: second, alpha: 1 }] }
        : color;
      if (/^(frame|tile|pattern)$/.test(attr(fillEl, 'type')) && attr(fillEl, 'id')) look.image = (await this.host.image(attr(fillEl, 'id'), [0, 0, 0, 0], [w, h])) || undefined;
    }

    const words = kid(el, 'textpath');
    if (words && attr(words, 'string') && !off(attr(words, 'on'))) {
      const css2 = vmlStyle(words);
      const font = (css2['font-family'] || 'Arial').replace(/["']/g, '');
      const color = typeof look.fill === 'string' ? look.fill : '#C0C0C0';
      const hollow = !filled && look.stroke;
      const run: RunProps = { font, size: 40, color: hollow || color, bold: /bold/.test(css2['font-weight'] || ''), italic: /italic/.test(css2['font-style'] || '') };
      return this.turned(await this.wordArt(attr(words, 'string'), run, look.fillAlpha ?? 1, w, h, Boolean(hollow)), rot);
    }

    const gain = alpha(attr(data, 'gain'));
    const faded = gain < 1 && alpha(attr(data, 'blacklevel') || '0') > 0.1 ? gain : undefined;
    if (key) art.draw = () => [{ t: 'group', m: flip || [1, 0, 0, 1, 0, 0], ops: [{ t: 'image', x: 0, y: 0, w, h, key: key!, alpha: faded }] }, ...(attr(el, 'stroked') && look.w > 0 ? drawOutlines([presetOutline('rect', w, h, {})], { ...look, fill: undefined }, w, h) : [])];
    else {
      const size = (attr(el, 'coordsize') || attr(type.el, 'coordsize') || '1000,1000').split(',').map(Number) as [number, number];
      const start = (attr(el, 'coordorigin') || attr(type.el, 'coordorigin') || '0,0').split(',').map(Number) as [number, number];
      const units: [number, number] = [size[0] || 1000, size[1] || 1000];
      const path = el.localName === 'shape' && type.name !== 'rect' ? attr(el, 'path') || attr(type.el, 'path') : '';
      const own = path ? vmlPath(path, w, h, units, [start[0] || 0, start[1] || 0], vmlFormulas(type.el, attr(el, 'adj'), units)) : [];
      const corner = el.localName === 'roundrect' ? attr(el, 'arcsize') : '';
      const adj: Record<string, number> = corner ? { adj: (corner.endsWith('f') ? Number(corner.slice(0, -1)) / 65536 : corner.endsWith('%') ? parseFloat(corner) / 100 : Number(corner)) * 100000 } : {};
      art.draw = (dw, dh) => drawOutlines(own.length > 0 ? own : [presetOutline(type.name === 'custom' ? 'rect' : type.name, dw, dh, adj)], look, dw, dh, flip);
    }

    const box = kid(el, 'textbox');
    const content = box && byLocalName(box, 'txbxContent')[0];
    if (content) {
      const inset = attr(box, 'inset').split(',').map((v) => cssLength(v));
      const css2 = vmlStyle(box);
      const vertical = /vertical/.test(css2['layout-flow'] || '') ? (/bottom-to-top/.test(css2['mso-layout-flow-alt'] || '') ? 'ccw' as const : 'cw' as const) : undefined;
      const full: TextBox['inset'] = [inset[0] ?? 7.2, inset[1] ?? 3.6, inset[2] ?? 7.2, inset[3] ?? 3.6];
      // The text of these older shapes does not turn with the shape, it fills the room the turned shape takes
      const upright = Math.abs(Math.abs(rot % 180) - 90) < 1;
      const holder: Art = upright ? { w: h, h: w } : art;
      const text: TextBox = {
        blocks: await this.host.text(content, {}, Math.max(10, (vertical ? holder.h : holder.w) - full[0] - full[2]), typeof look.fill === 'string' ? look.fill : undefined),
        inset: full,
        anchor: /middle/.test(css['v-text-anchor'] || '') ? 'center' : /bottom/.test(css['v-text-anchor'] || '') ? 'bottom' : 'top',
        vertical,
        grows: !upright && /mso-fit-shape-to-text:\s*t/.test(attr(box, 'style')),
      };
      holder.text = text;
      if (attr(el, 'id') && !vertical) {
        const next = /mso-next-textbox:\s*#?([^;]+)/.exec(attr(box, 'style'))?.[1].trim();
        this.boxes.set(attr(el, 'id'), { text, width: holder.w - full[0] - full[2], height: holder.h - full[1] - full[3], next });
      }
      if (upright) return { w, h, parts: [{ m: rotate(rot, w, h), art }, { m: [1, 0, 0, 1, (w - h) / 2, (h - w) / 2], art: holder }] };
    }
    return this.turned(art, rot);
  }

  private turned(art: Art, rot: number): Art {
    return rot ? { w: art.w, h: art.h, parts: [{ m: rotate(rot, art.w, art.h), art }] } : art;
  }

  /** Text stretched to fill its box, such as a watermark. */
  wordArt: (text: string, run: RunProps, alpha: number, w: number, h: number, hollow: boolean) => Promise<Art> = async (_t, _r, _a, w, h) => ({ w, h });

  private typeOf(el: Element): { name: string; el?: Element } {
    const byTag: Record<string, string> = { rect: 'rect', roundrect: 'roundRect', oval: 'ellipse', line: 'line' };
    if (byTag[el.localName]) return { name: byTag[el.localName] };
    const ref = attr(el, 'type').replace('#', '');
    const def = ref ? byLocalName(el.ownerDocument, 'shapetype').find((t) => attr(t, 'id') === ref) : undefined;
    const spt = attr(def, 'spt') || /_t(\d+)$/.exec(ref)?.[1] || '';
    if (spt === '75') return { name: 'picture', el: def };
    if (spt === '202') return { name: 'rect', el: def };
    if (attr(el, 'path') && !VML_SHAPES[spt]) return { name: 'custom', el: def };
    return { name: VML_SHAPES[spt] || (attr(def, 'path') ? 'custom' : 'rect'), el: def };
  }

  private async group(el: Element, w: number, h: number): Promise<Art> {
    const pair = (raw: string, d: [number, number]) => {
      const [a, b] = raw.split(',').map(Number);
      return [Number.isFinite(a) && raw ? a : d[0], Number.isFinite(b) ? b : d[1]] as [number, number];
    };
    const size = pair(attr(el, 'coordsize'), [1000, 1000]);
    const origin = pair(attr(el, 'coordorigin'), [0, 0]);
    const [sx, sy] = [w / (size[0] || 1000), h / (size[1] || 1000)];
    const parts: NonNullable<Art['parts']> = [];
    for (const m of kids(el)) {
      if (!/^(shape|rect|roundrect|oval|line|group|polyline)$/.test(m.localName)) continue;
      const css = vmlStyle(m);
      let [x, y, mw, mh] = [css.left, css.top, css.width, css.height].map((v) => parseFloat(v || '0') || 0);
      if (m.localName === 'line') {
        const [a, b] = [pair(attr(m, 'from'), [0, 0]), pair(attr(m, 'to'), [0, 0])];
        [x, y, mw, mh] = [a[0], a[1], b[0] - a[0], b[1] - a[1]];
      }
      const art = await this.read(m, mw * sx, mh * sy);
      if (art) parts.push({ m: [1, 0, 0, 1, (x - origin[0]) * sx, (y - origin[1]) * sy], art });
    }
    const css = vmlStyle(el);
    return this.turned({ w, h, parts }, parseFloat(css.rotation || '0') || 0);
  }
}
