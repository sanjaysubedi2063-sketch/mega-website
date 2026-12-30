/** Draws Windows Metafiles (WMF and EMF) and simple TIFF pictures, which browsers cannot open by themselves. */

type Point = [number, number];
type Obj =
  | { kind: 'pen'; color: string; width: number; dash: number[]; none: boolean }
  | { kind: 'brush'; color: string; none: boolean; pattern?: CanvasImageSource }
  | { kind: 'font'; height: number; family: string; bold: boolean; italic: boolean; underline: boolean; strike: boolean; angle: number; symbol: boolean }
  | { kind: 'other' };

interface Dc {
  windowOrg: Point;
  windowExt: Point;
  viewOrg: Point;
  viewExt: Point;
  world: DOMMatrix;
  mode: number;
  pen: Extract<Obj, { kind: 'pen' }>;
  brush: Extract<Obj, { kind: 'brush' }>;
  font: Extract<Obj, { kind: 'font' }>;
  textColor: string;
  backColor: string;
  opaque: boolean;
  align: number;
  evenOdd: boolean;
  rop: number;
  at: Point;
}

const hex = (v: number) => `#${[v & 255, (v >> 8) & 255, (v >> 16) & 255].map((c) => c.toString(16).padStart(2, '0')).join('')}`;
const STOCK: Record<number, Obj> = {
  0: { kind: 'brush', color: '#ffffff', none: false }, 1: { kind: 'brush', color: '#c0c0c0', none: false }, 2: { kind: 'brush', color: '#808080', none: false },
  3: { kind: 'brush', color: '#404040', none: false }, 4: { kind: 'brush', color: '#000000', none: false }, 5: { kind: 'brush', color: '#000000', none: true },
  6: { kind: 'pen', color: '#ffffff', width: 0, dash: [], none: false }, 7: { kind: 'pen', color: '#000000', width: 0, dash: [], none: false },
  8: { kind: 'pen', color: '#000000', width: 0, dash: [], none: true },
};
const DASH: Record<number, number[]> = { 1: [3, 1], 2: [1, 1], 3: [3, 1, 1, 1], 4: [3, 1, 1, 1, 1, 1] };

/** Windows bitmaps inside a metafile lack the file header that browsers expect. */
async function openDib(bytes: Uint8Array, headerAt: number, headerLen: number, bitsAt: number, bitsLen: number): Promise<ImageBitmap | null> {
  if (headerLen < 12 || headerAt + headerLen > bytes.length || bitsAt > bytes.length) return null;
  const head = bytes.subarray(headerAt, headerAt + headerLen);
  const bits = bytes.subarray(bitsAt, Math.min(bytes.length, bitsAt + bitsLen));
  const view = new DataView(head.buffer, head.byteOffset, head.length);
  const compression = view.getUint32(0, true) >= 40 ? view.getUint32(16, true) : 0;
  if (compression === 4 || compression === 5) return createImageBitmap(new Blob([bits as BlobPart])).catch(() => null);
  const file = new Uint8Array(14 + head.length + bits.length);
  const out = new DataView(file.buffer);
  out.setUint16(0, 0x4d42, true);
  out.setUint32(2, file.length, true);
  out.setUint32(10, 14 + head.length, true);
  file.set(head, 14);
  file.set(bits, 14 + head.length);
  return createImageBitmap(new Blob([file as BlobPart], { type: 'image/bmp' })).catch(() => null);
}

/** Length of a bitmap header with its colour table. */
function dibHeader(view: DataView, at: number): number {
  const size = view.getUint32(at, true);
  if (size === 12) {
    const depth = view.getUint16(at + 10, true);
    return 12 + (depth <= 8 ? 3 << depth : 0);
  }
  const depth = view.getUint16(at + 14, true);
  const used = view.getUint32(at + 32, true);
  const masks = size === 40 && view.getUint32(at + 16, true) === 3 ? 12 : 0;
  return size + masks + (used || (depth <= 8 ? 1 << depth : 0)) * 4;
}

class Player {
  private stack: Array<{ dc: Dc }> = [];
  private objects = new Map<number, Obj>();
  private inPath = false;
  private path = new Path2D();
  dc: Dc;

  constructor(private ctx: CanvasRenderingContext2D, private base: DOMMatrix, enhanced: boolean) {
    ctx.save();
    this.dc = {
      windowOrg: [0, 0], windowExt: [1, 1], viewOrg: [0, 0], viewExt: [1, 1], world: new DOMMatrix(), mode: enhanced ? 1 : 8,
      pen: STOCK[7] as Dc['pen'], brush: STOCK[0] as Dc['brush'],
      font: { kind: 'font', height: 12, family: 'Arial', bold: false, italic: false, underline: false, strike: false, angle: 0, symbol: false },
      textColor: '#000000', backColor: '#ffffff', opaque: true, align: 0, evenOdd: true, rop: 13, at: [0, 0],
    };
  }

  /** From the drawing's own units to pixels. */
  private matrix(): DOMMatrix {
    const { windowOrg: o, windowExt: e, viewOrg: v, viewExt: x, mode, world } = this.dc;
    const scaled = mode === 7 || mode === 8;
    const [sx, sy] = scaled ? [x[0] / (e[0] || 1), x[1] / (e[1] || 1)] : [1, 1];
    return this.base.multiply(new DOMMatrix([sx, 0, 0, sy, v[0] - o[0] * sx, v[1] - o[1] * sy])).multiply(world);
  }

  p(x: number, y: number): Point {
    const q = this.matrix().transformPoint(new DOMPoint(x, y));
    const { seen } = this;
    seen[0] = Math.min(seen[0], q.x);
    seen[1] = Math.min(seen[1], q.y);
    seen[2] = Math.max(seen[2], q.x);
    seen[3] = Math.max(seen[3], q.y);
    return [q.x, q.y];
  }

  /** Extent of everything drawn so far, in pixels. */
  readonly seen: [number, number, number, number] = [Infinity, Infinity, -Infinity, -Infinity];

  private scale(): number {
    const m = this.matrix();
    return Math.sqrt(Math.abs(m.a * m.d - m.b * m.c));
  }

  save(): void {
    this.stack.push({ dc: { ...this.dc } });
    this.ctx.save();
    // The second level holds the clipping, so that it can be taken off again
    this.ctx.save();
  }

  /** Forget the clipping set since the last save. */
  unclip(): void {
    this.ctx.restore();
    this.ctx.save();
  }

  restore(n: number): void {
    let count = n < 0 ? -n : Math.max(0, this.stack.length - n + 1);
    while (count-- > 0 && this.stack.length > 0) {
      this.dc = this.stack.pop()!.dc;
      this.ctx.restore();
      this.ctx.restore();
    }
  }

  create(obj: Obj, index?: number): void {
    let i = index ?? 0;
    if (index === undefined) while (this.objects.has(i)) i++;
    this.objects.set(i, obj);
  }

  remove(i: number): void {
    this.objects.delete(i);
  }

  select(i: number): void {
    const obj = i & 0x80000000 ? STOCK[i & 0x7fffffff] : this.objects.get(i);
    if (obj?.kind === 'pen') this.dc.pen = obj;
    else if (obj?.kind === 'brush') this.dc.brush = obj;
    else if (obj?.kind === 'font') this.dc.font = obj;
  }

  begin(): void {
    if (!this.inPath) this.path = new Path2D();
  }

  trace(points: Point[], close: boolean, move = true): void {
    points.forEach(([x, y], i) => (i === 0 && move ? this.path.moveTo(...this.p(x, y)) : this.path.lineTo(...this.p(x, y))));
    if (close) this.path.closePath();
  }

  /** Go on from the last point, as LineTo and its relatives do. */
  continue(points: Point[], curved = false): void {
    this.begin();
    const from = this.inPath ? [] : [this.dc.at];
    if (curved) this.curve([...from, ...points], !this.inPath);
    else this.trace([...from, ...points], false, !this.inPath);
    this.paint(false, true);
    if (points.length > 0) this.dc.at = points[points.length - 1];
  }

  moveTo(x: number, y: number): void {
    this.dc.at = [x, y];
    if (this.inPath) this.path.moveTo(...this.p(x, y));
  }

  curve(points: Point[], move = true): void {
    if (move && points[0]) this.path.moveTo(...this.p(...points[0]));
    for (let i = move ? 1 : 0; i + 2 < points.length; i += 3) this.path.bezierCurveTo(...this.p(...points[i]), ...this.p(...points[i + 1]), ...this.p(...points[i + 2]));
  }

  paint(fill: boolean, line: boolean, force = false): void {
    if (this.inPath && !force) return;
    const { ctx, dc, path } = this;
    const rule = dc.evenOdd ? 'evenodd' : 'nonzero';
    if (fill && !dc.brush.none) {
      const style = (dc.brush.pattern && ctx.createPattern(dc.brush.pattern, 'repeat')) || dc.brush.color;
      if (dc.rop === 7) this.invert(style, rule);
      else {
        ctx.fillStyle = style;
        ctx.fill(path, rule);
      }
    }
    if (line && !dc.pen.none && dc.rop !== 7) {
      const w = Math.max(1, dc.pen.width * this.scale());
      ctx.lineWidth = w;
      ctx.strokeStyle = dc.pen.color;
      ctx.setLineDash(dc.pen.dash.map((d) => d * Math.max(w, 2) * 1.5));
      ctx.lineJoin = 'round';
      ctx.stroke(path);
    }
  }

  private scratch?: CanvasRenderingContext2D | null;
  private effort = 0;

  /** Combine colours bit by bit. Office draws shaded shapes by doing this twice around a black outline. */
  private invert(style: string | CanvasPattern, rule: CanvasFillRule): void {
    const { width, height } = this.ctx.canvas;
    this.effort += width * height;
    if (this.effort > 4e8) return;
    this.scratch ??= Object.assign(document.createElement('canvas'), { width, height }).getContext('2d', { willReadFrequently: true });
    if (!this.scratch) return;
    this.scratch.clearRect(0, 0, width, height);
    this.scratch.fillStyle = style;
    this.scratch.fill(this.path, rule);
    const over = this.scratch.getImageData(0, 0, width, height);
    const under = this.ctx.getImageData(0, 0, width, height);
    const [a, b] = [over.data, under.data];
    for (let i = 0; i < b.length; i += 4) {
      if (a[i + 3] < 128) continue;
      for (let k = 0; k < 3; k++) b[i + k] = (b[i + 3] === 0 ? 255 : b[i + k]) ^ a[i + k];
      b[i + 3] = 255;
    }
    this.ctx.putImageData(under, 0, 0);
  }

  openPath(): void {
    this.path = new Path2D();
    this.inPath = true;
  }

  endPath(): void {
    this.inPath = false;
  }

  closeFigure(): void {
    this.path.closePath();
  }

  clipPath(): void {
    this.ctx.clip(this.path, this.dc.evenOdd ? 'evenodd' : 'nonzero');
  }

  ellipse(l: number, t: number, r: number, b: number, from = 0, to = 2 * Math.PI, shape: 'full' | 'arc' | 'chord' | 'pie' = 'full'): void {
    this.p(l, t);
    this.p(r, b);
    this.begin();
    const own = new Path2D();
    const [cx, cy, rx, ry] = [(l + r) / 2, (t + b) / 2, Math.abs(r - l) / 2, Math.abs(b - t) / 2];
    if (shape === 'pie') own.moveTo(cx, cy);
    own.ellipse(cx, cy, rx, ry, 0, from, to, shape !== 'full');
    if (shape !== 'arc') own.closePath();
    this.path.addPath(own, this.matrix());
    this.paint(shape !== 'arc', true);
  }

  arc(l: number, t: number, r: number, b: number, sx: number, sy: number, ex: number, ey: number, shape: 'arc' | 'chord' | 'pie'): void {
    const [cx, cy, rx, ry] = [(l + r) / 2, (t + b) / 2, Math.abs(r - l) / 2 || 1, Math.abs(b - t) / 2 || 1];
    this.ellipse(l, t, r, b, Math.atan2((sy - cy) / ry, (sx - cx) / rx), Math.atan2((ey - cy) / ry, (ex - cx) / rx), shape);
  }

  clipRect(l: number, t: number, r: number, b: number): void {
    this.clipRects([[l, t, r, b]]);
  }

  clipRects(list: Array<[number, number, number, number]>): void {
    const seen = [...this.seen];
    const kept = this.path;
    this.path = new Path2D();
    for (const [l, t, r, b] of list) this.trace([[l, t], [r, t], [r, b], [l, b]], true);
    this.ctx.clip(this.path);
    this.path = kept;
    seen.forEach((v, i) => (this.seen[i] = v));
  }

  text(s: string, x: number, y: number, dx: number[], box?: [number, number, number, number], opaqueBox = false): void {
    const { ctx, dc } = this;
    const m = this.matrix();
    const f = dc.font;
    const size = Math.abs(f.height) || 12;
    if (dc.align & 1) [x, y] = dc.at;
    ctx.save();
    if (box && opaqueBox) {
      ctx.setTransform(m);
      ctx.fillStyle = dc.backColor;
      ctx.fillRect(box[0], box[1], box[2] - box[0], box[3] - box[1]);
    }
    const flipX = m.a < 0 && Math.abs(m.b) < 1e-9 ? -1 : 1;
    const flipY = m.d < 0 && Math.abs(m.c) < 1e-9 ? -1 : 1;
    ctx.setTransform(m.translate(x, y).rotate((-f.angle / 10) * flipY).scale(flipX, flipY));
    // A positive height counts the space above the letters too
    const px = f.height > 0 ? size * 0.87 : size;
    ctx.font = `${f.italic ? 'italic ' : ''}${f.bold ? 'bold ' : ''}${px}px "${f.family.replace(/["\\]/g, '')}", Arial, sans-serif`;
    ctx.fillStyle = dc.textColor;
    const natural = ctx.measureText(s).width;
    const chars = Array.from(s);
    const total = dx.length >= chars.length && dx.length > 0 ? dx.slice(0, chars.length).reduce((a, b) => a + b, 0) : natural;
    const h = dc.align & 6;
    const left = h === 6 ? -total / 2 : h === 2 ? -total : 0;
    const v = dc.align & 24;
    const base = v === 24 ? 0 : v === 8 ? -px * 0.22 : px * 0.9;
    if (dc.opaque && s.trim() && !box) {
      ctx.fillStyle = dc.backColor;
      ctx.fillRect(left, base - px * 0.9, total, px * 1.12);
      ctx.fillStyle = dc.textColor;
    }
    if (total !== natural) {
      let at = left;
      chars.forEach((c, i) => {
        ctx.fillText(c, at, base);
        at += dx[i];
      });
    } else ctx.fillText(s, left, base);
    if (f.underline) ctx.fillRect(left, base + px * 0.1, total, px * 0.06);
    if (f.strike) ctx.fillRect(left, base - px * 0.3, total, px * 0.06);
    ctx.restore();
    if (dc.align & 1) dc.at = [x + total, y];
  }

  picture(img: ImageBitmap | null, x: number, y: number, w: number, h: number, src: [number, number, number, number], rop: number, alpha = 1): void {
    const { ctx } = this;
    ctx.save();
    ctx.setTransform(this.matrix());
    const mode: Record<number, GlobalCompositeOperation> = { 0x8800c6: 'multiply', 0xee0086: 'lighten', 0x660046: 'difference' };
    ctx.globalCompositeOperation = mode[rop] || 'source-over';
    ctx.globalAlpha = alpha;
    if (img) {
      let [sx, sy, sw, sh] = src;
      if (!sw || !sh) [sx, sy, sw, sh] = [0, 0, img.width, img.height];
      if (h < 0) {
        ctx.translate(0, y * 2 + h);
        ctx.scale(1, -1);
        y = y + h;
        h = -h;
        if (sh < 0) [sy, sh] = [sy + sh, -sh];
      }
      if (w < 0) {
        ctx.translate(x * 2 + w, 0);
        ctx.scale(-1, 1);
        x = x + w;
        w = -w;
      }
      ctx.drawImage(img, sx, sy, Math.abs(sw), Math.abs(sh), x, y, w, h);
    } else if (rop === 0x42 || rop === 0xff0062 || rop === 0xf00021) {
      ctx.fillStyle = rop === 0x42 ? '#000000' : rop === 0xff0062 ? '#ffffff' : this.dc.brush.color;
      if (rop !== 0xf00021 || !this.dc.brush.none) ctx.fillRect(x, y, w, h);
    }
    ctx.restore();
  }
}

const ansi = new TextDecoder('windows-1252');
const wide = new TextDecoder('utf-16le');
const cut = (s: string) => s.split('\0')[0];

async function playEmf(bytes: Uint8Array, view: DataView, ctx: CanvasRenderingContext2D, w: number, h: number): Promise<number> {
  const i32 = (at: number) => view.getInt32(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  const frame = [i32(24), i32(28), i32(32), i32(36)];
  const device = [i32(72), i32(76)];
  const mm = [i32(80), i32(84)];
  // The frame is in 1/100 mm; drawing happens in pixels of the reference screen
  const kx = device[0] / (mm[0] * 100 || 1);
  const ky = device[1] / (mm[1] * 100 || 1);
  let box = [frame[0] * kx, frame[1] * ky, frame[2] * kx, frame[3] * ky];
  if (!(box[2] - box[0] > 0) || !(box[3] - box[1] > 0)) box = [i32(8), i32(12), i32(16) + 1, i32(20) + 1];
  const base = new DOMMatrix([w / (box[2] - box[0] || 1), 0, 0, h / (box[3] - box[1] || 1), 0, 0]).translate(-box[0], -box[1]);
  const pl = new Player(ctx, base, true);
  let drawn = 0;
  let at = u32(4);
  while (at + 8 <= bytes.length) {
    const type = u32(at);
    const size = u32(at + 4);
    if (size < 8 || at + size > bytes.length || type === 14) break;
    const d = at + 8;
    const { dc } = pl;
    const pts32 = (from: number, n: number): Point[] => Array.from({ length: Math.max(0, Math.min(n, (at + size - from) / 8)) }, (_, k) => [i32(from + k * 8), i32(from + k * 8 + 4)]);
    const pts16 = (from: number, n: number): Point[] => Array.from({ length: Math.max(0, Math.min(n, (at + size - from) / 4)) }, (_, k) => [view.getInt16(from + k * 4, true), view.getInt16(from + k * 4 + 2, true)]);
    const small = type >= 85 && type <= 91;
    const list = () => (small ? pts16(d + 20, u32(d + 16)) : pts32(d + 20, u32(d + 16)));
    const many = () => {
      const count = Math.min(u32(d + 16), 100_000);
      let from = d + 24 + count * 4;
      return Array.from({ length: count }, (_, k) => {
        const n = u32(d + 24 + k * 4);
        const got = small ? pts16(from, n) : pts32(from, n);
        from += n * (small ? 4 : 8);
        return got;
      });
    };
    switch (type) {
      case 9: dc.windowExt = [i32(d), i32(d + 4)]; break;
      case 10: dc.windowOrg = [i32(d), i32(d + 4)]; break;
      case 11: dc.viewExt = [i32(d), i32(d + 4)]; break;
      case 12: dc.viewOrg = [i32(d), i32(d + 4)]; break;
      case 17: dc.mode = u32(d); break;
      case 18: dc.opaque = u32(d) === 2; break;
      case 19: dc.evenOdd = u32(d) !== 2; break;
      case 20: dc.rop = u32(d); break;
      case 22: dc.align = u32(d); break;
      case 24: dc.textColor = hex(u32(d)); break;
      case 25: dc.backColor = hex(u32(d)); break;
      case 27: pl.moveTo(i32(d), i32(d + 4)); break;
      case 30: pl.clipRect(i32(d), i32(d + 4), i32(d + 8), i32(d + 12)); break;
      case 33: pl.save(); break;
      case 34: pl.restore(i32(d)); break;
      case 35: case 36: {
        const m = new DOMMatrix([0, 4, 8, 12, 16, 20].map((o) => view.getFloat32(d + o, true)));
        const mode = type === 35 ? 4 : u32(d + 24);
        dc.world = mode === 1 ? new DOMMatrix() : mode === 2 ? dc.world.multiply(m) : mode === 3 ? m.multiply(dc.world) : m;
        break;
      }
      case 37: pl.select(u32(d)); break;
      case 38: pl.create({ kind: 'pen', color: hex(u32(d + 20)), width: i32(d + 8), dash: DASH[u32(d + 4) & 15] || [], none: (u32(d + 4) & 15) === 5 }, u32(d)); break;
      case 95: pl.create({ kind: 'pen', color: hex(u32(d + 32)), width: u32(d + 24), dash: DASH[u32(d + 20) & 15] || [], none: (u32(d + 20) & 15) === 5 }, u32(d)); break;
      case 39: pl.create({ kind: 'brush', color: hex(u32(d + 8)), none: u32(d + 4) === 1 }, u32(d)); break;
      case 93: case 94: {
        const img = await openDib(bytes, at + u32(d + 8), u32(d + 12), at + u32(d + 16), u32(d + 20));
        pl.create({ kind: 'brush', color: '#808080', none: false, ...(img ? { pattern: img } : {}) }, u32(d));
        break;
      }
      case 40: pl.remove(u32(d)); break;
      case 82: {
        const f = d + 4;
        const family = cut(wide.decode(bytes.subarray(f + 28, f + 92)));
        pl.create({ kind: 'font', height: i32(f), angle: i32(f + 8), bold: i32(f + 16) >= 600, italic: bytes[f + 20] !== 0, underline: bytes[f + 21] !== 0, strike: bytes[f + 22] !== 0, symbol: bytes[f + 23] === 2, family }, u32(d));
        break;
      }
      case 2: case 85: pl.begin(); pl.curve(list()); pl.paint(false, true); drawn++; break;
      case 3: case 86: pl.begin(); pl.trace(list(), true); pl.paint(true, true); drawn++; break;
      case 4: case 87: pl.begin(); pl.trace(list(), false); pl.paint(false, true); drawn++; break;
      case 5: case 88: pl.continue(list(), true); drawn++; break;
      case 6: case 89: pl.continue(list()); drawn++; break;
      case 7: case 90: pl.begin(); many().forEach((p) => pl.trace(p, false)); pl.paint(false, true); drawn++; break;
      case 8: case 91: pl.begin(); many().forEach((p) => pl.trace(p, true)); pl.paint(true, true); drawn++; break;
      case 54: pl.continue([[i32(d), i32(d + 4)]]); drawn++; break;
      case 42: pl.ellipse(i32(d), i32(d + 4), i32(d + 8), i32(d + 12)); drawn++; break;
      case 43: case 44: {
        const [l, t, r, b] = [i32(d), i32(d + 4), i32(d + 8), i32(d + 12)];
        pl.begin();
        pl.trace([[l, t], [r, t], [r, b], [l, b]], true);
        pl.paint(true, true);
        drawn++;
        break;
      }
      case 45: case 46: case 47: pl.arc(i32(d), i32(d + 4), i32(d + 8), i32(d + 12), i32(d + 16), i32(d + 20), i32(d + 24), i32(d + 28), type === 45 ? 'arc' : type === 46 ? 'chord' : 'pie'); drawn++; break;
      case 59: pl.openPath(); break;
      case 60: pl.endPath(); break;
      case 61: pl.closeFigure(); break;
      case 62: pl.paint(true, false, true); drawn++; break;
      case 63: pl.paint(true, true, true); drawn++; break;
      case 64: pl.paint(false, true, true); drawn++; break;
      case 67: if (u32(d) === 5) pl.unclip(); pl.clipPath(); break;
      case 75: {
        const length = u32(d);
        if (u32(d + 4) === 5) pl.unclip();
        const count = length >= 32 ? Math.min(u32(d + 8 + 8), (length - 32) / 16) : 0;
        if (count > 0) pl.clipRects(Array.from({ length: count }, (_, k) => [0, 4, 8, 12].map((o) => i32(d + 8 + 32 + k * 16 + o)) as [number, number, number, number]));
        break;
      }
      case 108: {
        const [x, y, n, flags] = [i32(d), i32(d + 4), u32(d + 8), u32(d + 12)];
        const from = d + 28 + (flags & 0x100 ? 0 : 16);
        const narrow = Boolean(flags & 0x200);
        if (n > 0 && n < 10_000) pl.text(narrow ? ansi.decode(bytes.subarray(from, from + n)) : wide.decode(bytes.subarray(from, from + n * 2)), x, y, []);
        drawn++;
        break;
      }
      case 76: case 77: case 81: case 80: case 114: case 116: {
        const blt = type === 76 || type === 77 || type === 114 || type === 116;
        const [x, y] = [i32(d + 16), i32(d + 20)];
        if (blt) {
          const [bw, bh, rop, sx, sy] = [i32(d + 24), i32(d + 28), u32(d + 32), i32(d + 36), i32(d + 40)];
          const img = u32(d + 80) ? await openDib(bytes, at + u32(d + 76), u32(d + 80), at + u32(d + 84), u32(d + 88)) : null;
          const [sw, sh] = type === 76 ? [bw, bh] : [i32(d + 92), i32(d + 96)];
          pl.picture(img, x, y, bw, bh, [sx, sy, sw, sh], type === 114 || type === 116 ? 0 : rop, type === 114 ? ((rop >> 16) & 255) / 255 : 1);
        } else {
          const [sx, sy, sw, sh] = [i32(d + 24), i32(d + 28), i32(d + 32), i32(d + 36)];
          const img = await openDib(bytes, at + u32(d + 40), u32(d + 44), at + u32(d + 48), u32(d + 52));
          const [bw, bh] = type === 81 ? [i32(d + 64), i32(d + 68)] : [sw, sh];
          pl.picture(img, x, y, bw, bh, [sx, sy, sw, sh], type === 81 ? u32(d + 60) : 0);
        }
        drawn++;
        break;
      }
      case 83: case 84: {
        const n = u32(d + 36);
        const flags = u32(d + 44);
        const from = at + u32(d + 40);
        if (n > 0 && from + n * (type === 84 ? 2 : 1) <= bytes.length && !(flags & 0x10)) {
          const s = type === 84 ? wide.decode(bytes.subarray(from, from + n * 2)) : ansi.decode(bytes.subarray(from, from + n));
          const step = at + u32(d + 64);
          const pair = flags & 0x2000 ? 2 : 1;
          const dx = u32(d + 64) && step + n * 4 * pair <= at + size ? Array.from({ length: n }, (_, k) => i32(step + k * 4 * pair)) : [];
          pl.text(s, i32(d + 28), i32(d + 32), dx, flags & 6 ? [i32(d + 48), i32(d + 52), i32(d + 56), i32(d + 60)] : undefined, Boolean(flags & 2));
          drawn++;
        }
        break;
      }
    }
    at += size;
  }
  return drawn;
}

async function playWmf(bytes: Uint8Array, view: DataView, start: number, box: [number, number, number, number] | null, ctx: CanvasRenderingContext2D, w: number, h: number, room?: [number, number, number, number]): Promise<number> {
  const i16 = (at: number) => view.getInt16(at, true);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  // Older files leave their size out; it is then the first window the drawing sets
  let at = start + u16(start + 2) * 2;
  const first = at;
  const guessed = !box;
  if (!box) {
    let org: Point = [0, 0];
    for (let q = at; q + 6 <= bytes.length; ) {
      const size = u32(q) * 2;
      const fn = u16(q + 4);
      if (size < 6 || fn === 0) break;
      if (fn === 0x20b) org = [i16(q + 8), i16(q + 6)];
      if (fn === 0x20c) {
        box = [org[0], org[1], org[0] + i16(q + 8), org[1] + i16(q + 6)];
        break;
      }
      q += size;
    }
    if (!box) return 0;
  }
  // `room` is where the drawing falls inside the unit square, once a first run has measured it
  const base = room ? new DOMMatrix([w / (room[2] - room[0]), 0, 0, h / (room[3] - room[1]), 0, 0]).translate(-room[0], -room[1]) : new DOMMatrix([w, 0, 0, h, 0, 0]);
  const pl = new Player(ctx, base, false);
  pl.dc.windowOrg = [box[0], box[1]];
  pl.dc.windowExt = [box[2] - box[0] || 1, box[3] - box[1] || 1];
  let drawn = 0;
  at = first;
  while (at + 6 <= bytes.length) {
    const size = u32(at) * 2;
    const fn = u16(at + 4);
    if (size < 6 || fn === 0 || at + size > bytes.length + 2) break;
    const d = at + 6;
    const { dc } = pl;
    const list = (from: number, n: number): Point[] => Array.from({ length: Math.max(0, Math.min(n, Math.floor((bytes.length - from) / 4))) }, (_, k) => [i16(from + k * 4), i16(from + k * 4 + 2)]);
    switch (fn) {
      case 0x20b: dc.windowOrg = [i16(d + 2), i16(d)]; break;
      case 0x20c: dc.windowExt = [i16(d + 2) || 1, i16(d) || 1]; break;
      case 0x102: dc.opaque = u16(d) === 2; break;
      case 0x106: dc.evenOdd = u16(d) !== 2; break;
      case 0x12e: dc.align = u16(d); break;
      case 0x209: dc.textColor = hex(u32(d)); break;
      case 0x201: dc.backColor = hex(u32(d)); break;
      case 0x1e: pl.save(); break;
      case 0x127: pl.restore(i16(d)); break;
      case 0x12d: pl.select(u16(d)); break;
      case 0x1f0: pl.remove(u16(d)); break;
      case 0x2fa: pl.create({ kind: 'pen', color: hex(u32(d + 6)), width: i16(d + 2), dash: DASH[u16(d) & 15] || [], none: (u16(d) & 15) === 5 }); break;
      case 0x2fc: pl.create({ kind: 'brush', color: hex(u32(d + 2)), none: u16(d) === 1 }); break;
      case 0x2fb: {
        const name = cut(ansi.decode(bytes.subarray(d + 18, at + size)));
        pl.create({ kind: 'font', height: i16(d), angle: i16(d + 4), bold: i16(d + 8) >= 600, italic: bytes[d + 10] !== 0, underline: bytes[d + 11] !== 0, strike: bytes[d + 12] !== 0, symbol: bytes[d + 13] === 2, family: name });
        break;
      }
      case 0x142: {
        const img = size > 14 ? await openDib(bytes, d + 4, dibHeader(view, d + 4), d + 4 + dibHeader(view, d + 4), size) : null;
        pl.create({ kind: 'brush', color: '#808080', none: false, ...(img ? { pattern: img } : {}) });
        break;
      }
      case 0xf7: case 0x1f9: case 0x6ff: pl.create({ kind: 'other' }); break;
      case 0x214: pl.moveTo(i16(d + 2), i16(d)); break;
      case 0x213: pl.continue([[i16(d + 2), i16(d)]]); drawn++; break;
      case 0x324: pl.begin(); pl.trace(list(d + 2, u16(d)), true); pl.paint(true, true); drawn++; break;
      case 0x325: pl.begin(); pl.trace(list(d + 2, u16(d)), false); pl.paint(false, true); drawn++; break;
      case 0x538: {
        const n = u16(d);
        let from = d + 2 + n * 2;
        pl.begin();
        for (let k = 0; k < n; k++) {
          const c = u16(d + 2 + k * 2);
          pl.trace(list(from, c), true);
          from += c * 4;
        }
        pl.paint(true, true);
        drawn++;
        break;
      }
      case 0x41b: case 0x61c: {
        const o = fn === 0x61c ? 4 : 0;
        const [b, r, t, l] = [i16(d + o), i16(d + o + 2), i16(d + o + 4), i16(d + o + 6)];
        pl.begin();
        pl.trace([[l, t], [r, t], [r, b], [l, b]], true);
        pl.paint(true, true);
        drawn++;
        break;
      }
      case 0x418: pl.ellipse(i16(d + 6), i16(d + 4), i16(d + 2), i16(d)); drawn++; break;
      case 0x817: case 0x830: case 0x81a: pl.arc(i16(d + 14), i16(d + 12), i16(d + 10), i16(d + 8), i16(d + 6), i16(d + 4), i16(d + 2), i16(d), fn === 0x817 ? 'arc' : fn === 0x830 ? 'chord' : 'pie'); drawn++; break;
      case 0x104: dc.rop = u16(d); break;
      case 0x416: pl.clipRect(i16(d + 6), i16(d + 4), i16(d + 2), i16(d)); break;
      case 0x521: {
        const n = i16(d);
        const from = d + 2 + n + (n & 1);
        pl.text(ansi.decode(bytes.subarray(d + 2, d + 2 + n)), i16(from + 2), i16(from), []);
        drawn++;
        break;
      }
      case 0xa32: {
        const [y, x, n, flags] = [i16(d), i16(d + 2), i16(d + 4), u16(d + 6)];
        const from = d + 8 + (flags & 6 ? 8 : 0);
        const step = from + n + (n & 1);
        const dx = step + n * 2 <= at + size ? Array.from({ length: n }, (_, k) => i16(step + k * 2)) : [];
        const raw = bytes.subarray(from, from + n);
        const s = dc.font.symbol ? Array.from(raw, (c) => String.fromCharCode(c >= 0x80 || /wingdings|webdings|symbol/i.test(dc.font.family) ? 0xf000 + c : c)).join('') : ansi.decode(raw);
        pl.text(s, x, y, dx, flags & 6 ? [i16(d + 8), i16(d + 10), i16(d + 12), i16(d + 14)] : undefined, Boolean(flags & 2));
        drawn++;
        break;
      }
      case 0xf43: case 0xb41: case 0x940: case 0x61d: {
        if (fn === 0x61d) {
          pl.picture(null, i16(d + 10), i16(d + 8), i16(d + 6), i16(d + 4), [0, 0, 0, 0], u32(d));
          break;
        }
        const usage = fn === 0xf43 ? 2 : 0;
        const o = d + 4 + usage;
        const sized = fn !== 0x940;
        const [sh, sw] = sized ? [i16(o), i16(o + 2)] : [0, 0];
        const q = sized ? o + 4 : o;
        const [sy, sx, dh, dw, dy, dxx] = [i16(q), i16(q + 2), i16(q + 4), i16(q + 6), i16(q + 8), i16(q + 10)];
        const dib = q + 12;
        const head = dibHeader(view, dib);
        const img = await openDib(bytes, dib, head, dib + head, at + size - dib - head);
        pl.picture(img, dxx, dy, dw, dh, [sx, sy, sw, sh], u32(d));
        drawn++;
        break;
      }
    }
    at += size;
  }
  if (guessed && !room && drawn > 0) {
    const [l, t, r, b] = pl.seen.map((v, i) => v / (i % 2 ? h : w)) as [number, number, number, number];
    // The window was set in steps, so the drawing is larger than its first size: draw it again to fit
    if (r - l > 0 && b - t > 0 && (l < -0.05 || t < -0.05 || r > 1.05 || b > 1.05)) {
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      ctx.reset?.();
      ctx.clearRect(0, 0, w, h);
      return playWmf(bytes, view, start, null, ctx, w, h, [Math.min(0, l), Math.min(0, t), Math.max(r, l + 0.01), Math.max(b, t + 0.01)]);
    }
  }
  return drawn;
}

/** Draw a WMF or EMF file for a given size on paper. Null when the file is something else or holds nothing to draw. */
export async function openMetafile(bytes: Uint8Array, size: [number, number]): Promise<HTMLCanvasElement | null> {
  if (bytes.length < 40) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const enhanced = view.getUint32(0, true) === 1 && view.getUint32(40, true) === 0x464d4520;
  const placeable = view.getUint32(0, true) === 0x9ac6cdd7;
  const plain = view.getUint16(0, true) <= 2 && view.getUint16(2, true) === 9;
  if (!enhanced && !placeable && !plain) return null;
  const k = Math.min(4, 4000 / Math.max(size[0], size[1], 1));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(2, Math.round(size[0] * k));
  canvas.height = Math.max(2, Math.round(size[1] * k));
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;
  const box = placeable ? ([6, 8, 10, 12].map((o) => view.getInt16(o, true)) as [number, number, number, number]) : null;
  const drawn = enhanced ? await playEmf(bytes, view, ctx, canvas.width, canvas.height) : await playWmf(bytes, view, placeable ? 22 : 0, box, ctx, canvas.width, canvas.height);
  return drawn > 0 ? canvas : null;
}

/** Uncompressed, PackBits, LZW and Deflate TIFF pictures in grey, palette or RGB colours. */
export async function openTiff(bytes: Uint8Array): Promise<HTMLCanvasElement | null> {
  const little = bytes[0] === 0x49 && bytes[1] === 0x49 && bytes[2] === 42;
  const big = bytes[0] === 0x4d && bytes[1] === 0x4d && bytes[3] === 42;
  if (!little && !big) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length);
  const dir = view.getUint32(4, little);
  const tags = new Map<number, number[]>();
  for (let i = 0; i < view.getUint16(dir, little); i++) {
    const e = dir + 2 + i * 12;
    const type = view.getUint16(e + 2, little);
    const count = view.getUint32(e + 4, little);
    const each = type === 3 ? 2 : type === 4 ? 4 : 1;
    if (type > 4 || count > 2_000_000) continue;
    const from = each * count > 4 ? view.getUint32(e + 8, little) : e + 8;
    tags.set(view.getUint16(e, little), Array.from({ length: count }, (_, k) => (each === 2 ? view.getUint16(from + k * 2, little) : each === 4 ? view.getUint32(from + k * 4, little) : bytes[from + k])));
  }
  const tag = (id: number, d = 0) => tags.get(id)?.[0] ?? d;
  const [w, h, depth, packing, photo, samples, rows] = [tag(256), tag(257), tag(258, 1), tag(259, 1), tag(262), tag(277, 1), tag(278, tag(257))];
  if (!w || !h || w * h > 60_000_000 || tag(284, 1) !== 1 || tags.has(322) || !/^(1|5|8|32773|32946)$/.test(String(packing)) || !/^(1|4|8|16)$/.test(String(depth)) || photo > 3) return null;
  const stride = Math.ceil((w * depth * samples) / 8);
  const data = new Uint8Array(stride * h);
  const [starts, lengths] = [tags.get(273) || [], tags.get(279) || []];
  for (let s = 0; s < starts.length; s++) {
    const raw = bytes.subarray(starts[s], starts[s] + (lengths[s] || bytes.length));
    const size = Math.min(rows, h - s * rows) * stride;
    const got = packing === 1 ? raw : packing === 32773 ? packBits(raw, size) : packing === 5 ? lzw(raw, size) : await inflate(raw);
    data.set(got.subarray(0, Math.max(0, Math.min(size, data.length - s * rows * stride))), s * rows * stride);
  }
  const step = depth === 16 ? 2 : 1;
  const wide16 = depth === 16 ? (little ? 1 : 0) : 0;
  if (tag(317, 1) === 2 && depth === 8) for (let y = 0; y < h; y++) for (let x = samples; x < stride; x++) data[y * stride + x] = (data[y * stride + x] + data[y * stride + x - samples]) & 255;
  const map = tags.get(320) || [];
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;
  const out = ctx.createImageData(w, h);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const o = (y * w + x) * 4;
      const at = (c: number) => (depth >= 8 ? data[y * stride + (x * samples + c) * step + wide16] : (data[y * stride + ((x * depth) >> 3)] >> (8 - depth - ((x * depth) & 7))) & ((1 << depth) - 1));
      const v = at(0);
      if (photo === 2) out.data.set([v, at(1), at(2), samples > 3 ? at(3) : 255], o);
      else if (photo === 3) {
        const n = map.length / 3;
        out.data.set([map[v] >> 8, map[n + v] >> 8, map[2 * n + v] >> 8, 255], o);
      } else {
        const grey = depth < 8 ? (v * 255) / ((1 << depth) - 1) : v;
        const g = photo === 0 ? 255 - grey : grey;
        out.data.set([g, g, g, 255], o);
      }
    }
  }
  ctx.putImageData(out, 0, 0);
  return canvas;
}

function packBits(raw: Uint8Array, size: number): Uint8Array {
  const out = new Uint8Array(size);
  let o = 0;
  for (let i = 0; i < raw.length && o < size; ) {
    const n = (raw[i++] << 24) >> 24;
    if (n >= 0) {
      out.set(raw.subarray(i, Math.min(i + n + 1, i + size - o)), o);
      i += n + 1;
      o += n + 1;
    } else if (n !== -128) {
      out.fill(raw[i++], o, o + 1 - n);
      o += 1 - n;
    }
  }
  return out;
}

function lzw(raw: Uint8Array, size: number): Uint8Array {
  const out = new Uint8Array(size);
  let table: Uint8Array[] = [];
  const reset = () => {
    table = Array.from({ length: 258 }, (_, i) => Uint8Array.of(i & 255));
  };
  reset();
  let [o, bit, width] = [0, 0, 9];
  let prev: Uint8Array | null = null;
  while (o < size && bit + width <= raw.length * 8) {
    let code = 0;
    for (let k = 0; k < width; k++, bit++) code = (code << 1) | ((raw[bit >> 3] >> (7 - (bit & 7))) & 1);
    if (code === 257) break;
    if (code === 256) {
      reset();
      width = 9;
      prev = null;
      continue;
    }
    const entry: Uint8Array = table[code] || (prev ? Uint8Array.of(...prev, prev[0]) : new Uint8Array());
    out.set(entry.subarray(0, size - o), o);
    o += entry.length;
    if (prev) table.push(Uint8Array.of(...prev, entry[0]));
    prev = entry;
    width = table.length >= 2047 ? 12 : table.length >= 1023 ? 11 : table.length >= 511 ? 10 : 9;
  }
  return out;
}

async function inflate(raw: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([raw as BlobPart]).stream().pipeThrough(new DecompressionStream('deflate'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
