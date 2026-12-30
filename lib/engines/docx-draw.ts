import { getPdfMake, paintText, type PdfStream } from './docx-fonts';
import type { PageOut } from './docx-layout';
import { spanWidth } from './docx-layout';
import type { Gradient, Matrix, Op, Span } from './docx-types';

/** Writes laid-out pages to a PDF with PDFKit, the drawing library inside pdfmake. */

interface PdfGradient {
  stop(at: number, color: string, alpha?: number): PdfGradient;
}

type Paint = string | PdfGradient;

/** The parts of PDFKit's document that are used here. */
interface PdfDocument extends PdfStream {
  page: { width: number; height: number };
  outline: PdfOutline;
  addPage(options: { size: [number, number]; margin: number }): PdfDocument;
  switchToPage(n: number): void;
  font(file: string): PdfDocument;
  fontSize(size: number): PdfDocument;
  fillColor(color: Paint, alpha?: number): PdfDocument;
  strokeColor(color: Paint, alpha?: number): PdfDocument;
  lineWidth(w: number): PdfDocument;
  dash(length: number | number[], options?: { space?: number }): PdfDocument;
  undash(): PdfDocument;
  text(s: string, x: number, y: number, options: Record<string, unknown>): PdfDocument;
  image(key: string, x: number, y: number, options: Record<string, unknown>): PdfDocument;
  rect(x: number, y: number, w: number, h: number): PdfDocument;
  moveTo(x: number, y: number): PdfDocument;
  lineTo(x: number, y: number): PdfDocument;
  path(d: string): PdfDocument;
  fill(rule?: string): PdfDocument;
  fill(color: Paint): PdfDocument;
  stroke(color?: Paint): PdfDocument;
  fillAndStroke(fill: Paint, stroke: Paint): PdfDocument;
  clip(): PdfDocument;
  opacity(a: number): PdfDocument;
  save(): PdfDocument;
  restore(): PdfDocument;
  transform(a: number, b: number, c: number, d: number, e: number, f: number): PdfDocument;
  linearGradient(x1: number, y1: number, x2: number, y2: number): PdfGradient;
  radialGradient(x1: number, y1: number, r1: number, x2: number, y2: number, r2: number): PdfGradient;
  link(x: number, y: number, w: number, h: number, url: string): PdfDocument;
  goTo(x: number, y: number, w: number, h: number, name: string): PdfDocument;
  addNamedDestination(name: string, ...args: Array<string | number | null>): void;
  addContent(raw: string): PdfDocument;
  markContent(tag: string, options: { actual: string }): PdfDocument;
  endMarkedContent(): PdfDocument;
}

interface PdfOutline {
  addItem(title: string): PdfOutline;
}

export interface PdfInfo {
  title?: string;
  author?: string;
  subject?: string;
  keywords?: string;
}

export async function drawPdf(pages: PageOut[], images: Record<string, string>, info: PdfInfo): Promise<Blob> {
  const pm = getPdfMake();
  // PDF readers look bookmarks up in a sorted list. Plain numbered names keep that order right whatever
  // letters, capitals or underscores the bookmarks have in Word.
  const names = new Map<string, string>();
  const collect = (ops: Op[]) => {
    for (const op of ops) {
      if (op.t === 'dest') { if (!names.has(op.name)) names.set(op.name, `b${String(names.size).padStart(6, '0')}`); }
      else if (op.t === 'at' || op.t === 'group') collect(op.ops);
    }
  };
  pages.forEach((p) => collect(p.ops));

  return new Promise<Blob>((resolve, reject) => {
    const fail = (err: unknown) => reject(new Error(`Could not build the PDF: ${err instanceof Error ? err.message : String(err)}`));
    try {
      const first = pages[0];
      // getStream() runs now and throws here, while getBlob() reports nothing when pdfmake fails. Fonts are
      // passed in directly because pdfmake otherwise only sees its built-in Roboto.
      const doc = pm
        .createPdf(
          { pageSize: { width: first.width, height: first.height }, pageMargins: 0, content: [{ canvas: [] }], info: { ...info, creator: 'FormaKit' } },
          undefined, pm.fonts, pm.vfs,
        )
        .getStream({ bufferPages: true }) as unknown as PdfDocument;
      const chunks: BlobPart[] = [];
      doc.on('data', (chunk) => chunks.push(chunk as unknown as BlobPart));
      doc.on('end', () => resolve(new Blob(chunks, { type: 'application/pdf' })));
      doc.on('error', fail);
      const pen = new Pen(doc, images, names);
      pages.forEach((page, i) => {
        if (i > 0) doc.addPage({ size: [page.width, page.height], margin: 0 });
        pen.draw(page.ops, 0, 0, true);
      });
      doc.end();
    } catch (err) {
      fail(err);
    }
  });
}

class Pen {
  private painted = new Map<string, ReturnType<typeof paintText>>();
  private broken = new Set<string>();
  private levels: Array<{ level: number; item: PdfOutline }> = [];
  private made = new Set<string>();

  constructor(private doc: PdfDocument, private images: Record<string, string>, private names: Map<string, string>) {}

  /** `flat` is false inside a rotated or scaled group, where links and bookmarks have no simple place. */
  draw(ops: Op[], x: number, y: number, flat: boolean): void {
    const { doc } = this;
    for (const op of ops) {
      switch (op.t) {
        case 'at':
          this.draw(op.ops, x + op.x, y + op.y, flat);
          break;
        case 'text':
          this.text(op.s, op.f, x + op.x, y + op.y, op.outline);
          break;
        case 'rect':
          doc.rect(x + op.x, y + op.y, op.w, op.h).fill(op.fill);
          break;
        case 'line':
          this.line(op, x, y);
          break;
        case 'path':
          this.path(op, x, y);
          break;
        case 'image':
          this.image(op.key, x + op.x, y + op.y, op.w, op.h, op.alpha);
          break;
        case 'group':
          doc.save();
          doc.transform(op.m[0], op.m[1], op.m[2], op.m[3], x + op.m[4], y + op.m[5]);
          if (op.clip) doc.path(op.clip).clip();
          this.draw(op.ops, 0, 0, false);
          doc.restore();
          break;
        case 'link':
          if (!flat) break;
          if (!op.url.startsWith('#')) doc.link(x + op.x, y + op.y, op.w, op.h, op.url);
          else if (this.names.has(op.url.slice(1))) doc.goTo(x + op.x, y + op.y, op.w, op.h, this.names.get(op.url.slice(1))!);
          break;
        case 'dest':
          if (!flat || this.made.has(op.name)) break;
          this.made.add(op.name);
          doc.addNamedDestination(this.names.get(op.name)!, 'XYZ', x, doc.page.height - (y + op.y), null);
          break;
        case 'heading':
          this.heading(op.text, op.level);
          break;
      }
    }
  }

  private heading(text: string, level: number): void {
    while (this.levels.length > 0 && this.levels[this.levels.length - 1].level >= level) this.levels.pop();
    const parent = this.levels[this.levels.length - 1]?.item || this.doc.outline;
    this.levels.push({ level, item: parent.addItem(text) });
  }

  private text(s: string, f: Span, x: number, y: number, outline?: number): void {
    const { doc } = this;
    if (!s.trim() && !f.link) return;
    const pm = getPdfMake();
    const width = f.link || f.painted ? spanWidth(s, f) : 0;
    if (f.link) {
      const op: Op = { t: 'link', x, y: y - f.ascent, w: width, h: f.ascent + f.descent, url: f.link };
      this.draw([op], 0, 0, true);
    }
    if (f.painted) return this.paint(s, f, x, y, width);
    const files = pm.fonts![f.font];
    doc.font(f.bold ? (f.italic ? files.bolditalics : files.bold) : f.italic ? files.italics : files.normal);
    doc.fontSize(f.size).fillColor(f.color, 1);
    if (outline) doc.lineWidth(outline).strokeColor(f.color, 1);
    const options = { ...(outline ? { fill: false, stroke: true } : {}), lineBreak: false, baseline: 'alphabetic', ...(f.features ? { features: f.features } : {}), ...(f.spacing ? { characterSpacing: f.spacing / f.scale } : {}) };
    // Joined scripts are stored as shapes, so the real letters go with them for copying and searching
    const joined = f.font === 'NotoDevanagari' || f.rtl;
    const write = (px: number, py: number) => (joined ? this.spelled(s, () => doc.text(s, px, py, options)) : doc.text(s, px, py, options));
    if (f.scale === 1) write(x, y);
    else {
      doc.save();
      doc.transform(f.scale, 0, 0, 1, x, y);
      write(0, 0);
      doc.restore();
    }
  }

  /** Attach the real letters to what `draw` writes. PDF readers want that mark inside the text block itself. */
  private spelled(actual: string, draw: () => void): void {
    const { doc } = this;
    const add = doc.addContent;
    doc.addContent = (raw: string) => {
      if (raw === 'ET') doc.endMarkedContent();
      const out = add.call(doc, raw);
      if (raw === 'BT') doc.markContent('Span', { actual });
      return out;
    };
    try {
      draw();
    } finally {
      doc.addContent = add;
    }
  }

  /** Characters without a font: a picture, with the real text attached so that it can still be copied and searched. */
  private paint(s: string, f: Span, x: number, y: number, width: number): void {
    const key = `${f.font}|${f.size}|${f.bold}${f.italic}|${f.color}|${f.scale}|${s}`;
    if (!this.painted.has(key)) this.painted.set(key, paintText(s, f));
    const got = this.painted.get(key);
    if (!got) return;
    const { doc } = this;
    doc.image(got.url, x + got.x, y + got.y, { width: got.w, height: got.h });
    doc.save();
    doc.addContent('3 Tr');
    doc.font(getPdfMake().fonts!.Roboto.normal).fontSize(f.size);
    const dash = 0.56 * f.size;
    doc.transform(Math.max(0.1, width / dash), 0, 0, 1, x, y);
    this.spelled(s, () => doc.text('0', 0, 0, { lineBreak: false, baseline: 'alphabetic' }));
    doc.addContent('0 Tr');
    doc.restore();
  }

  private line(op: Extract<Op, { t: 'line' }>, x: number, y: number): void {
    const { doc } = this;
    doc.lineWidth(op.w).strokeColor(op.color, 1);
    if (op.wave) {
      const step = op.w * 2.5;
      let d = `M${x + op.x1} ${y + op.y1}`;
      for (let at = op.x1, up = true; at < op.x2 - 0.01; at += step, up = !up) {
        d += ` L${x + Math.min(op.x2, at + step)} ${y + op.y1 + (up ? -op.w : op.w)}`;
      }
      doc.path(d).stroke();
      return;
    }
    if (op.dash) doc.dash(op.dash);
    doc.moveTo(x + op.x1, y + op.y1).lineTo(x + op.x2, y + op.y2).stroke();
    if (op.dash) doc.undash();
  }

  private path(op: Extract<Op, { t: 'path' }>, x: number, y: number): void {
    const { doc } = this;
    const m: Matrix = op.m || [1, 0, 0, 1, 0, 0];
    doc.save();
    doc.transform(m[0], m[1], m[2], m[3], x + m[4], y + m[5]);
    const filled = op.fill !== undefined && op.fillAlpha !== 0;
    const lined = Boolean(op.stroke) && (op.w || 0) > 0;
    if (filled) {
      doc.path(op.d);
      if (typeof op.fill === 'string') doc.fillColor(op.fill, op.fillAlpha ?? 1);
      else doc.fillColor(this.gradient(op.fill!, op.box || [100, 100]));
      if (op.evenOdd) doc.fill('even-odd');
      else doc.fill();
    }
    if (lined) {
      doc.path(op.d).lineWidth(op.w!).strokeColor(op.stroke!, op.strokeAlpha ?? 1);
      if (op.dash) doc.dash(op.dash);
      doc.stroke();
      if (op.dash) doc.undash();
    }
    doc.restore();
  }

  private gradient(g: Gradient, [w, h]: [number, number]): PdfGradient {
    const a = (g.angle * Math.PI) / 180;
    const [cx, cy] = [w / 2, h / 2];
    const half = (Math.abs(Math.cos(a)) * w + Math.abs(Math.sin(a)) * h) / 2;
    const out = g.radial
      ? this.doc.radialGradient(cx, cy, 0, cx, cy, Math.hypot(w, h) / 2)
      : this.doc.linearGradient(cx - Math.cos(a) * half, cy - Math.sin(a) * half, cx + Math.cos(a) * half, cy + Math.sin(a) * half);
    for (const s of g.stops) out.stop(s.at, s.color, s.alpha);
    return out;
  }

  private image(key: string, x: number, y: number, w: number, h: number, alpha?: number): void {
    const { doc } = this;
    const url = this.images[key];
    if (!url || this.broken.has(key) || w <= 0 || h <= 0) return;
    if (alpha !== undefined) doc.save().opacity(alpha);
    try {
      doc.image(url, x, y, { width: w, height: h, ignoreOrientation: true });
    } catch {
      this.broken.add(key);
    }
    if (alpha !== undefined) doc.restore();
  }
}

