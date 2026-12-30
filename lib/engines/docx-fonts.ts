import pdfMake from 'pdfmake/build/pdfmake';
import pdfFonts from 'pdfmake/build/vfs_fonts';
import { FONT_COVERAGE } from './docx-font-coverage';
import type { Span } from './docx-types';

/**
 * Fonts for the offline Word to PDF draft.
 *
 * Word documents name fonts such as Calibri or Times New Roman that browsers may not embed. Free fonts with
 * the same letter widths are served from /fonts/docx/ and fetched only when a document needs them, so lines
 * and pages break where Word breaks them. Nothing is ever uploaded.
 */

export interface CustomFontFiles {
  normal: string;
  bold?: string;
  italics?: string;
  bolditalics?: string;
}

export interface PdfStream {
  on(event: 'data', cb: (chunk: Uint8Array) => void): void;
  on(event: 'end', cb: () => void): void;
  on(event: 'error', cb: (err: unknown) => void): void;
  end(): void;
}

type FontVariants = { normal: string; bold: string; italics: string; bolditalics: string };

export type PdfMakeInstance = {
  vfs?: Record<string, string>;
  fonts?: Record<string, FontVariants>;
  createPdf: (
    docDefinition: Record<string, unknown>,
    tableLayouts: undefined,
    fonts: PdfMakeInstance['fonts'],
    vfs: PdfMakeInstance['vfs'],
  ) => { getStream: (options?: { bufferPages: boolean }) => PdfStream };
};

const FONT_DIR = '/fonts/docx/';
export const FALLBACK_FAMILY = 'Roboto';

/** Text that none of the bundled fonts can draw, such as emoji or Chinese. The browser paints it instead. */
export const PAINTED = 'painted';

/** Bundled families: file names, and the room Word's single line spacing gives above and below the baseline. */
const FAMILIES: Record<string, { files: FontVariants; ascent: number; descent: number }> = {
  Carlito: {
    files: { normal: 'Carlito-Regular.ttf', bold: 'Carlito-Bold.ttf', italics: 'Carlito-Italic.ttf', bolditalics: 'Carlito-BoldItalic.ttf' },
    ascent: 0.9521,
    descent: 0.2686,
  },
  Caladea: {
    files: { normal: 'Caladea-Regular.ttf', bold: 'Caladea-Bold.ttf', italics: 'Caladea-Italic.ttf', bolditalics: 'Caladea-BoldItalic.ttf' },
    ascent: 0.95,
    descent: 0.222,
  },
  LiberationSans: {
    files: { normal: 'LiberationSans-Regular.ttf', bold: 'LiberationSans-Bold.ttf', italics: 'LiberationSans-Italic.ttf', bolditalics: 'LiberationSans-BoldItalic.ttf' },
    ascent: 0.938,
    descent: 0.2119,
  },
  LiberationSerif: {
    files: { normal: 'LiberationSerif-Regular.ttf', bold: 'LiberationSerif-Bold.ttf', italics: 'LiberationSerif-Italic.ttf', bolditalics: 'LiberationSerif-BoldItalic.ttf' },
    ascent: 0.9336,
    descent: 0.2163,
  },
  LiberationMono: {
    files: { normal: 'LiberationMono-Regular.ttf', bold: 'LiberationMono-Bold.ttf', italics: 'LiberationMono-Regular.ttf', bolditalics: 'LiberationMono-Bold.ttf' },
    ascent: 0.8325,
    descent: 0.3003,
  },
  NotoDevanagari: {
    files: { normal: 'NotoSansDevanagari-Regular.ttf', bold: 'NotoSansDevanagari-Bold.ttf', italics: 'NotoSansDevanagari-Regular.ttf', bolditalics: 'NotoSansDevanagari-Bold.ttf' },
    ascent: 0.896,
    descent: 0.408,
  },
  DejaVu: {
    files: { normal: 'DejaVuSans.ttf', bold: 'DejaVuSans.ttf', italics: 'DejaVuSans.ttf', bolditalics: 'DejaVuSans.ttf' },
    ascent: 0.9282,
    descent: 0.2358,
  },
};

const customFonts = new Set<string>();
const loads = new Map<string, Promise<boolean>>();
let measureCtx: CanvasRenderingContext2D | null = null;
const widths = new Map<string, number>();

export function getPdfMake(): PdfMakeInstance {
  const pm = pdfMake as unknown as PdfMakeInstance;
  if (!pm.vfs || Object.keys(pm.vfs).length === 0) {
    const mod = pdfFonts as unknown as Record<string, unknown>;
    const def = (mod?.default as Record<string, unknown>) || mod;
    const vfs =
      ((def?.pdfMake as Record<string, unknown>)?.vfs as Record<string, string> | undefined) ||
      (def?.vfs as Record<string, string> | undefined) ||
      (def as Record<string, string>);
    if (vfs && typeof vfs === 'object') pm.vfs = { ...vfs };
  }
  if (!pm.fonts) {
    pm.fonts = {
      Roboto: {
        normal: 'Roboto-Regular.ttf',
        bold: 'Roboto-Medium.ttf',
        italics: 'Roboto-Italic.ttf',
        bolditalics: 'Roboto-MediumItalic.ttf',
      },
    };
    for (const [name, def] of Object.entries(FAMILIES)) pm.fonts[name] = { ...def.files };
  }
  return pm;
}

/**
 * Register a custom TTF font family in pdfmake's VFS.
 * Pass base64-encoded TTF strings in `vfsEntries` keyed by filename.
 */
export function registerPdfMakeCustomFont(
  familyName: string,
  files: CustomFontFiles,
  vfsEntries: Record<string, string>,
): void {
  const pm = getPdfMake();
  pm.vfs = { ...(pm.vfs || {}), ...vfsEntries };
  pm.fonts = {
    ...(pm.fonts || {}),
    [familyName]: {
      normal: files.normal,
      bold: files.bold || files.normal,
      italics: files.italics || files.normal,
      bolditalics: files.bolditalics || files.bold || files.normal,
    },
  };
  customFonts.add(familyName);
}

export function isCustomFontRegistered(familyName: string | undefined): familyName is string {
  return Boolean(familyName && customFonts.has(familyName));
}

function arrayBufferToBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  const chunks: string[] = [];
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    chunks.push(String.fromCharCode(...bytes.subarray(i, i + step)));
  }
  return btoa(chunks.join(''));
}

/** Optional runtime loader for self-hosted TTF fonts. */
export async function loadCustomFontFromUrl(familyName: string, urls: CustomFontFiles): Promise<void> {
  if (customFonts.has(familyName)) return;
  const entries: Record<string, string> = {};
  const mapped: CustomFontFiles = { normal: `${familyName}-Regular.ttf` };

  const loadOne = async (url: string, vfsKey: string) => {
    const res = await fetch(url);
    if (!res.ok) throw new Error(`Failed to load font "${vfsKey}" (${res.status}).`);
    entries[vfsKey] = arrayBufferToBase64(await res.arrayBuffer());
  };

  await loadOne(urls.normal, mapped.normal);
  if (urls.bold) {
    mapped.bold = `${familyName}-Bold.ttf`;
    await loadOne(urls.bold, mapped.bold);
  }
  if (urls.italics) {
    mapped.italics = `${familyName}-Italic.ttf`;
    await loadOne(urls.italics, mapped.italics);
  }
  if (urls.bolditalics) {
    mapped.bolditalics = `${familyName}-BoldItalic.ttf`;
    await loadOne(urls.bolditalics, mapped.bolditalics);
  }
  registerPdfMakeCustomFont(familyName, mapped, entries);
}

/** Windows fonts that cannot be bundled: how much wider they run than the stand-in, and their line height. */
const LOOKALIKES: Array<[RegExp, { stretch?: number; ascent?: number; descent?: number }]> = [
  [/arial narrow|liberation sans narrow/, { stretch: 0.82, ascent: 0.936, descent: 0.212 }],
  [/verdana/, { stretch: 1.15, ascent: 1.005, descent: 0.21 }],
  [/tahoma/, { ascent: 1, descent: 0.207 }],
  [/segoe ui/, { ascent: 1.079, descent: 0.251 }],
  [/trebuchet/, { stretch: 1.03, ascent: 0.939, descent: 0.222 }],
  [/century gothic/, { stretch: 1.08, ascent: 1.006, descent: 0.22 }],
  [/comic sans/, { stretch: 1.05, ascent: 1.102, descent: 0.291 }],
  [/georgia/, { stretch: 1.12, ascent: 0.917, descent: 0.219 }],
  [/book antiqua|palatino/, { stretch: 1.1, ascent: 0.97, descent: 0.28 }],
  [/garamond/, { stretch: 0.94, ascent: 0.862, descent: 0.263 }],
];

export interface FontMetrics {
  family: string;
  stretch: number;
  ascent: number;
  descent: number;
}

/** The bundled family for a Word font, with the width and line height that make lines and pages end where Word ends them. */
export function fontMetrics(name: string | undefined, family = mapWordFont(name)): FontMetrics {
  const base = FAMILIES[family] || { ascent: 0.9277, descent: 0.2441 };
  const n = (name || '').toLowerCase();
  const like = LOOKALIKES.find(([re]) => re.test(n))?.[1];
  return { family, stretch: like?.stretch ?? 1, ascent: like?.ascent ?? base.ascent, descent: like?.descent ?? base.descent };
}

/** Pick the bundled family whose shapes and letter widths are closest to a Word font name. */
export function mapWordFont(name: string | undefined): string {
  const n = (name || '').toLowerCase();
  if (!n) return 'LiberationSerif';
  if (/courier|consolas|mono|lucida console|menlo/.test(n)) return 'LiberationMono';
  if (/cambria|caladea/.test(n)) return 'Caladea';
  if (/calibri|carlito|aptos|candara|corbel/.test(n)) return 'Carlito';
  if (/times|georgia|garamond|palatino|antiqua|bookman|century|serif(?! ?sans)|roman|baskerville|didot|constantia|minion/.test(n) && !/sans/.test(n)) {
    return 'LiberationSerif';
  }
  return 'LiberationSans';
}

/** Old Nepali fonts store Nepali as Latin letters, so the text is unreadable without the original font. */
export function isLegacyNepaliFont(name: string | undefined): boolean {
  return /preeti|kantipur|sagarmatha|himal|pcs nepali|himalb|navjeevan|ganess|fontasy|aakriti|shangrila/i.test(name || '');
}

function covers(family: string, cp: number): boolean {
  if (cp <= 0x17f) return family !== 'NotoDevanagari';
  const r = FONT_COVERAGE[family];
  if (!r) return false;
  let lo = 0;
  let hi = r.length / 2 - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (cp < r[mid * 2]) hi = mid - 1;
    else if (cp > r[mid * 2 + 1]) lo = mid + 1;
    else return true;
  }
  return false;
}

function isDevanagari(cp: number): boolean {
  return (cp >= 0x0900 && cp <= 0x097f) || (cp >= 0xa8e0 && cp <= 0xa8ff) || (cp >= 0x1cd0 && cp <= 0x1cff);
}

function isJoiner(cp: number): boolean {
  return cp === 0x200c || cp === 0x200d || (cp >= 0xfe00 && cp <= 0xfe0f);
}

/** Split text into pieces that one font can draw. `missing` counts characters that no bundled font has. */
export function segmentByFont(text: string, family: string): { parts: Array<{ text: string; family: string }>; missing: number } {
  const parts: Array<{ text: string; family: string }> = [];
  let missing = 0;
  const chars = Array.from(text);
  let joined = false;
  chars.forEach((ch, i) => {
    const cp = ch.codePointAt(0)!;
    const last = parts[parts.length - 1];
    if (cp === 0x20 || cp === 0x0a || cp === 0x200b) {
      if (last && last.family !== PAINTED) last.text += ch;
      else parts.push({ text: ch, family });
      return;
    }
    if (isJoiner(cp) || cp === 0x20e3) {
      // Variation selectors and joiners only matter to colour emoji and to Devanagari
      if (last && (last.family === PAINTED || last.family === 'NotoDevanagari')) last.text += ch;
      joined = cp === 0x200d && last?.family === PAINTED;
      return;
    }
    let fam = family;
    if (joined || chars[i + 1] === '\ufe0f' || (cp > 0x2000 && /\p{Emoji_Presentation}|\p{Emoji_Modifier}/u.test(ch))) fam = PAINTED;
    else if (isDevanagari(cp)) fam = 'NotoDevanagari';
    else if (/\p{M}/u.test(ch) && last && (last.family === PAINTED || covers(last.family, cp))) fam = last.family;
    else if (!covers(family, cp)) {
      if (covers('DejaVu', cp)) fam = 'DejaVu';
      else {
        fam = PAINTED;
        missing += 1;
      }
    }
    joined = false;
    if (last && last.family === fam) last.text += ch;
    else parts.push({ text: ch, family: fam });
  });
  return { parts, missing };
}

const paintFont = (span: Span, px: number) =>
  `${span.italic ? 'italic ' : ''}${span.bold ? 'bold ' : ''}${px}px "${span.font.replace(/["\\]/g, '')}", "Segoe UI Emoji", "Noto Color Emoji", sans-serif`;

/** Width of text that the browser will paint, in points. */
export function measurePainted(text: string, span: Span): number {
  if (!measureCtx) measureCtx = document.createElement('canvas').getContext('2d');
  if (!measureCtx) return text.length * span.size;
  const key = `${span.font}|${span.bold}${span.italic}|${text}`;
  let em = widths.get(key);
  if (em === undefined) {
    if ('letterSpacing' in measureCtx) measureCtx.letterSpacing = '0px';
    measureCtx.fontKerning = 'auto';
    measureCtx.font = paintFont(span, 100);
    em = measureCtx.measureText(text).width / 100;
    widths.set(key, em);
  }
  return em * span.size;
}

/** Text as a sharp picture, with the offset of its box from the start of the text on the baseline, in points. */
export function paintText(text: string, span: Span): { url: string; x: number; y: number; w: number; h: number } | null {
  const px = Math.max(48, Math.min(400, Math.round(span.size * 5)));
  const canvas = document.createElement('canvas');
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;
  ctx.font = paintFont(span, px);
  const m = ctx.measureText(text);
  const pad = 2;
  const left = Math.ceil(m.actualBoundingBoxLeft) + pad;
  const up = Math.ceil(m.actualBoundingBoxAscent) + pad;
  canvas.width = Math.min(8000, left + Math.ceil(m.actualBoundingBoxRight) + pad);
  canvas.height = Math.min(4000, up + Math.ceil(m.actualBoundingBoxDescent) + pad);
  if (canvas.width <= pad * 2 || canvas.height <= pad * 2) return null;
  ctx.font = paintFont(span, px);
  ctx.fillStyle = span.color;
  ctx.fillText(text, left, up);
  const k = span.size / px;
  return { url: canvas.toDataURL('image/png'), x: -left * k * span.scale, y: -up * k, w: canvas.width * k * span.scale, h: canvas.height * k };
}

/** Fetch one font file (once) for both pdfmake and on-screen measuring. Resolves false when it is unavailable. */
export function ensureFont(family: string, bold: boolean, italic: boolean): Promise<boolean> {
  const def = FAMILIES[family];
  if (!def) return Promise.resolve(true);
  const file = def.files[bold ? (italic ? 'bolditalics' : 'bold') : italic ? 'italics' : 'normal'];
  let job = loads.get(file);
  if (!job) {
    job = (async () => {
      const base = process.env.NEXT_PUBLIC_BASE_PATH || '';
      const res = await fetch(`${base}${FONT_DIR}${file}`);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const buf = await res.arrayBuffer();
      const magic = new DataView(buf).getUint32(0);
      if (magic !== 0x00010000 && magic !== 0x4f54544f) throw new Error('not a font file');
      const pm = getPdfMake();
      pm.vfs![file] = arrayBufferToBase64(buf);
      try {
        const face = new FontFace(`fkpdf-${file.replace('.ttf', '')}`, buf);
        await face.load();
        document.fonts.add(face);
      } catch {
        // Only used for measuring tab stops; an estimate is used instead
      }
      return true;
    })().catch(() => {
      loads.delete(file); // allow a retry on the next conversion
      return false;
    });
    loads.set(file, job);
  }
  return job;
}

export type FontFeatures = { kern: boolean; liga: boolean };

export function measureText(
  text: string,
  family: string,
  sizePt: number,
  bold: boolean,
  italic: boolean,
  features?: FontFeatures,
): number {
  if (!text) return 0;
  if (!measureCtx) measureCtx = document.createElement('canvas').getContext('2d');
  const def = FAMILIES[family];
  if (!measureCtx || !def) return text.length * sizePt * 0.5;
  const file = def.files[bold ? (italic ? 'bolditalics' : 'bold') : italic ? 'italics' : 'normal'];
  const kern = !features || features.kern;
  const liga = !features || features.liga;
  const key = `${file}|${kern}${liga}|${text}`;
  let em = widths.get(key);
  if (em === undefined) {
    measureCtx.fontKerning = kern ? 'normal' : 'none';
    // Browsers stop joining letters as soon as there is any letter spacing
    if ('letterSpacing' in measureCtx) measureCtx.letterSpacing = liga ? '0px' : '0.001px';
    measureCtx.font = `100px "fkpdf-${file.replace('.ttf', '')}", sans-serif`;
    em = measureCtx.measureText(text).width / 100;
    if (widths.size > 50_000) widths.clear();
    widths.set(key, em);
  }
  return em * sizePt;
}
