import JSZip from 'jszip';
import pdfMake from 'pdfmake/build/pdfmake';
import pdfFonts from 'pdfmake/build/vfs_fonts';
import { canvasToBlob } from '@/lib/canvas-engine';
import { sanitizeXmlText } from '@/lib/sanitize';
import type { OfficePageSize } from './office-server-client';

const MAX_ARCHIVE_ENTRIES = 1500;
const MAX_UNCOMPRESSED_BYTES = 120 * 1024 * 1024;
const TWIPS_PER_PT = 20;
const EMU_PER_PT = 12700;

export interface CustomFontFiles {
  normal: string;
  bold?: string;
  italics?: string;
  bolditalics?: string;
}

export interface DraftPdfCompileOptions {
  pageSize: OfficePageSize;
  customFontFamily?: string;
  onLog?: (msg: string) => void;
}

export interface DraftPdfCompileResult {
  blob: Blob;
  warnings: string[];
  pageSizePoints: { width: number; height: number };
}

type PdfMakeInstance = {
  vfs?: Record<string, string>;
  fonts?: Record<string, { normal: string; bold: string; italics: string; bolditalics: string }>;
  createPdf: (docDefinition: Record<string, unknown>) => {
    getBlob: (cb: (blob: Blob) => void) => void;
  };
};

interface WordStyleDef {
  basedOn?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  alignment?: 'left' | 'center' | 'right' | 'justify';
  spaceBefore?: number;
  spaceAfter?: number;
}

interface UnsupportedCounters {
  equations: number;
  charts: number;
  floatingAnchors: number;
  commentsOrFootnotes: number;
  nonLatinChars: number;
}

const REGISTERED_CUSTOM_FONTS = new Set<string>();

function getPdfMake(): PdfMakeInstance {
  const pm = pdfMake as unknown as PdfMakeInstance;
  if (!pm.vfs || Object.keys(pm.vfs).length === 0) {
    const mod = pdfFonts as unknown as Record<string, unknown>;
    const def = (mod?.default as Record<string, unknown>) || mod;
    const vfs =
      ((def?.pdfMake as Record<string, unknown>)?.vfs as Record<string, string> | undefined) ||
      (def?.vfs as Record<string, string> | undefined) ||
      (def as Record<string, string>);
    if (vfs && typeof vfs === 'object') {
      pm.vfs = { ...vfs };
    }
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
  }
  return pm;
}

/**
 * Register a custom TTF font family (e.g. Noto Sans Devanagari / Noto Sans CJK) in pdfmake's VFS.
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
  REGISTERED_CUSTOM_FONTS.add(familyName);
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

/**
 * Optional runtime loader for self-hosted TTF fonts (useful for Nepali/Devanagari or CJK documents).
 */
export async function loadCustomFontFromUrl(
  familyName: string,
  urls: CustomFontFiles,
): Promise<void> {
  if (REGISTERED_CUSTOM_FONTS.has(familyName)) return;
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

function normalizeUnicodeSymbols(raw: string): string {
  return sanitizeXmlText(raw)
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u2013/g, '-')
    .replace(/\u2014/g, ' -- ')
    .replace(/\u2026/g, '...');
}

function countNonLatinChars(text: string): number {
  const matches = text.match(/[\u0400-\u04FF\u0590-\u06FF\u0900-\u0D7F\u3000-\u9FFF\uAC00-\uD7AF]/g);
  return matches ? matches.length : 0;
}

export async function loadSafeOoxmlZip(file: File, expectedMarker = 'word/document.xml'): Promise<JSZip> {
  const head = new Uint8Array(await file.slice(0, 4).arrayBuffer());
  if (head.length < 4 || head[0] !== 0x50 || head[1] !== 0x4b || head[2] !== 0x03 || head[3] !== 0x04) {
    throw new Error('Invalid .docx file header (expected ZIP/OOXML magic bytes).');
  }

  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const names = Object.keys(zip.files);
  if (names.length > MAX_ARCHIVE_ENTRIES) {
    throw new Error(`DOCX archive contains too many entries (${names.length} > ${MAX_ARCHIVE_ENTRIES}).`);
  }

  let totalUncompressed = 0;
  for (const name of names) {
    const entry = zip.files[name] as JSZip.JSZipObject & { _data?: { uncompressedSize?: number } };
    totalUncompressed += entry._data?.uncompressedSize || 0;
    if (totalUncompressed > MAX_UNCOMPRESSED_BYTES) {
      throw new Error('DOCX archive exceeds the 120 MB safe uncompressed memory limit.');
    }
  }

  if (!zip.file('[Content_Types].xml') || !zip.file(expectedMarker)) {
    throw new Error('File is not a valid Word (.docx) OOXML package.');
  }
  return zip;
}

function byLocalName(root: Document | Element, localName: string): Element[] {
  return Array.from(root.getElementsByTagName('*')).filter((el) => el.localName === localName);
}

function directChildren(el: Element, localName?: string): Element[] {
  const kids = Array.from(el.children);
  return localName ? kids.filter((k) => k.localName === localName) : kids;
}

function attrVal(el: Element | undefined, name: string): string {
  if (!el) return '';
  for (const attr of Array.from(el.attributes)) {
    if (attr.localName === name || attr.name === name) return attr.value;
  }
  return '';
}

function cleanHex(hex: string, fallback = '#111827'): string {
  const c = hex.replace('#', '').trim();
  return /^[0-9a-fA-F]{6}$/.test(c) ? `#${c}` : fallback;
}

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(new Error('Failed to encode embedded image.'));
    r.readAsDataURL(blob);
  });
}

function toggleFlag(rPr: Element | undefined, tag: string, inherited: boolean): boolean {
  if (!rPr) return inherited;
  const el = byLocalName(rPr, tag)[0];
  if (!el) return inherited;
  const v = attrVal(el, 'val').toLowerCase();
  if (v === '0' || v === 'false' || v === 'none') return false;
  return true;
}

function parseWordStyles(stylesXml: string | null): {
  styles: Map<string, WordStyleDef>;
  defaultStyle: WordStyleDef;
} {
  const rawMap = new Map<string, WordStyleDef>();
  const defaultStyle: WordStyleDef = { fontSize: 11, color: '#111827', spaceBefore: 0, spaceAfter: 6 };
  if (!stylesXml) return { styles: rawMap, defaultStyle };

  const doc = new DOMParser().parseFromString(stylesXml, 'application/xml');
  const docDefaults = byLocalName(doc, 'docDefaults')[0];
  if (docDefaults) {
    const dSz = Number(attrVal(byLocalName(docDefaults, 'sz')[0], 'val') || 0);
    if (dSz > 0) defaultStyle.fontSize = Math.max(8, Math.min(24, dSz / 2));
    const dClr = attrVal(byLocalName(docDefaults, 'color')[0], 'val');
    if (dClr && dClr !== 'auto') defaultStyle.color = cleanHex(dClr);
    const dSp = byLocalName(docDefaults, 'spacing')[0];
    if (dSp) {
      const after = Number(attrVal(dSp, 'after') || 0);
      if (after > 0) defaultStyle.spaceAfter = Math.min(18, after / TWIPS_PER_PT);
    }
  }

  for (const st of byLocalName(doc, 'style')) {
    const id = attrVal(st, 'styleId');
    if (!id) continue;
    const pPr = directChildren(st, 'pPr')[0];
    const rPr = directChildren(st, 'rPr')[0];
    const jc = pPr ? attrVal(byLocalName(pPr, 'jc')[0], 'val') : '';
    const sp = pPr ? byLocalName(pPr, 'spacing')[0] : undefined;
    const sz = rPr ? Number(attrVal(byLocalName(rPr, 'sz')[0], 'val') || 0) : 0;
    const clr = rPr ? attrVal(byLocalName(rPr, 'color')[0], 'val') : '';

    rawMap.set(id, {
      basedOn: attrVal(byLocalName(st, 'basedOn')[0], 'val') || undefined,
      fontSize: sz > 0 ? Math.max(8, Math.min(30, sz / 2)) : undefined,
      bold: rPr && byLocalName(rPr, 'b').length > 0 ? toggleFlag(rPr, 'b', false) : undefined,
      italic: rPr && byLocalName(rPr, 'i').length > 0 ? toggleFlag(rPr, 'i', false) : undefined,
      underline: rPr && byLocalName(rPr, 'u').length > 0 ? toggleFlag(rPr, 'u', false) : undefined,
      strike: rPr && byLocalName(rPr, 'strike').length > 0 ? toggleFlag(rPr, 'strike', false) : undefined,
      color: clr && clr !== 'auto' ? cleanHex(clr) : undefined,
      alignment:
        jc === 'center' ? 'center' : jc === 'right' ? 'right' : jc === 'both' ? 'justify' : jc ? 'left' : undefined,
      spaceBefore: sp && attrVal(sp, 'before') ? Math.min(20, Number(attrVal(sp, 'before')) / TWIPS_PER_PT) : undefined,
      spaceAfter: sp && attrVal(sp, 'after') ? Math.min(20, Number(attrVal(sp, 'after')) / TWIPS_PER_PT) : undefined,
    });
  }

  const resolved = new Map<string, WordStyleDef>();
  const resolve = (id: string, depth = 0): WordStyleDef => {
    if (resolved.has(id)) return resolved.get(id)!;
    const cur = rawMap.get(id) || {};
    const parent = cur.basedOn && depth < 8 ? resolve(cur.basedOn, depth + 1) : defaultStyle;
    const merged: WordStyleDef = {
      fontSize: cur.fontSize ?? parent.fontSize,
      bold: cur.bold ?? parent.bold,
      italic: cur.italic ?? parent.italic,
      underline: cur.underline ?? parent.underline,
      strike: cur.strike ?? parent.strike,
      color: cur.color ?? parent.color,
      alignment: cur.alignment ?? parent.alignment,
      spaceBefore: cur.spaceBefore ?? parent.spaceBefore,
      spaceAfter: cur.spaceAfter ?? parent.spaceAfter,
    };
    resolved.set(id, merged);
    return merged;
  };
  for (const id of rawMap.keys()) resolve(id);
  return { styles: resolved, defaultStyle };
}

function parseNumberingFormats(numXml: string | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!numXml) return map;
  const doc = new DOMParser().parseFromString(numXml, 'application/xml');
  const abstractMap = new Map<string, Map<string, string>>();
  for (const abs of byLocalName(doc, 'abstractNum')) {
    const absId = attrVal(abs, 'abstractNumId');
    const lvlMap = new Map<string, string>();
    for (const lvl of byLocalName(abs, 'lvl')) {
      lvlMap.set(attrVal(lvl, 'ilvl') || '0', attrVal(byLocalName(lvl, 'numFmt')[0], 'val') || 'bullet');
    }
    abstractMap.set(absId, lvlMap);
  }
  for (const num of byLocalName(doc, 'num')) {
    const numId = attrVal(num, 'numId');
    const absId = attrVal(byLocalName(num, 'abstractNumId')[0], 'val');
    const lvls = abstractMap.get(absId);
    if (lvls) {
      lvls.forEach((fmt, ilvl) => map.set(`${numId}:${ilvl}`, fmt));
    }
  }
  return map;
}

function formatListMarker(fmt: string, count: number, ilvl: number): string {
  if (fmt === 'decimal') return `${count}. `;
  if (fmt === 'lowerLetter') return `${String.fromCharCode(96 + ((count - 1) % 26) + 1)}. `;
  if (fmt === 'upperLetter') return `${String.fromCharCode(64 + ((count - 1) % 26) + 1)}. `;
  if (fmt === 'lowerRoman' || fmt === 'upperRoman') {
    const vals = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
    const syms = ['M', 'CM', 'D', 'CD', 'C', 'XC', 'L', 'XL', 'X', 'IX', 'V', 'IV', 'I'];
    let n = Math.min(3999, Math.max(1, count));
    let out = '';
    for (let i = 0; i < vals.length; i++) {
      while (n >= vals[i]) {
        out += syms[i];
        n -= vals[i];
      }
    }
    return `${fmt === 'lowerRoman' ? out.toLowerCase() : out}. `;
  }
  return ilvl > 0 ? '- ' : '\u2022 ';
}

function parseRelsXml(xml: string | null, baseDir = 'word/'): Map<string, string> {
  const map = new Map<string, string>();
  if (!xml) return map;
  const relDoc = new DOMParser().parseFromString(xml, 'application/xml');
  for (const rel of byLocalName(relDoc, 'Relationship')) {
    const id = rel.getAttribute('Id') || '';
    const target = rel.getAttribute('Target') || '';
    const mode = rel.getAttribute('TargetMode') || '';
    if (!id || !target) continue;
    if (mode === 'External' || /^https?:\/\//i.test(target)) {
      map.set(id, target);
    } else {
      const cleaned = target.replace(/^\.\.\//, '').replace(/^\/+/, '');
      map.set(id, cleaned.startsWith('word/') ? cleaned : `${baseDir}${cleaned}`);
    }
  }
  return map;
}

function collectSafeRuns(root: Element, out: Element[]): void {
  for (const ch of Array.from(root.children)) {
    if (ch.localName === 'r') out.push(ch);
    else if (ch.localName === 'hyperlink' || ch.localName === 'ins' || ch.localName === 'smartTag' || ch.localName === 'sdtContent' || ch.localName === 'sdt') {
      collectSafeRuns(ch, out);
    }
  }
}

function resolvePageDimensions(
  sectPr: Element | undefined,
  requestedSize: OfficePageSize,
): { width: number; height: number; margins: [number, number, number, number] } {
  const pgSz = sectPr ? byLocalName(sectPr, 'pgSz')[0] : undefined;
  const rawW = Number(attrVal(pgSz, 'w') || 0) / TWIPS_PER_PT;
  const rawH = Number(attrVal(pgSz, 'h') || 0) / TWIPS_PER_PT;
  const orientLandscape = attrVal(pgSz, 'orient') === 'landscape' || (rawW > 0 && rawH > 0 && rawW > rawH);

  let width: number;
  let height: number;

  if (requestedSize === 'A4') {
    width = orientLandscape ? 841.89 : 595.28;
    height = orientLandscape ? 595.28 : 841.89;
  } else if (requestedSize === 'LETTER') {
    width = orientLandscape ? 792 : 612;
    height = orientLandscape ? 612 : 792;
  } else {
    // NATIVE: preserve actual Word section dimensions when present
    if (rawW >= 180 && rawH >= 180) {
      const clampedW = Math.min(2400, rawW);
      const clampedH = Math.min(2400, rawH);
      if (orientLandscape && clampedW < clampedH) {
        width = clampedH;
        height = clampedW;
      } else {
        width = clampedW;
        height = clampedH;
      }
    } else {
      width = orientLandscape ? 841.89 : 595.28;
      height = orientLandscape ? 595.28 : 841.89;
    }
  }

  const pgMar = sectPr ? byLocalName(sectPr, 'pgMar')[0] : undefined;
  const marL = Math.max(24, Math.min(108, Number(attrVal(pgMar, 'left') || 1440) / TWIPS_PER_PT));
  const marR = Math.max(24, Math.min(108, Number(attrVal(pgMar, 'right') || 1440) / TWIPS_PER_PT));
  const marT = Math.max(28, Math.min(108, Number(attrVal(pgMar, 'top') || 1440) / TWIPS_PER_PT));
  const marB = Math.max(28, Math.min(108, Number(attrVal(pgMar, 'bottom') || 1440) / TWIPS_PER_PT));

  return { width, height, margins: [marL, marT, marR, marB] };
}

function extractHeaderFooterText(xml: string | null): { text: string; hasPageNum: boolean; hasNumPages: boolean } | null {
  if (!xml) return null;
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const instrTexts = byLocalName(doc, 'instrText').map((el) => (el.textContent || '').toUpperCase());
  const hasPageNum = instrTexts.some((t) => /\bPAGE\b/.test(t));
  const hasNumPages = instrTexts.some((t) => /\bNUMPAGES\b/.test(t));

  const lines: string[] = [];
  for (const p of byLocalName(doc, 'p')) {
    const pieces = byLocalName(p, 't').map((t) => t.textContent || '');
    const joined = normalizeUnicodeSymbols(pieces.join('')).trim();
    if (joined) lines.push(joined);
  }
  const text = lines.join('  |  ').trim();
  if (!text && !hasPageNum) return null;
  return { text, hasPageNum, hasNumPages };
}

export async function compileDocxToPdfDraft(
  file: File,
  opts: DraftPdfCompileOptions,
): Promise<DraftPdfCompileResult> {
  const pm = getPdfMake();
  const warnings: string[] = [];
  const counters: UnsupportedCounters = {
    equations: 0,
    charts: 0,
    floatingAnchors: 0,
    commentsOrFootnotes: 0,
    nonLatinChars: 0,
  };

  opts.onLog?.('Unpacking .docx OOXML package locally in browser...');
  const zip = await loadSafeOoxmlZip(file, 'word/document.xml');
  const docXml = await zip.file('word/document.xml')!.async('text');
  const stylesXml = (await zip.file('word/styles.xml')?.async('text')) ?? null;
  const numXml = (await zip.file('word/numbering.xml')?.async('text')) ?? null;
  const relsXml = (await zip.file('word/_rels/document.xml.rels')?.async('text')) ?? null;

  if (zip.file('word/footnotes.xml') || zip.file('word/endnotes.xml') || zip.file('word/comments.xml')) {
    counters.commentsOrFootnotes += 1;
  }

  const { styles: stylesMap, defaultStyle } = parseWordStyles(stylesXml);
  const numFormats = parseNumberingFormats(numXml);
  const docRelMap = parseRelsXml(relsXml, 'word/');
  const listCounters = new Map<string, number>();

  const imageDataCache = new Map<string, string>();
  const getImageDataUrlByPath = async (path: string | undefined): Promise<string | null> => {
    if (!path || !zip.file(path)) return null;
    if (imageDataCache.has(path)) return imageDataCache.get(path)!;
    try {
      const rawBlob = await zip.file(path)!.async('blob');
      const lower = path.toLowerCase();
      if (lower.endsWith('.png') || lower.endsWith('.jpg') || lower.endsWith('.jpeg')) {
        const dataUrl = await blobToDataUrl(rawBlob);
        imageDataCache.set(path, dataUrl);
        return dataUrl;
      }
      const bmp = await createImageBitmap(rawBlob);
      const c = document.createElement('canvas');
      c.width = Math.max(1, bmp.width);
      c.height = Math.max(1, bmp.height);
      const ctx = c.getContext('2d');
      if (!ctx) {
        bmp.close();
        return null;
      }
      ctx.drawImage(bmp, 0, 0);
      bmp.close();
      const dataUrl = await blobToDataUrl(await canvasToBlob(c, 'image/png'));
      c.width = 0;
      c.height = 0;
      imageDataCache.set(path, dataUrl);
      return dataUrl;
    } catch {
      return null;
    }
  };

  const xmlDoc = new DOMParser().parseFromString(docXml, 'application/xml');
  const body = byLocalName(xmlDoc, 'body')[0];
  if (!body) {
    throw new Error('Could not find <w:body> inside word/document.xml.');
  }

  const sectPr = byLocalName(body, 'sectPr')[0];
  const { width: pageW, height: pageH, margins } = resolvePageDimensions(sectPr, opts.pageSize);
  const [marL, marT, marR, marB] = margins;
  const contentW = Math.max(160, pageW - marL - marR);

  // Resolve default header / footer XML if present
  let headerMeta: { text: string; hasPageNum: boolean; hasNumPages: boolean } | null = null;
  let footerMeta: { text: string; hasPageNum: boolean; hasNumPages: boolean } | null = null;
  if (sectPr) {
    const hdrRef =
      byLocalName(sectPr, 'headerReference').find((r) => attrVal(r, 'type') === 'default') ||
      byLocalName(sectPr, 'headerReference')[0];
    const ftrRef =
      byLocalName(sectPr, 'footerReference').find((r) => attrVal(r, 'type') === 'default') ||
      byLocalName(sectPr, 'footerReference')[0];

    const hdrPath = hdrRef ? docRelMap.get(attrVal(hdrRef, 'id')) : undefined;
    const ftrPath = ftrRef ? docRelMap.get(attrVal(ftrRef, 'id')) : undefined;
    if (hdrPath && zip.file(hdrPath)) {
      headerMeta = extractHeaderFooterText(await zip.file(hdrPath)!.async('text'));
    }
    if (ftrPath && zip.file(ftrPath)) {
      footerMeta = extractHeaderFooterText(await zip.file(ftrPath)!.async('text'));
    }
  }

  const convertParagraph = async (
    p: Element,
    rels: Map<string, string>,
    isFirstInCell = false,
  ): Promise<Record<string, unknown>[]> => {
    const outNodes: Record<string, unknown>[] = [];
    const pPr = directChildren(p, 'pPr')[0];
    const styleId = pPr ? attrVal(byLocalName(pPr, 'pStyle')[0], 'val') : '';
    const st = styleId && stylesMap.has(styleId) ? stylesMap.get(styleId)! : defaultStyle;
    const isHeading = /heading|title/i.test(styleId);

    const jcVal = pPr ? attrVal(byLocalName(pPr, 'jc')[0], 'val') : '';
    const align =
      jcVal === 'center'
        ? 'center'
        : jcVal === 'right'
        ? 'right'
        : jcVal === 'both'
        ? 'justify'
        : st.alignment || 'left';

    const sp = pPr ? byLocalName(pPr, 'spacing')[0] : undefined;
    const rawBefore =
      sp && attrVal(sp, 'before') ? Math.min(20, Number(attrVal(sp, 'before')) / TWIPS_PER_PT) : st.spaceBefore || 0;
    const spaceBefore = isFirstInCell ? 0 : rawBefore;
    const spaceAfter =
      sp && attrVal(sp, 'after') ? Math.min(20, Number(attrVal(sp, 'after')) / TWIPS_PER_PT) : st.spaceAfter ?? 5;
    const ind = pPr ? byLocalName(pPr, 'ind')[0] : undefined;
    const leftIndent = Math.min(140, Math.max(0, Number(attrVal(ind, 'left') || 0) / TWIPS_PER_PT));

    // Check for unsupported OMML math or chart/diagram references
    const oMaths = byLocalName(p, 'oMath');
    if (oMaths.length > 0) {
      counters.equations += oMaths.length;
    }
    const charts = [...byLocalName(p, 'chart'), ...byLocalName(p, 'relIds')];
    if (charts.length > 0) {
      counters.charts += charts.length;
    }

    // Handle floating anchors cleanly with explicit warning tracking
    const anchors = byLocalName(p, 'anchor');
    for (const anchor of anchors) {
      counters.floatingAnchors += 1;
      const txbx = byLocalName(anchor, 'txbxContent')[0];
      if (txbx) {
        const txt = normalizeUnicodeSymbols(
          byLocalName(txbx, 't')
            .map((t) => t.textContent || '')
            .join(''),
        ).trim();
        if (txt) {
          counters.nonLatinChars += countNonLatinChars(txt);
          outNodes.push({
            text: txt,
            fontSize: st.fontSize || 10.5,
            color: '#111827',
            margin: [leftIndent, 2, 0, 4],
          });
        }
      }
      const blip = byLocalName(anchor, 'blip')[0];
      if (blip) {
        const dataUrl = await getImageDataUrlByPath(rels.get(attrVal(blip, 'embed')));
        if (dataUrl) {
          const extent = byLocalName(anchor, 'extent')[0];
          const wPt = extent ? Math.max(24, Math.min(contentW, Number(extent.getAttribute('cx') || 0) / EMU_PER_PT)) : 180;
          const hPt = extent ? Math.max(24, Math.min(340, Number(extent.getAttribute('cy') || 0) / EMU_PER_PT)) : 120;
          outNodes.push({ image: dataUrl, fit: [wPt, hPt], alignment: align, margin: [0, 4, 0, 6] });
        }
      }
    }

    const runs: Element[] = [];
    collectSafeRuns(p, runs);

    const inlineSpans: Array<Record<string, unknown>> = [];
    const numPr = pPr ? byLocalName(pPr, 'numPr')[0] : undefined;
    let listExtraIndent = 0;
    if (numPr) {
      const ilvl = attrVal(byLocalName(numPr, 'ilvl')[0], 'val') || '0';
      const numId = attrVal(byLocalName(numPr, 'numId')[0], 'val') || '1';
      const fmt = numFormats.get(`${numId}:${ilvl}`) || 'bullet';
      const key = `${numId}:${ilvl}`;
      const count = (listCounters.get(key) || 0) + 1;
      listCounters.set(key, count);
      listExtraIndent = (Number(ilvl) + 1) * 14;
      inlineSpans.push({
        text: formatListMarker(fmt, count, Number(ilvl)),
        bold: true,
        fontSize: st.fontSize || 11,
        color: st.color || '#111827',
      });
    }

    for (const r of runs) {
      if (r.closest && r.closest('txbxContent')) continue;
      const rPr = directChildren(r, 'rPr')[0];
      const bold = toggleFlag(rPr, 'b', Boolean(st.bold || isHeading));
      const italics = toggleFlag(rPr, 'i', Boolean(st.italic));
      const under = toggleFlag(rPr, 'u', Boolean(st.underline));
      const strike = toggleFlag(rPr, 'strike', Boolean(st.strike));
      const decoration = under ? 'underline' : strike ? 'lineThrough' : undefined;
      const sz = rPr ? Number(attrVal(byLocalName(rPr, 'sz')[0], 'val') || 0) : 0;
      const fontSize = sz > 0 ? Math.max(8, Math.min(30, sz / 2)) : st.fontSize || (isHeading ? 14 : 11);
      const clr = rPr ? attrVal(byLocalName(rPr, 'color')[0], 'val') : '';
      const color = clr && clr !== 'auto' ? cleanHex(clr) : st.color || '#111827';
      const shd = rPr ? attrVal(byLocalName(rPr, 'shd')[0], 'fill') : '';
      const background = shd && shd !== 'auto' ? cleanHex(shd, '#FEF08A') : undefined;

      const parentLink = r.parentElement?.localName === 'hyperlink' ? r.parentElement : undefined;
      const linkTarget = parentLink ? rels.get(attrVal(parentLink, 'id')) : undefined;
      const link = linkTarget && /^https?:\/\//i.test(linkTarget) ? linkTarget : undefined;

      // Inline drawing (skip anchors already handled above)
      for (const inlineDraw of byLocalName(r, 'inline')) {
        const blip = byLocalName(inlineDraw, 'blip')[0];
        if (blip) {
          const dataUrl = await getImageDataUrlByPath(rels.get(attrVal(blip, 'embed')));
          if (dataUrl) {
            const extent = byLocalName(inlineDraw, 'extent')[0];
            const wPt = extent
              ? Math.max(24, Math.min(contentW, Number(extent.getAttribute('cx') || 0) / EMU_PER_PT))
              : Math.min(260, contentW);
            const hPt = extent
              ? Math.max(24, Math.min(340, Number(extent.getAttribute('cy') || 0) / EMU_PER_PT))
              : 180;
            outNodes.push({ image: dataUrl, fit: [wPt, hPt], alignment: align, margin: [0, 4, 0, 6] });
          }
        }
      }

      for (const ch of Array.from(r.children)) {
        if (ch.localName === 't') {
          const cleaned = normalizeUnicodeSymbols(ch.textContent || '');
          if (cleaned) {
            counters.nonLatinChars += countNonLatinChars(cleaned);
            inlineSpans.push({
              text: cleaned,
              bold,
              italics,
              decoration,
              fontSize,
              color: link ? '#2563EB' : color,
              background,
              link,
            });
          }
        } else if (ch.localName === 'tab') {
          inlineSpans.push({ text: '    ', fontSize });
        } else if (ch.localName === 'br') {
          const brType = attrVal(ch, 'type');
          if (brType === 'page') {
            outNodes.push({ text: '', pageBreak: 'after' });
          } else {
            inlineSpans.push({ text: '\n', fontSize });
          }
        }
      }
    }

    if (oMaths.length > 0) {
      inlineSpans.push({
        text: ' [Equation omitted in offline draft] ',
        italics: true,
        fontSize: 9.5,
        color: '#64748B',
      });
    }
    if (charts.length > 0) {
      inlineSpans.push({
        text: ' [Chart/Diagram omitted in offline draft] ',
        italics: true,
        fontSize: 9.5,
        color: '#64748B',
      });
    }

    if (inlineSpans.length > 0) {
      outNodes.push({
        text: inlineSpans,
        alignment: align,
        margin: [leftIndent + listExtraIndent, spaceBefore, 0, spaceAfter],
      });
    }

    const hasBottomBorder = Boolean(
      pPr &&
        byLocalName(pPr, 'pBdr').some((b) =>
          byLocalName(b, 'bottom').some((bt) => attrVal(bt, 'val') && attrVal(bt, 'val') !== 'none'),
        ),
    );
    if (hasBottomBorder) {
      outNodes.push({
        canvas: [{ type: 'line', x1: 0, y1: 0, x2: contentW, y2: 0, lineWidth: 0.75, lineColor: '#CBD5E1' }],
        margin: [0, 2, 0, 6],
      });
    }

    return outNodes;
  };

  const convertTable = async (tbl: Element, availableW: number): Promise<Record<string, unknown> | null> => {
    const tblPr = directChildren(tbl, 'tblPr')[0];
    const tblBorders = tblPr ? byLocalName(tblPr, 'tblBorders')[0] : undefined;
    const isBorderSet = (container: Element | undefined, side: string, fallback: boolean): boolean => {
      if (!container) return fallback;
      const el = byLocalName(container, side)[0];
      if (!el) return fallback;
      const v = attrVal(el, 'val');
      return Boolean(v && v !== 'none' && v !== 'nil');
    };

    const borderVals = tblBorders ? Array.from(tblBorders.children).map((b) => attrVal(b, 'val')) : [];
    const defaultBorder =
      borderVals.length === 0 || borderVals.some((v) => v && v !== 'none' && v !== 'nil');
    const insideH = isBorderSet(tblBorders, 'insideH', defaultBorder);
    const insideV = isBorderSet(tblBorders, 'insideV', defaultBorder);

    const rows = directChildren(tbl, 'tr');
    if (rows.length === 0) return null;

    const gridCols = byLocalName(tbl, 'gridCol')
      .map((g) => Number(attrVal(g, 'w') || 0))
      .filter((n) => n > 0);

    const rowSpanCounts = rows.map((r) =>
      directChildren(r, 'tc').reduce(
        (sum, tc) => sum + Math.max(1, Number(attrVal(byLocalName(tc, 'gridSpan')[0], 'val') || 1)),
        0,
      ),
    );
    const colCount = Math.max(1, gridCols.length, ...rowSpanCounts);
    const hasExplicitHeader = byLocalName(rows[0], 'tblHeader').length > 0;

    // Build exact proportional point widths matching availableW so pdfmake never overflows or mismatches colCount
    let widths: Array<number | string>;
    if (gridCols.length === colCount) {
      const totalTwips = gridCols.reduce((a, b) => a + b, 0) || 1;
      const minColW = Math.min(28, availableW / colCount);
      const rawPts = gridCols.map((w) => Math.max(minColW, (w / totalTwips) * availableW));
      const rawSum = rawPts.reduce((a, b) => a + b, 0);
      const scale = availableW / rawSum;
      widths = rawPts.map((pt) => Math.round(pt * scale * 10) / 10);
    } else {
      widths = Array.from({ length: colCount }, () => '*');
    }

    type GridSlot = { cell: Record<string, unknown> } | { placeholder: true } | null;
    const grid: GridSlot[][] = Array.from({ length: rows.length }, () =>
      Array.from({ length: colCount }, () => null),
    );
    const activeVMerge: Array<{ startRow: number; span: number } | null> = Array.from(
      { length: colCount },
      () => null,
    );

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const tcs = directChildren(rows[rIdx], 'tc');
      let colCursor = 0;

      for (const tc of tcs) {
        while (colCursor < colCount && grid[rIdx][colCursor] !== null) colCursor++;
        if (colCursor >= colCount) break;

        const rawSpan = Math.max(1, Number(attrVal(byLocalName(tc, 'gridSpan')[0], 'val') || 1));
        const span = Math.min(rawSpan, colCount - colCursor);
        const vMerge = byLocalName(tc, 'vMerge')[0];
        const vMergeVal = vMerge ? attrVal(vMerge, 'val').toLowerCase() : '';
        const isMergeStart = Boolean(vMerge && vMergeVal === 'restart');
        const isMergeCont = Boolean(vMerge && vMergeVal !== 'restart');

        if (isMergeCont && activeVMerge[colCursor]) {
          const anchor = activeVMerge[colCursor]!;
          const topSlot = grid[anchor.startRow][colCursor];
          if (topSlot && 'cell' in topSlot) {
            const curRowSpan = Number(topSlot.cell.rowSpan || 1);
            topSlot.cell.rowSpan = curRowSpan + 1;
          }
          for (let c = colCursor; c < colCursor + span; c++) {
            grid[rIdx][c] = { placeholder: true };
          }
          colCursor += span;
          continue;
        }

        const tcBorders = byLocalName(tc, 'tcBorders')[0];
        const leftDef = colCursor === 0 ? isBorderSet(tblBorders, 'left', defaultBorder) : insideV;
        const topDef = rIdx === 0 ? isBorderSet(tblBorders, 'top', defaultBorder) : insideH;
        const rightDef = colCursor + span >= colCount ? isBorderSet(tblBorders, 'right', defaultBorder) : insideV;
        const botDef = rIdx === rows.length - 1 ? isBorderSet(tblBorders, 'bottom', defaultBorder) : insideH;
        const borders = [
          isBorderSet(tcBorders, 'left', leftDef),
          isBorderSet(tcBorders, 'top', topDef),
          isBorderSet(tcBorders, 'right', rightDef),
          isBorderSet(tcBorders, 'bottom', botDef),
        ];

        const shd = attrVal(byLocalName(tc, 'shd')[0], 'fill');
        const fillColor =
          shd && shd !== 'auto'
            ? cleanHex(shd, '#FFFFFF')
            : hasExplicitHeader && rIdx === 0
            ? '#F1F5F9'
            : undefined;

        const cellStack: Record<string, unknown>[] = [];
        let firstPara = true;
        const cellApproxW = Math.max(80, (availableW / colCount) * span - 10);
        for (const ch of Array.from(tc.children)) {
          if (ch.localName === 'p') {
            const nodes = await convertParagraph(ch, docRelMap, firstPara);
            cellStack.push(...nodes);
            firstPara = false;
          } else if (ch.localName === 'tbl') {
            const nested = await convertTable(ch, cellApproxW);
            if (nested) cellStack.push(nested);
            firstPara = false;
          }
        }

        const cellObj: Record<string, unknown> = {
          stack: cellStack.length > 0 ? cellStack : [{ text: '' }],
          border: borders,
          fillColor,
          margin: [3, 2, 3, 2],
        };
        if (span > 1) cellObj.colSpan = span;

        grid[rIdx][colCursor] = { cell: cellObj };
        for (let c = colCursor + 1; c < colCursor + span; c++) {
          grid[rIdx][c] = { placeholder: true };
        }

        if (isMergeStart) {
          for (let c = colCursor; c < colCursor + span; c++) {
            activeVMerge[c] = { startRow: rIdx, span };
          }
        } else {
          for (let c = colCursor; c < colCursor + span; c++) {
            activeVMerge[c] = null;
          }
        }

        colCursor += span;
      }
    }

    const tableBody = grid.map((row) =>
      row.map((slot) => {
        if (!slot) return { text: '', border: [false, false, false, false] };
        if ('placeholder' in slot) return {};
        return slot.cell;
      }),
    );

    return {
      table: {
        headerRows: hasExplicitHeader ? 1 : 0,
        widths,
        body: tableBody,
      },
      layout: {
        hLineWidth: () => 0.6,
        vLineWidth: () => 0.6,
        hLineColor: () => '#CBD5E1',
        vLineColor: () => '#CBD5E1',
      },
      margin: [0, 4, 0, 8],
    };
  };

  const content: Record<string, unknown>[] = [];
  for (const ch of Array.from(body.children)) {
    if (ch.localName === 'p') {
      content.push(...(await convertParagraph(ch, docRelMap, false)));
    } else if (ch.localName === 'tbl') {
      const tblNode = await convertTable(ch, contentW);
      if (tblNode) content.push(tblNode);
    }
  }

  if (content.length === 0) {
    content.push({ text: '(Document contained no readable text or images.)', italics: true, color: '#64748B' });
  }

  // Compile explicit user-facing warnings for unsupported constructs
  if (counters.equations > 0) {
    warnings.push(`${counters.equations} Word equation(s) (OMML) could not be rendered in offline draft mode.`);
  }
  if (counters.charts > 0) {
    warnings.push(`${counters.charts} chart/SmartArt graphic(s) were omitted in offline draft mode.`);
  }
  if (counters.floatingAnchors > 0) {
    warnings.push(
      `${counters.floatingAnchors} floating/anchored element(s) were flattened inline; use LibreOffice server mode for exact positioning.`,
    );
  }
  if (counters.commentsOrFootnotes > 0) {
    warnings.push('Footnotes, endnotes, or comments are not included in offline draft PDFs.');
  }
  const activeFont =
    opts.customFontFamily && REGISTERED_CUSTOM_FONTS.has(opts.customFontFamily) ? opts.customFontFamily : 'Roboto';
  if (counters.nonLatinChars > 0 && activeFont === 'Roboto') {
    warnings.push(
      `Detected ${counters.nonLatinChars} non-Latin character(s). Default browser Roboto font may not contain all glyphs; use LibreOffice server mode or load a custom TTF font.`,
    );
  }

  const docDefinition: Record<string, unknown> = {
    pageSize: { width: Math.round(pageW * 100) / 100, height: Math.round(pageH * 100) / 100 },
    pageMargins: margins,
    defaultStyle: {
      font: activeFont,
      fontSize: defaultStyle.fontSize || 11,
      color: defaultStyle.color || '#111827',
      lineHeight: 1.25,
    },
    content,
  };

  if (headerMeta) {
    const h = headerMeta;
    docDefinition.header = (currentPage: number, pageCount: number) => ({
      text: h.hasPageNum
        ? `${h.text ? `${h.text}  ` : ''}${currentPage}${h.hasNumPages ? ` / ${pageCount}` : ''}`
        : h.text,
      alignment: 'right',
      fontSize: 8.5,
      color: '#64748B',
      margin: [marL, 12, marR, 0],
    });
  }

  if (footerMeta) {
    const f = footerMeta;
    docDefinition.footer = (currentPage: number, pageCount: number) => ({
      text: f.hasPageNum
        ? `${f.text ? `${f.text}  ` : ''}Page ${currentPage}${f.hasNumPages ? ` of ${pageCount}` : ''}`
        : f.text,
      alignment: 'center',
      fontSize: 8.5,
      color: '#64748B',
      margin: [marL, 0, marR, 12],
    });
  }

  opts.onLog?.(
    `Compiling offline PDF draft (${Math.round(pageW)}x${Math.round(pageH)} pt, font: ${activeFont})...`,
  );

  const blob = await new Promise<Blob>((resolve, reject) => {
    try {
      pm.createPdf(docDefinition).getBlob((outBlob: Blob) => resolve(outBlob));
    } catch (err) {
      reject(err instanceof Error ? err : new Error('Failed to generate draft PDF in browser.'));
    }
  });

  return {
    blob,
    warnings,
    pageSizePoints: { width: pageW, height: pageH },
  };
}