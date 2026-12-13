import JSZip from 'jszip';
import pdfMake from 'pdfmake/build/pdfmake';
import pdfFonts from 'pdfmake/build/vfs_fonts';
import type { TDocumentDefinitions } from 'pdfmake/interfaces';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import {
  Document as DocxDocument,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  ImageRun,
  AlignmentType,
  WidthType,
  BorderStyle,
  ShadingType,
  PageBreak,
  TableLayoutType,
  TabStopType,
  TabStopPosition,
  convertInchesToTwip,
} from 'docx';
import { getPdfJs } from '@/lib/pdf-worker';
import {
  computeSafeCanvasDimensions,
  releaseCanvas,
  yieldToMain,
  canvasToBlob,
  friendlyPdfError,
} from '@/lib/canvas-engine';
import { sanitizeFileName } from '@/lib/file-sniffer';
import { parsePageRange } from '@/lib/engines/pdf-export';

const MAX_ARCHIVE_ENTRIES = 1500;
const MAX_UNCOMPRESSED_BYTES = 120 * 1024 * 1024;

function ensurePdfMakeReady(): void {
  const mod = pdfFonts as unknown as Record<string, unknown>;
  const def = (mod?.default as Record<string, unknown>) || mod;
  const vfs =
    ((mod?.pdfMake as Record<string, unknown>)?.vfs as Record<string, string>) ||
    ((def?.pdfMake as Record<string, unknown>)?.vfs as Record<string, string>) ||
    (def?.vfs as Record<string, string>) ||
    (def as Record<string, string>);
  const pm = pdfMake as unknown as { vfs?: Record<string, string>; fonts?: Record<string, unknown> };
  if (vfs && typeof vfs === 'object' && 'Roboto-Regular.ttf' in vfs) {
    pm.vfs = vfs;
  }
  pm.fonts = {
    Roboto: {
      normal: 'Roboto-Regular.ttf',
      bold: 'Roboto-Medium.ttf',
      italics: 'Roboto-Italic.ttf',
      bolditalics: 'Roboto-MediumItalic.ttf',
    },
  };
}

function normalizeUnicodeSymbols(raw: string): string {
  return raw
    .replace(/[\uF0B7\uF09F\u2022]/g, '\u2022')
    .replace(/[\uF0A7\u25AA\u25A0]/g, '\u25AA')
    .replace(/[\uF0D8\u25B8\u25BA]/g, '\u25B8')
    .replace(/[\uF0FC\u2713\u2714]/g, '\u2713')
    .replace(/\u00A0/g, ' ');
}

async function loadSafeOoxmlZip(file: File, expectedMarker: string): Promise<JSZip> {
  const head = new Uint8Array(await file.slice(0, 4).arrayBuffer());
  if (head[0] !== 0x50 || head[1] !== 0x4b || head[2] !== 0x03 || head[3] !== 0x04) {
    throw new Error('Invalid Office archive: missing ZIP/OOXML magic header.');
  }
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  if (Object.keys(zip.files).length > MAX_ARCHIVE_ENTRIES) {
    throw new Error('Archive rejected: too many entries.');
  }
  if (!zip.file(expectedMarker)) {
    throw new Error(`Invalid file structure: missing "${expectedMarker}".`);
  }
  return zip;
}

function byLocalName(root: Document | Element, localName: string): Element[] {
  return Array.from(root.getElementsByTagNameNS('*', localName));
}

function directChildren(el: Element, localName?: string): Element[] {
  return Array.from(el.children).filter((c) => !localName || c.localName === localName);
}

function attrVal(el: Element | undefined, name: string): string {
  if (!el) return '';
  return el.getAttribute(`w:${name}`) || el.getAttribute(`r:${name}`) || el.getAttribute(name) || '';
}

function cleanHex(hex: string, fallback = '#111827'): string {
  const c = hex.replace('#', '').trim();
  return /^[0-9a-fA-F]{6}$/.test(c) ? `#${c}` : fallback;
}

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result || ''));
    r.onerror = () => reject(new Error('Failed to encode media asset.'));
    r.readAsDataURL(blob);
  });
}

function toggleFlag(rPr: Element | undefined, tag: string, inherited: boolean): boolean {
  if (!rPr) return inherited;
  const el = byLocalName(rPr, tag)[0];
  if (!el) return inherited;
  const v = attrVal(el, 'val').toLowerCase();
  if (v === '0' || v === 'false' || v === 'off' || v === 'none') return false;
  return true;
}

interface WordStyleDef {
  basedOn?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number;
  color?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  spaceBefore?: number;
  spaceAfter?: number;
  lineHeight?: number;
}

function parseWordStyles(stylesXml: string | null): { styles: Map<string, WordStyleDef>; defaultStyle: WordStyleDef } {
  const rawMap = new Map<string, WordStyleDef>();
  let defaultStyle: WordStyleDef = { fontSize: 11, color: '#111827', align: 'left', spaceBefore: 0, spaceAfter: 2, lineHeight: 1.12 };
  if (!stylesXml) return { styles: rawMap, defaultStyle };

  const doc = new DOMParser().parseFromString(stylesXml, 'application/xml');
  const docDefaults = byLocalName(doc, 'docDefaults')[0];
  if (docDefaults) {
    const dSz = Number(attrVal(byLocalName(docDefaults, 'sz')[0], 'val') || 0);
    if (dSz > 0) defaultStyle.fontSize = dSz / 2;
    const dClr = attrVal(byLocalName(docDefaults, 'color')[0], 'val');
    if (dClr && dClr !== 'auto') defaultStyle.color = cleanHex(dClr);
    const dSp = byLocalName(docDefaults, 'spacing')[0];
    if (dSp) {
      if (attrVal(dSp, 'after')) defaultStyle.spaceAfter = Math.min(12, Number(attrVal(dSp, 'after')) / 20);
      if (attrVal(dSp, 'line') && attrVal(dSp, 'lineRule') !== 'exact') {
        defaultStyle.lineHeight = Math.max(1.0, Math.min(1.4, Number(attrVal(dSp, 'line')) / 240));
      }
    }
  }

  let defaultParaStyleId = '';
  for (const st of byLocalName(doc, 'style')) {
    const id = attrVal(st, 'styleId');
    if (!id) continue;
    if (attrVal(st, 'type') === 'paragraph' && attrVal(st, 'default') === '1') {
      defaultParaStyleId = id;
    }
    const pPr = directChildren(st, 'pPr')[0];
    const rPr = directChildren(st, 'rPr')[0];
    const jc = pPr ? attrVal(byLocalName(pPr, 'jc')[0], 'val') : '';
    const sp = pPr ? byLocalName(pPr, 'spacing')[0] : undefined;
    const sz = rPr ? Number(attrVal(byLocalName(rPr, 'sz')[0], 'val') || 0) : 0;
    const clr = rPr ? attrVal(byLocalName(rPr, 'color')[0], 'val') : '';
    rawMap.set(id, {
      basedOn: attrVal(byLocalName(st, 'basedOn')[0], 'val') || undefined,
      bold: rPr && byLocalName(rPr, 'b').length > 0 ? toggleFlag(rPr, 'b', false) : undefined,
      italic: rPr && byLocalName(rPr, 'i').length > 0 ? toggleFlag(rPr, 'i', false) : undefined,
      underline: rPr && byLocalName(rPr, 'u').length > 0 ? toggleFlag(rPr, 'u', false) : undefined,
      strike: rPr && byLocalName(rPr, 'strike').length > 0 ? toggleFlag(rPr, 'strike', false) : undefined,
      fontSize: sz > 0 ? sz / 2 : undefined,
      color: clr && clr !== 'auto' ? cleanHex(clr) : undefined,
      align: jc === 'center' ? 'center' : jc === 'right' ? 'right' : jc === 'both' ? 'justify' : jc === 'left' ? 'left' : undefined,
      spaceBefore: sp && attrVal(sp, 'before') ? Number(attrVal(sp, 'before')) / 20 : undefined,
      spaceAfter: sp && attrVal(sp, 'after') ? Number(attrVal(sp, 'after')) / 20 : undefined,
    });
  }

  const resolved = new Map<string, WordStyleDef>();
  const resolve = (id: string, depth = 0): WordStyleDef => {
    if (resolved.has(id)) return resolved.get(id)!;
    const cur = rawMap.get(id) || {};
    const parent = cur.basedOn && depth < 8 ? resolve(cur.basedOn, depth + 1) : defaultStyle;
    const merged: WordStyleDef = { ...parent };
    for (const [k, v] of Object.entries(cur)) {
      if (v !== undefined) (merged as Record<string, unknown>)[k] = v;
    }
    resolved.set(id, merged);
    return merged;
  };
  for (const id of rawMap.keys()) resolve(id);
  if (defaultParaStyleId && resolved.has(defaultParaStyleId)) {
    defaultStyle = { ...defaultStyle, ...resolved.get(defaultParaStyleId)! };
  }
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
      lvlMap.set(attrVal(lvl, 'ilvl') || '0', attrVal(byLocalName(lvl, 'numFmt')[0], 'val') || 'decimal');
    }
    abstractMap.set(absId, lvlMap);
  }
  for (const num of byLocalName(doc, 'num')) {
    const numId = attrVal(num, 'numId');
    const absId = attrVal(byLocalName(num, 'abstractNumId')[0], 'val');
    const lvls = abstractMap.get(absId);
    if (lvls) for (const [ilvl, fmt] of lvls.entries()) map.set(`${numId}:${ilvl}`, fmt);
  }
  return map;
}

function formatListMarker(fmt: string, count: number, ilvl: number): string {
  if (fmt === 'bullet') return ilvl === 0 ? '\u2022 ' : ilvl === 1 ? '\u25E6 ' : '\u25AA ';
  if (fmt === 'lowerLetter') return `${String.fromCharCode(96 + ((count - 1) % 26) + 1)}. `;
  if (fmt === 'upperLetter') return `${String.fromCharCode(64 + ((count - 1) % 26) + 1)}. `;
  if (fmt === 'lowerRoman' || fmt === 'upperRoman') {
    const vals = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
    const syms = ['M', 'CM', 'D', 'CD', 'C', 'XC', 'L', 'XL', 'X', 'IX', 'V', 'IV', 'I'];
    let n = Math.max(1, Math.min(3999, count));
    let res = '';
    for (let i = 0; i < vals.length; i++) {
      while (n >= vals[i]) {
        res += syms[i];
        n -= vals[i];
      }
    }
    return `${fmt === 'lowerRoman' ? res.toLowerCase() : res}. `;
  }
  return `${count}. `;
}

function collectSafeRuns(root: Element, out: Element[]): void {
  for (const ch of Array.from(root.children)) {
    if (ch.localName === 'Fallback' || ch.localName === 'txbxContent' || ch.localName === 'anchor') continue;
    if (ch.localName === 'r') out.push(ch);
    else collectSafeRuns(ch, out);
  }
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
export async function wordToPdfEngine(
  file: File,
  opts: { pageSize?: 'A4' | 'LETTER'; onLog?: (msg: string) => void }
): Promise<{ blob: Blob; pageCount: number; previewThumbs: Blob[] }> {
  // SERVER_FIRST_BRIDGE_wordToPdfEngine
  try {
    return await convertOfficeToPdfServer(file, opts?.onLog);
  } catch (serverErr) {
    const reason = serverErr instanceof Error ? serverErr.message : 'Server unavailable';
    opts?.onLog?.(`Word->PDF: local LibreOffice server skipped (${reason}). Falling back to offline browser renderer...`);
  }

  try {
    return await convertOfficeToPdfServer(file, opts?.onLog);
  } catch (err) {
    opts?.onLog?.('Backend error (' + (err instanceof Error ? err.message : String(err)) + '), using local fallback...');
  }
  try {
    return await convertOfficeToPdfServer(file, opts.onLog);
  } catch (err) {
    opts.onLog?.('Backend error (' + (err instanceof Error ? err.message : String(err)) + '), using local browser fallback...');
  }
  ensurePdfMakeReady();
  const zip = await loadSafeOoxmlZip(file, 'word/document.xml');
  const docXml = await zip.file('word/document.xml')!.async('text');
  if (docXml.length > MAX_UNCOMPRESSED_BYTES) throw new Error('Document XML exceeds safe limit.');

  const { styles: stylesMap, defaultStyle } = parseWordStyles(
    zip.file('word/styles.xml') ? await zip.file('word/styles.xml')!.async('text') : null
  );
  const numFormats = parseNumberingFormats(
    zip.file('word/numbering.xml') ? await zip.file('word/numbering.xml')!.async('text') : null
  );
  const listCounters = new Map<string, number>();

  const docRelMap = parseRelsXml(
    zip.file('word/_rels/document.xml.rels') ? await zip.file('word/_rels/document.xml.rels')!.async('text') : null
  );

  const imageDataCache = new Map<string, string>();
  const getImageDataUrlByPath = async (path: string | undefined): Promise<string | null> => {
    if (!path || /^https?:\/\//i.test(path)) return null;
    if (imageDataCache.has(path)) return imageDataCache.get(path)!;
    if (!zip.file(path) || !/\.(png|jpe?g|webp|gif)$/i.test(path)) return null;
    const rawBlob = await zip.file(path)!.async('blob');
    if (/\.(png|jpe?g)$/i.test(path)) {
      const dataUrl = await blobToDataUrl(rawBlob);
      imageDataCache.set(path, dataUrl);
      return dataUrl;
    }
    const bmp = await createImageBitmap(rawBlob);
    const c = document.createElement('canvas');
    c.width = bmp.width;
    c.height = bmp.height;
    try {
      c.getContext('2d')!.drawImage(bmp, 0, 0);
      const dataUrl = await blobToDataUrl(await canvasToBlob(c, 'image/png'));
      imageDataCache.set(path, dataUrl);
      return dataUrl;
    } finally {
      bmp.close();
      releaseCanvas(c);
    }
  };

  const xmlDoc = new DOMParser().parseFromString(docXml, 'application/xml');
  const body = byLocalName(xmlDoc, 'body')[0];
  if (!body) throw new Error('Word document has no body element.');

  const sectPr = byLocalName(body, 'sectPr')[0];
  const pgSz = sectPr ? byLocalName(sectPr, 'pgSz')[0] : undefined;
  const isLandscape = attrVal(pgSz, 'orient') === 'landscape';
  const pgMar = sectPr ? byLocalName(sectPr, 'pgMar')[0] : undefined;
  const marL = Math.max(24, Math.min(72, Number(attrVal(pgMar, 'left') || 720) / 20));
  const marR = Math.max(24, Math.min(72, Number(attrVal(pgMar, 'right') || 720) / 20));
  const marT = Math.max(24, Math.min(72, Number(attrVal(pgMar, 'top') || 720) / 20));
  const marB = Math.max(24, Math.min(72, Number(attrVal(pgMar, 'bottom') || 720) / 20));
  const pageW = opts.pageSize === 'LETTER' ? (isLandscape ? 792 : 612) : isLandscape ? 841.89 : 595.28;
  const contentW = pageW - marL - marR;

  const convertParagraph = async (
    p: Element,
    inTable = false,
    rels: Map<string, string> = docRelMap,
    isFirstInCell = false
  ): Promise<Record<string, unknown>[]> => {
    const blocks: Record<string, unknown>[] = [];
    const pPr = directChildren(p, 'pPr')[0];
    const styleId = pPr ? attrVal(byLocalName(pPr, 'pStyle')[0], 'val') : '';
    const st = styleId && stylesMap.has(styleId) ? stylesMap.get(styleId)! : defaultStyle;
    const isHeading = /heading|title/i.test(styleId);

    const jcVal = pPr ? attrVal(byLocalName(pPr, 'jc')[0], 'val') : '';
    const align = jcVal === 'center' ? 'center' : jcVal === 'right' ? 'right' : jcVal === 'both' ? 'justify' : st.align || 'left';
    const sp = pPr ? byLocalName(pPr, 'spacing')[0] : undefined;
    const rawBefore = sp && attrVal(sp, 'before') ? Math.min(20, Number(attrVal(sp, 'before')) / 20) : st.spaceBefore ?? (isHeading ? 6 : 0);
    const spaceBefore = isFirstInCell ? 0 : rawBefore;
    const spaceAfter = sp && attrVal(sp, 'after') ? Math.min(20, Number(attrVal(sp, 'after')) / 20) : st.spaceAfter ?? (inTable ? 1 : isHeading ? 3 : 2);
    const ind = pPr ? byLocalName(pPr, 'ind')[0] : undefined;
    const leftIndent = Math.min(140, Number(attrVal(ind, 'left') || 0) / 20);

    const tabDefs = pPr ? byLocalName(pPr, 'tab') : [];
    const getTabLeader = (tabIdx: number): string => {
      const td = tabDefs[tabIdx] || tabDefs[tabDefs.length - 1];
      const leader = td ? attrVal(td, 'leader').toLowerCase() : '';
      if (leader === 'dot') return '....................................';
      if (leader === 'underscore' || leader === 'heavy' || leader === 'hyphen') return '__________________________';
      return '';
    };

    let listPrefix = '';
    const numPr = pPr ? byLocalName(pPr, 'numPr')[0] : undefined;
    if (numPr) {
      const ilvl = attrVal(byLocalName(numPr, 'ilvl')[0], 'val') || '0';
      const numId = attrVal(byLocalName(numPr, 'numId')[0], 'val') || '1';
      const fmt = numFormats.get(`${numId}:${ilvl}`) || 'bullet';
      const key = `${numId}:${ilvl}`;
      const count = (listCounters.get(key) || 0) + 1;
      listCounters.set(key, count);
      listPrefix = formatListMarker(fmt, count, Number(ilvl) || 0);
    } else if (isHeading) {
      listCounters.clear();
    }

    const rightFloatingTextRuns: Record<string, unknown>[] = [];
    const blockFloatingTextRuns: Record<string, unknown>[] = [];
    for (const anchor of byLocalName(p, 'anchor')) {
      const posH = byLocalName(anchor, 'positionH')[0];
      const hAlign = byLocalName(posH || anchor, 'align')[0]?.textContent || '';
      const dxPt = Number(byLocalName(posH || anchor, 'posOffset')[0]?.textContent || 0) / 12700;
      const isRightSide = hAlign === 'right' || dxPt > contentW * 0.45;
      const isCentered = hAlign === 'center' || (!isRightSide && dxPt > contentW * 0.25);

      const txbx = byLocalName(anchor, 'txbxContent')[0];
      if (txbx) {
        const txt = normalizeUnicodeSymbols(
          byLocalName(txbx, 'p').map((bp) => byLocalName(bp, 't').map((t) => t.textContent || '').join('')).join('\n').trim()
        );
        if (txt) {
          const fSz = Number(attrVal(byLocalName(txbx, 'sz')[0], 'val') || 0);
          const fontSize = fSz > 0 ? fSz / 2 : st.fontSize || 11;
          const bold = byLocalName(txbx, 'b').length > 0;
          const item = { text: txt, bold, fontSize, color: '#111827' };
          if (isRightSide) rightFloatingTextRuns.push(item);
          else blockFloatingTextRuns.push(item);
        }
        continue;
      }

      const blip = byLocalName(anchor, 'blip')[0];
      if (blip) {
        const dataUrl = await getImageDataUrlByPath(rels.get(attrVal(blip, 'embed')));
        if (dataUrl) {
          const extent = byLocalName(anchor, 'extent')[0];
          const wPt = extent ? Math.max(24, Math.min(440, Number(extent.getAttribute('cx') || 0) / 12700)) : 120;
          const hPt = extent ? Math.max(24, Math.min(280, Number(extent.getAttribute('cy') || 0) / 12700)) : 90;
          blocks.push({
            image: dataUrl,
            fit: [wPt, hPt],
            alignment: isRightSide ? 'right' : isCentered ? 'center' : 'left',
            margin: [0, 2, 0, 3],
          });
        }
      }
    }

    const runs: Element[] = [];
    collectSafeRuns(p, runs);
    const tabGroups: Array<Array<Record<string, unknown>>> = [[]];
    let tabCount = 0;
    let hasPageBreak = false;

    if (listPrefix) {
      tabGroups[0].push({ text: listPrefix, bold: true, fontSize: st.fontSize || 11 });
    }

    for (const r of runs) {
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

      for (const blip of byLocalName(r, 'blip')) {
        const dataUrl = await getImageDataUrlByPath(rels.get(attrVal(blip, 'embed')));
        if (dataUrl) {
          const extent = byLocalName(r, 'extent')[0];
          const wPt = extent ? Math.max(24, Math.min(440, Number(extent.getAttribute('cx') || 0) / 12700)) : 200;
          const hPt = extent ? Math.max(24, Math.min(280, Number(extent.getAttribute('cy') || 0) / 12700)) : 160;
          blocks.push({ image: dataUrl, fit: [wPt, hPt], alignment: align === 'right' ? 'right' : align === 'center' ? 'center' : 'left', margin: [0, 2, 0, 2] });
        }
      }

      for (const child of Array.from(r.children)) {
        if (child.localName === 't' && child.textContent) {
          tabGroups[tabGroups.length - 1].push({
            text: normalizeUnicodeSymbols(child.textContent),
            bold,
            italics,
            decoration,
            fontSize,
            color: link ? '#1D4ED8' : color,
            background,
            link,
          });
        } else if (child.localName === 'tab') {
          const leaderStr = getTabLeader(tabCount);
          tabCount++;
          if (leaderStr) {
            tabGroups[tabGroups.length - 1].push({ text: ` ${leaderStr}`, fontSize, color: '#334155' });
          } else {
            tabGroups.push([]);
          }
        } else if (child.localName === 'br') {
          if (attrVal(child, 'type') === 'page') hasPageBreak = true;
          else tabGroups[tabGroups.length - 1].push({ text: '\n', fontSize });
        }
      }
    }

    if (hasPageBreak) {
      blocks.push({ text: '', pageBreak: 'before' });
    }

    if (blockFloatingTextRuns.length > 0) {
      blocks.push({ text: blockFloatingTextRuns, alignment: 'left', margin: [0, 1, 0, 2] });
    }

    const hasBottomBorder = Boolean(pPr && byLocalName(pPr, 'pBdr').some((b) => byLocalName(b, 'bottom').length > 0));
    const nonEmptyTabs = tabGroups.filter((g) => g.some((item) => String(item.text || '').trim().length > 0));

    if (rightFloatingTextRuns.length > 0 && nonEmptyTabs.length > 0) {
      blocks.push({
        columns: [
          { text: nonEmptyTabs.flat(), width: '*' },
          { text: rightFloatingTextRuns, width: 'auto', alignment: 'right' },
        ],
        margin: [leftIndent, spaceBefore, 0, spaceAfter],
      });
    } else if (rightFloatingTextRuns.length > 0) {
      blocks.push({
        text: rightFloatingTextRuns,
        alignment: 'right',
        margin: [0, spaceBefore, 0, spaceAfter],
      });
    } else if (nonEmptyTabs.length >= 2) {
      blocks.push({
        columns: [
          { text: nonEmptyTabs[0], width: '*' },
          { text: nonEmptyTabs.slice(1).flat(), width: 'auto', alignment: 'right' },
        ],
        margin: [leftIndent, spaceBefore, 0, spaceAfter],
      });
    } else if (nonEmptyTabs.length === 1) {
      blocks.push({ text: nonEmptyTabs[0], alignment: align, margin: [leftIndent, spaceBefore, 0, hasBottomBorder ? 2 : spaceAfter] });
    }

    if (hasBottomBorder) {
      blocks.push({ canvas: [{ type: 'line', x1: 0, y1: 0, x2: contentW, y2: 0, lineWidth: 0.75, lineColor: '#475569' }], margin: [0, 2, 0, 4] });
    } else if (!inTable && blocks.length === 0) {
      blocks.push({ text: ' ', fontSize: 5, margin: [0, 0, 0, 1] });
    }
    return blocks;
  };

  const convertTable = async (tbl: Element): Promise<Record<string, unknown> | null> => {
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
    const defaultBorder = borderVals.length === 0 || borderVals.some((v) => v && v !== 'none' && v !== 'nil');
    const insideH = isBorderSet(tblBorders, 'insideH', defaultBorder);
    const insideV = isBorderSet(tblBorders, 'insideV', defaultBorder);

    const gridCols = byLocalName(tbl, 'gridCol').map((g) => Number(attrVal(g, 'w') || 1000));
    const totalGrid = gridCols.reduce((a, b) => a + b, 0) || 1;
    const rows = directChildren(tbl, 'tr');
    const colCount = Math.max(1, gridCols.length || Math.max(...rows.map((r) => directChildren(r, 'tc').length)));
    const hasExplicitHeader = rows.length > 0 && byLocalName(rows[0], 'tblHeader').length > 0;

    let widths: string[];
    if (gridCols.length === colCount) {
      const pcts = gridCols.map((w) => Math.max(4, Math.round((w / totalGrid) * 100)));
      const diff = 100 - pcts.reduce((a, b) => a + b, 0);
      let maxIdx = 0;
      for (let i = 1; i < pcts.length; i++) if (pcts[i] > pcts[maxIdx]) maxIdx = i;
      pcts[maxIdx] = Math.max(4, pcts[maxIdx] + diff);
      widths = pcts.map((p) => `${p}%`);
    } else {
      widths = Array.from({ length: colCount }, () => '*');
    }

    let totalChars = 0;
    const grid: Array<Array<{ cell: Record<string, unknown>; isMergeStart: boolean; isMergeCont: boolean }>> = [];
    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const tcs = directChildren(rows[rIdx], 'tc');
      const rowSlots: Array<{ cell: Record<string, unknown>; isMergeStart: boolean; isMergeCont: boolean }> = [];
      let colCursor = 0;
      for (const tc of tcs) {
        const span = Math.max(1, Number(attrVal(byLocalName(tc, 'gridSpan')[0], 'val') || 1));
        const vMerge = byLocalName(tc, 'vMerge')[0];
        const isMergeStart = Boolean(vMerge && attrVal(vMerge, 'val') === 'restart');
        const isMergeCont = Boolean(vMerge && attrVal(vMerge, 'val') !== 'restart');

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
        const fillColor = shd && shd !== 'auto' ? cleanHex(shd, '#FFFFFF') : hasExplicitHeader && rIdx === 0 ? '#F1F5F9' : undefined;

        const cellStack: Record<string, unknown>[] = [];
        if (!isMergeCont) {
          totalChars += (tc.textContent || '').length;
          let firstPara = true;
          for (const ch of Array.from(tc.children)) {
            if (ch.localName === 'p') {
              cellStack.push(...(await convertParagraph(ch, true, docRelMap, firstPara)));
              firstPara = false;
            } else if (ch.localName === 'tbl') {
              const nested = await convertTable(ch);
              if (nested) cellStack.push(nested);
            }
          }
        }

        rowSlots.push({
          cell: {
            stack: cellStack.length ? cellStack : [{ text: '' }],
            colSpan: span > 1 ? span : undefined,
            fillColor,
            border: borders,
          },
          isMergeStart,
          isMergeCont,
        });
        for (let s = 1; s < span; s++) rowSlots.push({ cell: {}, isMergeStart: false, isMergeCont: false });
        colCursor += span;
      }
      while (rowSlots.length < colCount) {
        rowSlots.push({ cell: { text: '', border: [defaultBorder, defaultBorder, defaultBorder, defaultBorder] }, isMergeStart: false, isMergeCont: false });
      }
      grid.push(rowSlots.slice(0, colCount));
    }

    for (let r = 0; r < grid.length; r++) {
      for (let c = 0; c < colCount; c++) {
        if (grid[r][c].isMergeStart) {
          let span = 1;
          while (r + span < grid.length && grid[r + span][c].isMergeCont) {
            grid[r + span][c].cell = {};
            span++;
          }
          if (span > 1) grid[r][c].cell.rowSpan = span;
        }
      }
    }

    const tableBody = grid.map((r) => r.map((slot) => slot.cell));
    if (!tableBody.length) return null;

    return {
      table: {
        widths,
        body: tableBody,
        dontBreakRows: tableBody.length <= 24 && totalChars < 950,
      },
      layout: {
        hLineWidth: () => 0.65,
        vLineWidth: () => 0.65,
        hLineColor: () => '#64748B',
        vLineColor: () => '#64748B',
        paddingLeft: () => 5,
        paddingRight: () => 5,
        paddingTop: () => 3,
        paddingBottom: () => 3,
      },
      margin: [0, 3, 0, 4],
    };
  };

  const content: Record<string, unknown>[] = [];
  const flattenBody = (root: Element): Element[] => {
    const out: Element[] = [];
    for (const ch of Array.from(root.children)) {
      if (ch.localName === 'p' || ch.localName === 'tbl') out.push(ch);
      else if (ch.localName === 'sdt') {
        const sc = byLocalName(ch, 'sdtContent')[0];
        if (sc) out.push(...flattenBody(sc));
      }
    }
    return out;
  };

  for (const node of flattenBody(body)) {
    if (node.localName === 'p') {
      content.push(...(await convertParagraph(node, false)));
    } else if (node.localName === 'tbl') {
      const tblBlock = await convertTable(node);
      if (tblBlock) content.push(tblBlock);
    }
  }

  const buildMarginPart = async (pattern: RegExp, margin: [number, number, number, number]): Promise<Record<string, unknown> | undefined> => {
    const key = Object.keys(zip.files).find((k) => pattern.test(k));
    if (!key) return undefined;
    const partRelsPath = key.replace('word/', 'word/_rels/') + '.rels';
    const partRels = parseRelsXml(zip.file(partRelsPath) ? await zip.file(partRelsPath)!.async('text') : null);
    const doc = new DOMParser().parseFromString(await zip.file(key)!.async('text'), 'application/xml');
    const stack: Record<string, unknown>[] = [];
    for (const p of byLocalName(doc, 'p')) {
      stack.push(...(await convertParagraph(p, true, partRels, true)));
    }
    return stack.length ? { stack, margin } : undefined;
  };

  const headerObj = await buildMarginPart(/^word\/header\d+\.xml$/i, [marL, 10, marR, 0]);
  const footerObj = await buildMarginPart(/^word\/footer\d+\.xml$/i, [marL, 0, marR, 10]);

  const docDef: Record<string, unknown> = {
    pageSize: opts.pageSize === 'LETTER' ? 'LETTER' : 'A4',
    pageOrientation: isLandscape ? 'landscape' : 'portrait',
    pageMargins: [marL, headerObj ? Math.max(marT, 48) : marT, marR, footerObj ? Math.max(marB, 42) : marB],
    defaultStyle: { font: 'Roboto', fontSize: defaultStyle.fontSize || 11, color: defaultStyle.color || '#111827', lineHeight: defaultStyle.lineHeight || 1.12 },
    header: headerObj,
    footer: footerObj,
    content: content.length ? content : [{ text: '' }],
  };

  const pdfBlob = await new Promise<Blob>((resolve, reject) => {
    try {
      pdfMake.createPdf(docDef as unknown as TDocumentDefinitions).getBlob((b: Blob) => resolve(b));
    } catch (e) {
      reject(e instanceof Error ? e : new Error('pdfmake failed to compile document.'));
    }
  });

  const previewThumbs: Blob[] = [];
  const pdfjs = getPdfJs();
  const rendered = await pdfjs.getDocument({ data: await pdfBlob.arrayBuffer() }).promise;
  const pageCount = rendered.numPages;
  try {
    for (let i = 1; i <= Math.min(6, pageCount); i++) {
      const p = await rendered.getPage(i);
      const canvas = document.createElement('canvas');
      try {
        const vp = p.getViewport({ scale: 1.1 });
        canvas.width = Math.round(vp.width);
        canvas.height = Math.round(vp.height);
        const ctx = canvas.getContext('2d')!;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await p.render({ canvasContext: ctx, viewport: vp, canvas } as Parameters<typeof p.render>[0]).promise;
        previewThumbs.push(await canvasToBlob(canvas, 'image/jpeg', 0.78));
      } finally {
        p.cleanup();
        releaseCanvas(canvas);
      }
    }
  } finally {
    await rendered.destroy();
  }

  opts.onLog?.(`Built UTF-8 vector PDF (${pageCount} page(s)) with native styles, tables, and headers.`);
  return { blob: pdfBlob, pageCount, previewThumbs };
}
function parseThemeColors(themeXml: string | null): Record<string, string> {
  const map: Record<string, string> = {
    dk1: '111827', tx1: '111827', lt1: 'FFFFFF', bg1: 'FFFFFF',
    dk2: '1E293B', tx2: '1E293B', lt2: 'F1F5F9', bg2: 'F1F5F9',
    accent1: '2563EB', accent2: '059669', accent3: 'D97706', accent4: '7C3AED', accent5: '0891B2', accent6: 'DC2626',
  };
  if (!themeXml) return map;
  const doc = new DOMParser().parseFromString(themeXml, 'application/xml');
  const clrScheme = byLocalName(doc, 'clrScheme')[0];
  if (!clrScheme) return map;
  for (const child of Array.from(clrScheme.children)) {
    const srgb = byLocalName(child, 'srgbClr')[0]?.getAttribute('val');
    const sys = byLocalName(child, 'sysClr')[0]?.getAttribute('lastClr');
    const val = srgb || sys;
    if (val && /^[0-9a-fA-F]{6}$/.test(val)) map[child.localName] = val;
  }
  map.tx1 = map.dk1;
  map.bg1 = map.lt1;
  map.tx2 = map.dk2;
  map.bg2 = map.lt2;
  return map;
}

function resolvePptxColor(el: Element | undefined, theme: Record<string, string>, fallback: string): string {
  if (!el) return fallback;
  const srgb = byLocalName(el, 'srgbClr')[0]?.getAttribute('val');
  if (srgb && /^[0-9a-fA-F]{6}$/.test(srgb)) return `#${srgb}`;
  const scheme = byLocalName(el, 'schemeClr')[0]?.getAttribute('val');
  if (scheme && theme[scheme]) return `#${theme[scheme]}`;
  return fallback;
}

function wrapCanvasLines(ctx: CanvasRenderingContext2D, text: string, maxWidth: number): string[] {
  const words = text.split(/\s+/).filter(Boolean);
  if (words.length === 0) return [''];
  const lines: string[] = [];
  let current = words[0];
  for (let i = 1; i < words.length; i++) {
    const candidate = `${current} ${words[i]}`;
    if (ctx.measureText(candidate).width <= maxWidth) current = candidate;
    else {
      lines.push(current);
      current = words[i];
    }
  }
  lines.push(current);
  return lines;
}

export async function powerpointToPdfEngine(
  file: File,
  opts: { onLog?: (msg: string) => void }
): Promise<{ blob: Blob; slideCount: number; previewThumbs: Blob[] }> {
  // SERVER_FIRST_BRIDGE_powerpointToPdfEngine
  try {
    const srv = await convertOfficeToPdfServer(file, opts?.onLog);
    return { blob: srv.blob, slideCount: srv.pageCount, previewThumbs: srv.previewThumbs };
  } catch (serverErr) {
    const reason = serverErr instanceof Error ? serverErr.message : 'Server unavailable';
    opts?.onLog?.(`PPTX->PDF: local LibreOffice server skipped (${reason}). Falling back to offline browser renderer...`);
  }

  try {
    const srv = await convertOfficeToPdfServer(file, opts?.onLog);
    return { blob: srv.blob, slideCount: srv.pageCount, previewThumbs: srv.previewThumbs };
  } catch (err) {
    opts?.onLog?.('Backend error (' + (err instanceof Error ? err.message : String(err)) + '), using local fallback...');
  }
  try {
    const res = await convertOfficeToPdfServer(file, opts.onLog);
    return { blob: res.blob, slideCount: res.pageCount, previewThumbs: res.previewThumbs };
  } catch (err) {
    opts.onLog?.('Backend error (' + (err instanceof Error ? err.message : String(err)) + '), using local browser fallback...');
  }
  const zip = await loadSafeOoxmlZip(file, 'ppt/presentation.xml');
  const slidePaths = Object.keys(zip.files)
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
    .sort((a, b) => parseInt(a.match(/(\d+)/)?.[1] || '0', 10) - parseInt(b.match(/(\d+)/)?.[1] || '0', 10));

  if (slidePaths.length === 0) throw new Error('No slides found inside PPTX archive.');

  const theme = parseThemeColors(zip.file('ppt/theme/theme1.xml') ? await zip.file('ppt/theme/theme1.xml')!.async('text') : null);
  const presXml = await zip.file('ppt/presentation.xml')!.async('text');
  const presDoc = new DOMParser().parseFromString(presXml, 'application/xml');
  const sldSz = byLocalName(presDoc, 'sldSz')[0];
  const emuW = Number(sldSz?.getAttribute('cx') || 12192000);
  const emuH = Number(sldSz?.getAttribute('cy') || 6858000);

  const canvasW = 1440;
  const canvasH = Math.max(540, Math.round((emuH / emuW) * canvasW));
  const scaleX = canvasW / emuW;
  const scaleY = canvasH / emuH;

  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(sanitizeFileName(file.name, 'Presentation'));
  const searchFont = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const previewThumbs: Blob[] = [];

  for (let idx = 0; idx < slidePaths.length; idx++) {
    const slidePath = slidePaths[idx];
    const slideXml = await zip.file(slidePath)!.async('text');
    const slideDoc = new DOMParser().parseFromString(slideXml, 'application/xml');
    const relPath = slidePath.replace('ppt/slides/', 'ppt/slides/_rels/') + '.rels';
    const relMap = new Map<string, string>();
    if (zip.file(relPath)) {
      const relDoc = new DOMParser().parseFromString(await zip.file(relPath)!.async('text'), 'application/xml');
      for (const rel of byLocalName(relDoc, 'Relationship')) {
        const id = rel.getAttribute('Id') || '';
        const target = rel.getAttribute('Target') || '';
        if (id && target) relMap.set(id, target.replace(/^\.\.\//, 'ppt/'));
      }
    }

    const canvas = document.createElement('canvas');
    canvas.width = canvasW;
    canvas.height = canvasH;
    const ctx = canvas.getContext('2d')!;
    const searchableItems: Array<{ text: string; x: number; y: number; size: number }> = [];

    try {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvasW, canvasH);
      const bgFill = byLocalName(slideDoc, 'bg')[0];
      if (bgFill) {
        ctx.fillStyle = resolvePptxColor(bgFill, theme, '#ffffff');
        ctx.fillRect(0, 0, canvasW, canvasH);
      }

      const renderTree = async (container: Element, ox: number, oy: number, sx: number, sy: number): Promise<void> => {
        for (const node of Array.from(container.children)) {
          if (node.localName === 'grpSp') {
            const xfrm = byLocalName(node, 'xfrm')[0];
            const off = xfrm ? byLocalName(xfrm, 'off')[0] : undefined;
            const ext = xfrm ? byLocalName(xfrm, 'ext')[0] : undefined;
            const chOff = xfrm ? byLocalName(xfrm, 'chOff')[0] : undefined;
            const chExt = xfrm ? byLocalName(xfrm, 'chExt')[0] : undefined;
            const gx = ox + Number(off?.getAttribute('x') || 0) * sx;
            const gy = oy + Number(off?.getAttribute('y') || 0) * sy;
            const nsx = chExt && Number(chExt.getAttribute('cx')) ? (Number(ext?.getAttribute('cx') || 1) / Number(chExt.getAttribute('cx'))) * sx : sx;
            const nsy = chExt && Number(chExt.getAttribute('cy')) ? (Number(ext?.getAttribute('cy') || 1) / Number(chExt.getAttribute('cy'))) * sy : sy;
            const cox = Number(chOff?.getAttribute('x') || 0) * nsx;
            const coy = Number(chOff?.getAttribute('y') || 0) * nsy;
            await renderTree(node, gx - cox, gy - coy, nsx, nsy);
          } else if (node.localName === 'pic') {
            const blip = byLocalName(node, 'blip')[0];
            const embedId = blip?.getAttribute('r:embed') || blip?.getAttribute('embed') || '';
            const mediaPath = relMap.get(embedId);
            const off = byLocalName(node, 'off')[0];
            const ext = byLocalName(node, 'ext')[0];
            if (mediaPath && zip.file(mediaPath) && off && ext) {
              const bmp = await createImageBitmap(await zip.file(mediaPath)!.async('blob'));
              ctx.drawImage(
                bmp,
                ox + Number(off.getAttribute('x') || 0) * sx,
                oy + Number(off.getAttribute('y') || 0) * sy,
                Number(ext.getAttribute('cx') || 0) * sx,
                Number(ext.getAttribute('cy') || 0) * sy
              );
              bmp.close();
            }
          } else if (node.localName === 'graphicFrame') {
            const tbl = byLocalName(node, 'tbl')[0];
            const off = byLocalName(node, 'off')[0];
            if (tbl && off) {
              const tx0 = ox + Number(off.getAttribute('x') || 0) * sx;
              let ty = oy + Number(off.getAttribute('y') || 0) * sy;
              const colWs = byLocalName(tbl, 'gridCol').map((c) => Number(c.getAttribute('w') || 1500000) * sx);
              const trs = directChildren(tbl, 'tr');
              for (let r = 0; r < trs.length; r++) {
                const rh = Math.max(32, Number(trs[r].getAttribute('h') || 400000) * sy);
                const tcs = directChildren(trs[r], 'tc');
                let cx = tx0;
                for (let c = 0; c < tcs.length; c++) {
                  const cw = colWs[c] || 180;
                  const fill = resolvePptxColor(byLocalName(tcs[c], 'tcPr')[0], theme, r === 0 ? '#E2E8F0' : '#FFFFFF');
                  ctx.fillStyle = fill;
                  ctx.fillRect(cx, ty, cw, rh);
                  ctx.strokeStyle = '#64748B';
                  ctx.lineWidth = 1.2;
                  ctx.strokeRect(cx, ty, cw, rh);
                  const cellTxt = byLocalName(tcs[c], 't').map((t) => t.textContent || '').join(' ').trim();
                  if (cellTxt) {
                    ctx.font = `${r === 0 ? 'bold ' : ''}18px sans-serif`;
                    ctx.fillStyle = '#111827';
                    ctx.fillText(cellTxt.slice(0, 60), cx + 8, ty + 24, cw - 16);
                    searchableItems.push({ text: cellTxt, x: (cx + 8) / 2, y: (canvasH - ty - 24) / 2, size: 9 });
                  }
                  cx += cw;
                }
                ty += rh;
              }
            }
          } else if (node.localName === 'sp' || node.localName === 'cxnSp') {
            const off = byLocalName(node, 'off')[0];
            const ext = byLocalName(node, 'ext')[0];
            const x = ox + Number(off?.getAttribute('x') || 600000) * sx;
            let y = oy + Number(off?.getAttribute('y') || 600000) * sy;
            const w = Math.max(24, Number(ext?.getAttribute('cx') || 9000000) * sx);
            const h = Math.max(12, Number(ext?.getAttribute('cy') || 1000000) * sy);
            const spPr = byLocalName(node, 'spPr')[0];
            if (spPr && byLocalName(spPr, 'solidFill').length > 0) {
              ctx.fillStyle = resolvePptxColor(byLocalName(spPr, 'solidFill')[0], theme, '#FFFFFF');
              ctx.fillRect(x, y, w, h);
            }
            const ln = spPr ? byLocalName(spPr, 'ln')[0] : undefined;
            if (ln && byLocalName(ln, 'solidFill').length > 0) {
              ctx.strokeStyle = resolvePptxColor(byLocalName(ln, 'solidFill')[0], theme, '#475569');
              ctx.lineWidth = Math.max(1, Number(ln.getAttribute('w') || 12700) / 12700);
              ctx.strokeRect(x, y, w, h);
            }

            let bulletIdx = 0;
            for (const p of byLocalName(node, 'p')) {
              const rawText = byLocalName(p, 't').map((t) => t.textContent || '').join('');
              if (!rawText.trim()) { y += 14; continue; }
              const pPr = directChildren(p, 'pPr')[0];
              const algn = pPr?.getAttribute('algn') || 'l';
              const hasBullet = pPr && (byLocalName(pPr, 'buChar').length > 0 || byLocalName(pPr, 'buAutoNum').length > 0);
              if (hasBullet) bulletIdx++;
              const prefix = hasBullet ? (byLocalName(pPr!, 'buAutoNum').length > 0 ? `${bulletIdx}. ` : '\u2022 ') : '';
              const rPr = byLocalName(p, 'rPr')[0];
              const fontPx = Math.max(14, Math.min(64, Math.round((Number(rPr?.getAttribute('sz') || 1800) / 100) * 1.45)));
              ctx.font = `${rPr?.getAttribute('b') === '1' ? 'bold ' : ''}${rPr?.getAttribute('i') === '1' ? 'italic ' : ''}${fontPx}px sans-serif`;
              ctx.fillStyle = resolvePptxColor(rPr, theme, '#111827');

              for (const line of wrapCanvasLines(ctx, `${prefix}${rawText.trim()}`, Math.max(40, w - 16))) {
                const lw = ctx.measureText(line).width;
                const tx = algn === 'ctr' ? x + Math.max(8, (w - lw) / 2) : algn === 'r' ? x + Math.max(8, w - lw - 8) : x + 8;
                ctx.fillText(line, tx, y + fontPx);
                searchableItems.push({ text: line, x: tx / 2, y: Math.max(10, (canvasH - (y + fontPx)) / 2), size: Math.max(6, fontPx / 2) });
                y += Math.round(fontPx * 1.32);
              }
              y += 6;
            }
          }
        }
      };

      const spTree = byLocalName(slideDoc, 'spTree')[0];
      if (spTree) await renderTree(spTree, 0, 0, scaleX, scaleY);

      const jpgImg = await pdfDoc.embedJpg(await (await canvasToBlob(canvas, 'image/jpeg', 0.9)).arrayBuffer());
      const pdfPage = pdfDoc.addPage([canvasW / 2, canvasH / 2]);
      pdfPage.drawImage(jpgImg, { x: 0, y: 0, width: canvasW / 2, height: canvasH / 2 });
      for (const item of searchableItems) {
        const safeStr = item.text.replace(/[^\x20-\xFF]/g, ' ').trim();
        if (safeStr) {
          pdfPage.drawText(safeStr, { x: item.x, y: item.y, size: item.size, font: searchFont, opacity: 0 });
        }
      }

      if (previewThumbs.length < 10) previewThumbs.push(await canvasToBlob(canvas, 'image/jpeg', 0.72));
      opts.onLog?.(`Converted slide ${idx + 1}/${slidePaths.length} with searchable text`);
      await yieldToMain();
    } finally {
      releaseCanvas(canvas);
    }
  }

  const bytes = await pdfDoc.save();
  return { blob: new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), slideCount: slidePaths.length, previewThumbs };
}
function mulMat2d(m1: number[], m2: number[]): number[] {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function transformPt(ctm: number[], x: number, y: number): [number, number] {
  return [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]];
}

function unitSquareBounds(ctm: number[], pageH: number): { xLeft: number; yTop: number; wPt: number; hPt: number } {
  const pts = [
    transformPt(ctm, 0, 0),
    transformPt(ctm, 1, 0),
    transformPt(ctm, 0, 1),
    transformPt(ctm, 1, 1),
  ];
  const xs = pts.map((p) => p[0]);
  const ys = pts.map((p) => p[1]);
  const minX = Math.min(...xs);
  const maxX = Math.max(...xs);
  const minY = Math.min(...ys);
  const maxY = Math.max(...ys);
  return {
    xLeft: minX,
    yTop: Math.max(0, pageH - maxY),
    wPt: maxX - minX,
    hPt: maxY - minY,
  };
}

interface ExtractedFigure {
  xLeft: number;
  xRight: number;
  yTop: number;
  yBot: number;
  bytes: Uint8Array;
  wPx: number;
  hPx: number;
}

interface GraphicStroke {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  nonAxis: boolean;
  compactBox: boolean;
  isHorizRule: boolean;
}

async function decodeImageObjToJpeg(imgObj: Record<string, unknown> | null): Promise<{ bytes: Uint8Array; wPx: number; hPx: number } | null> {
  if (!imgObj) return null;
  const bmp = imgObj.bitmap as ImageBitmap | undefined;
  const iw = Number(bmp?.width || imgObj.width || 0);
  const ih = Number(bmp?.height || imgObj.height || 0);
  if (iw < 24 || ih < 24) return null;

  const c = document.createElement('canvas');
  c.width = iw;
  c.height = ih;
  const ctx = c.getContext('2d')!;
  try {
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, iw, ih);
    if (bmp) {
      ctx.drawImage(bmp, 0, 0);
      return { bytes: new Uint8Array(await (await canvasToBlob(c, 'image/jpeg', 0.9)).arrayBuffer()), wPx: iw, hPx: ih };
    }
    if (imgObj.data instanceof Uint8ClampedArray || imgObj.data instanceof Uint8Array) {
      const raw = imgObj.data;
      const rgba = new Uint8ClampedArray(iw * ih * 4);
      if (raw.length === iw * ih * 4) {
        rgba.set(raw);
      } else if (raw.length === iw * ih * 3) {
        for (let p = 0, q = 0; p < raw.length; p += 3, q += 4) {
          rgba[q] = raw[p]; rgba[q + 1] = raw[p + 1]; rgba[q + 2] = raw[p + 2]; rgba[q + 3] = 255;
        }
      } else {
        return null;
      }
      const tmp = document.createElement('canvas');
      tmp.width = iw;
      tmp.height = ih;
      try {
        tmp.getContext('2d')!.putImageData(new ImageData(rgba, iw, ih), 0, 0);
        ctx.drawImage(tmp, 0, 0);
        return { bytes: new Uint8Array(await (await canvasToBlob(c, 'image/jpeg', 0.9)).arrayBuffer()), wPx: iw, hPx: ih };
      } finally {
        releaseCanvas(tmp);
      }
    }
    return null;
  } finally {
    releaseCanvas(c);
  }
}

async function extractFiguresAfterRender(
  page: Awaited<ReturnType<Awaited<ReturnType<ReturnType<typeof getPdfJs>['getDocument']>['promise']>['getPage']>>,
  renderedCanvas: HTMLCanvasElement,
  renderScale: number,
  pageW: number,
  pageH: number,
  OPS: Record<string, number>
): Promise<{ figures: ExtractedFigure[]; strokes: GraphicStroke[] }> {
  const opList = await page.getOperatorList();
  const stack: number[][] = [];
  let ctm = [1, 0, 0, 1, 0, 0];
  const figures: ExtractedFigure[] = [];
  const graphicStrokes: GraphicStroke[] = [];

  const addRasterBox = async (xLeft: number, yTop: number, wPt: number, hPt: number, objId?: string, inlineObj?: Record<string, unknown>) => {
    if (wPt < 24 || hPt < 24 || wPt > pageW * 0.96 || hPt > pageH * 0.93) return;
    if (figures.some((f) => Math.abs(f.yTop - yTop) < 6 && Math.abs(f.xLeft - xLeft) < 6)) return;

    let imgObj: Record<string, unknown> | null = inlineObj || null;
    if (!imgObj && objId) {
      try {
        if (page.objs.has(objId)) imgObj = page.objs.get(objId) as Record<string, unknown>;
        else if (page.commonObjs.has(objId)) imgObj = page.commonObjs.get(objId) as Record<string, unknown>;
      } catch {
        imgObj = null;
      }
    }

    const decoded = await decodeImageObjToJpeg(imgObj);
    if (decoded) {
      figures.push({ xLeft, xRight: xLeft + wPt, yTop, yBot: yTop + hPt, ...decoded });
      return;
    }

    const cx = Math.max(0, Math.floor(xLeft * renderScale));
    const cy = Math.max(0, Math.floor(yTop * renderScale));
    const cw = Math.min(renderedCanvas.width - cx, Math.ceil(wPt * renderScale));
    const ch = Math.min(renderedCanvas.height - cy, Math.ceil(hPt * renderScale));
    if (cw >= 32 && ch >= 32) {
      const crop = document.createElement('canvas');
      crop.width = cw;
      crop.height = ch;
      try {
        crop.getContext('2d')!.drawImage(renderedCanvas, cx, cy, cw, ch, 0, 0, cw, ch);
        figures.push({
          xLeft,
          xRight: xLeft + wPt,
          yTop,
          yBot: yTop + hPt,
          bytes: new Uint8Array(await (await canvasToBlob(crop, 'image/jpeg', 0.9)).arrayBuffer()),
          wPx: cw,
          hPx: ch,
        });
      } finally {
        releaseCanvas(crop);
      }
    }
  };

  for (let k = 0; k < opList.fnArray.length; k++) {
    const fn = opList.fnArray[k];
    const args = opList.argsArray[k];
    if (fn === OPS.save || fn === OPS.paintFormXObjectBegin) {
      stack.push([...ctm]);
      if (fn === OPS.paintFormXObjectBegin && Array.isArray(args) && Array.isArray(args[0]) && args[0].length >= 6) {
        ctm = mulMat2d(ctm, args[0] as number[]);
      }
    } else if (fn === OPS.restore || fn === OPS.paintFormXObjectEnd) {
      ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
    } else if (fn === OPS.transform && Array.isArray(args) && args.length >= 6) {
      ctm = mulMat2d(ctm, args as number[]);
    } else if (fn === OPS.paintImageXObject || fn === OPS.paintImageXObjectRepeat || fn === OPS.paintJpegXObject) {
      const objId = String(args?.[0] || '');
      const b = unitSquareBounds(ctm, pageH);
      await addRasterBox(b.xLeft, b.yTop, b.wPt, b.hPt, objId);
    } else if (fn === OPS.paintInlineImageXObject && args?.[0]) {
      const b = unitSquareBounds(ctm, pageH);
      await addRasterBox(b.xLeft, b.yTop, b.wPt, b.hPt, undefined, args[0] as Record<string, unknown>);
    } else if (fn === OPS.constructPath && Array.isArray(args) && Array.isArray(args[1])) {
      const ops = Array.isArray(args[0]) ? (args[0] as number[]) : [];
      const coords = args[1] as number[];
      const hasCurve = ops.some((o) => o === OPS.curveTo || o === OPS.curveTo2 || o === OPS.curveTo3);
      let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
      let prevPt: [number, number] | null = null;
      let hasDiag = hasCurve;
      for (let i = 0; i + 1 < coords.length; i += 2) {
        const pt = transformPt(ctm, coords[i], coords[i + 1]);
        minX = Math.min(minX, pt[0]); maxX = Math.max(maxX, pt[0]);
        minY = Math.min(minY, pt[1]); maxY = Math.max(maxY, pt[1]);
        if (prevPt && Math.abs(pt[0] - prevPt[0]) > 2.5 && Math.abs(pt[1] - prevPt[1]) > 2.5) hasDiag = true;
        prevPt = pt;
      }
      const bw = maxX - minX;
      const bh = maxY - minY;
      if (Number.isFinite(minX) && bw < pageW * 0.94 && bh < pageH * 0.72) {
        graphicStrokes.push({
          x1: minX,
          y1: pageH - maxY,
          x2: maxX,
          y2: pageH - minY,
          nonAxis: hasDiag,
          compactBox: bw >= 18 && bw <= 230 && bh >= 14 && bh <= 140,
          isHorizRule: bw >= 160 && bh <= 3.5,
        });
      }
    }
  }

  const clusters: Array<{ x1: number; y1: number; x2: number; y2: number; nonAxisCount: number; boxCount: number }> = [];
  for (const s of graphicStrokes) {
    if (s.isHorizRule) continue;
    const padX = 44;
    const padY = 22;
    const hit = clusters.find((cl) => s.x1 <= cl.x2 + padX && s.x2 >= cl.x1 - padX && s.y1 <= cl.y2 + padY && s.y2 >= cl.y1 - padY);
    if (hit) {
      hit.x1 = Math.min(hit.x1, s.x1); hit.y1 = Math.min(hit.y1, s.y1);
      hit.x2 = Math.max(hit.x2, s.x2); hit.y2 = Math.max(hit.y2, s.y2);
      if (s.nonAxis) hit.nonAxisCount++;
      if (s.compactBox) hit.boxCount++;
    } else {
      clusters.push({ x1: s.x1, y1: s.y1, x2: s.x2, y2: s.y2, nonAxisCount: s.nonAxis ? 1 : 0, boxCount: s.compactBox ? 1 : 0 });
    }
  }

  for (const cl of clusters) {
    for (const s of graphicStrokes) {
      if (s.isHorizRule) continue;
      if (s.y1 >= cl.y1 - 16 && s.y2 <= cl.y2 + 16 && s.x1 >= cl.x1 - 75 && s.x2 <= cl.x2 + 75) {
        cl.x1 = Math.min(cl.x1, s.x1);
        cl.x2 = Math.max(cl.x2, s.x2);
      }
    }
    const cwPt = cl.x2 - cl.x1;
    const chPt = cl.y2 - cl.y1;
    const isDiagram = cl.nonAxisCount >= 2 || (cl.boxCount >= 4 && cwPt < pageW * 0.85);
    if (!isDiagram || cwPt < 75 || chPt < 50 || chPt > pageH * 0.6) continue;
    if (figures.some((f) => cl.y1 < f.yBot && cl.y2 > f.yTop)) continue;

    const padCropX = 14;
    const padCropY = 10;
    const xLeft = Math.max(12, cl.x1 - padCropX);
    const xRight = Math.min(pageW - 12, cl.x2 + padCropX);
    const yTop = Math.max(12, cl.y1 - padCropY);
    const yBot = Math.min(pageH - 12, cl.y2 + padCropY);

    const cx = Math.max(0, Math.floor(xLeft * renderScale));
    const cy = Math.max(0, Math.floor(yTop * renderScale));
    const cw = Math.min(renderedCanvas.width - cx, Math.ceil((xRight - xLeft) * renderScale));
    const ch = Math.min(renderedCanvas.height - cy, Math.ceil((yBot - yTop) * renderScale));
    if (cw < 60 || ch < 40) continue;

    const crop = document.createElement('canvas');
    crop.width = cw;
    crop.height = ch;
    try {
      crop.getContext('2d')!.drawImage(renderedCanvas, cx, cy, cw, ch, 0, 0, cw, ch);
      figures.push({
        xLeft,
        xRight,
        yTop,
        yBot,
        bytes: new Uint8Array(await (await canvasToBlob(crop, 'image/jpeg', 0.9)).arrayBuffer()),
        wPx: cw,
        hPx: ch,
      });
    } finally {
      releaseCanvas(crop);
    }
  }

  return { figures: figures.sort((a, b) => a.yTop - b.yTop), strokes: graphicStrokes };
}

function isStandaloneLine(text: string): boolean {
  const t = text.trim();
  if (/\.{3,}/.test(t)) return true;
  return /^([\u2022\-\*]|\d+[:\.\)]\s|\d+\.\d+\s|Chapter\s+\d+|Fig\.\s|Figure\s+\d+|Table\s|Appendix\s|Algorithm\s+\d+|def\s|class\s|if\s|else:|elif\s|for\s|return\s|Supervisor|Letter of Approval|Acknowledgement|Abstract|List of Figures|List of Tables|List of Abbreviations|References)/i.test(t);
}

export async function pdfToWordEngine(
  file: File,
  opts: { pageRange?: string; includePageSnapshots?: boolean; aiMode?: boolean; onLog?: (msg: string) => void }
): Promise<{ blob: Blob; pageCount: number; paragraphCount: number; previewLines: string[] }> {
  try {
    return await convertPdfToWordServer(file, opts);
  } catch (err) {
    opts.onLog?.('Backend error (' + (err instanceof Error ? err.message : String(err)) + '), using local browser fallback...');
  }
  const pdfjs = getPdfJs();
  const OPS = (pdfjs as unknown as { OPS: Record<string, number> }).OPS;
  let pdf;
  try {
    pdf = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise;
  } catch (e) {
    throw friendlyPdfError(e);
  }

  const children: Array<Paragraph | Table> = [];
  const previewLines: string[] = [];
  let paragraphCount = 0;
  let figureCount = 0;
  let docWTwips = convertInchesToTwip(8.27);
  let docHTwips = convertInchesToTwip(11.69);

  try {
    const pageNumbers = parsePageRange(opts.pageRange, pdf.numPages);
    for (let i = 0; i < pageNumbers.length; i++) {
      const pageNum = pageNumbers[i];
      const page = await pdf.getPage(pageNum);
      const canvas = document.createElement('canvas');
      try {
        const vp1 = page.getViewport({ scale: 1 });
        if (i === 0) {
          docWTwips = Math.round(vp1.width * 20);
          docHTwips = Math.round(vp1.height * 20);
        }

        const renderScale = 2.0;
        const rawVp = page.getViewport({ scale: renderScale });
        const safe = computeSafeCanvasDimensions(rawVp.width, rawVp.height);
        const effScale = safe.wasClamped ? renderScale * safe.scale : renderScale;
        const vp = safe.wasClamped ? page.getViewport({ scale: effScale }) : rawVp;
        canvas.width = Math.round(vp.width);
        canvas.height = Math.round(vp.height);
        const ctx = canvas.getContext('2d')!;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp, canvas } as Parameters<typeof page.render>[0]).promise;

        const { figures: rawFigures, strokes } = await extractFiguresAfterRender(page, canvas, effScale, vp1.width, vp1.height, OPS);
        const textContent = await page.getTextContent();

        type Item = { str: string; x: number; rightX: number; yTop: number; yCenter: number; h: number; bold: boolean; italic: boolean; mono: boolean };
        const rawItems: Item[] = [];
        for (const raw of textContent.items) {
          if ('str' in raw && typeof raw.str === 'string' && raw.str.trim()) {
            const cleanStr = normalizeUnicodeSymbols(raw.str);
            const h = Math.abs(raw.transform[3] || raw.height || 11);
            const w = Math.abs(raw.width || cleanStr.length * h * 0.5);
            const yTop = Math.max(0, vp1.height - raw.transform[5] - h);
            const yCenter = yTop + h / 2;
            if ((yTop < 52 || yTop > vp1.height - 72) && /^([ivxlcdm]+|\d+)$/i.test(cleanStr.trim())) continue;
            const fn = raw.fontName || '';
            rawItems.push({
              str: cleanStr,
              x: raw.transform[4],
              rightX: raw.transform[4] + w,
              yTop,
              yCenter,
              h,
              bold: /bold|black|heavy/i.test(fn),
              italic: /italic|oblique/i.test(fn),
              mono: /courier|mono|consolas|typewriter/i.test(fn),
            });
          }
        }

        const figures = rawFigures.filter((f) => {
          const insideMono = rawItems.filter(
            (it) => it.mono && (it.x + it.rightX) / 2 >= f.xLeft && (it.x + it.rightX) / 2 <= f.xRight && it.yCenter >= f.yTop && it.yCenter <= f.yBot
          );
          return insideMono.length < 4;
        });

        const items = rawItems.filter((it) => {
          if (/^(Fig\.|Figure)\s+\d+/i.test(it.str.trim())) return true;
          const xCenter = (it.x + it.rightX) / 2;
          return !figures.some((f) => xCenter >= f.xLeft - 4 && xCenter <= f.xRight + 4 && it.yCenter >= f.yTop - 4 && it.yCenter <= f.yBot + 4);
        });

        type SpanSeg = { text: string; bold: boolean; italic: boolean; superScript: boolean; subScript: boolean };
        type VLine = { cells: SpanSeg[][]; cellXs: number[]; x: number; rightX: number; yTop: number; yCenter: number; h: number; bold: boolean; mono: boolean };

        const buildLinesFromPool = (pool: Item[]): VLine[] => {
          const byY = [...pool].sort((a, b) => a.yCenter - b.yCenter);
          const bands: Array<{ baselineY: number; mainH: number; items: Item[] }> = [];
          for (const it of byY) {
            const last = bands[bands.length - 1];
            if (last && Math.abs(it.yCenter - last.baselineY) <= Math.max(5.0, last.mainH * 0.46)) {
              last.items.push(it);
              if (it.h >= last.mainH * 0.82) {
                last.mainH = Math.max(last.mainH, it.h);
                last.baselineY = (last.baselineY + it.yCenter) / 2;
              }
            } else {
              bands.push({ baselineY: it.yCenter, mainH: it.h, items: [it] });
            }
          }

          const out: VLine[] = [];
          for (const band of bands) {
            const rowItems = band.items.sort((a, b) => a.x - b.x);
            const first = rowItems[0];
            const isNearRule = strokes.some((s) => s.isHorizRule && Math.abs(s.y1 - band.baselineY) <= 45);
            const gapFactor = isNearRule ? 1.18 : 2.15;

            const line: VLine = {
              cells: [[{ text: first.str.trim(), bold: first.bold, italic: first.italic, superScript: false, subScript: false }]],
              cellXs: [first.x],
              x: first.x,
              rightX: first.rightX,
              yTop: first.yTop,
              yCenter: band.baselineY,
              h: band.mainH,
              bold: first.bold,
              mono: first.mono,
            };

            for (let k = 1; k < rowItems.length; k++) {
              const it = rowItems[k];
              const isSup = it.h < band.mainH * 0.8 && it.yCenter < band.baselineY - 2.0;
              const isSub = it.h < band.mainH * 0.8 && it.yCenter > band.baselineY + 2.0;
              const gap = it.x - line.rightX;
              if (gap > Math.max(8, Math.max(band.mainH, it.h) * gapFactor) && !isSup && !isSub) {
                line.cells.push([{ text: it.str.trim(), bold: it.bold, italic: it.italic, superScript: false, subScript: false }]);
                line.cellXs.push(it.x);
              } else {
                const cell = line.cells[line.cells.length - 1];
                const lastRun = cell[cell.length - 1];
                const needsSpace = !isSup && !isSub && gap > Math.min(band.mainH, it.h) * 0.18 && !lastRun.text.endsWith('-');
                if (lastRun.text.endsWith('-') && !isSup && !isSub && gap <= 3) lastRun.text = lastRun.text.slice(0, -1);
                cell.push({
                  text: (needsSpace ? ' ' : '') + it.str.trim(),
                  bold: it.bold,
                  italic: it.italic,
                  superScript: isSup,
                  subScript: isSub,
                });
              }
              line.rightX = Math.max(line.rightX, it.rightX);
              line.x = Math.min(line.x, it.x);
              line.bold = line.bold || it.bold;
              line.mono = line.mono || it.mono;
            }
            out.push(line);
          }
          return out;
        };

        const mid = vp1.width / 2;
        const rawLines = buildLinesFromPool(items);
        const lines: VLine[] = [];
        let segStart = 0;
        const flushBand = (bandLines: VLine[]) => {
          const left = bandLines.filter((l) => l.rightX < mid - 6);
          const right = bandLines.filter((l) => l.x > mid + 6);
          const span = bandLines.filter((l) => l.x <= mid - 6 && l.rightX >= mid + 6);
          if (left.length >= 6 && right.length >= 6 && span.length === 0) {
            lines.push(...left, ...right);
          } else {
            lines.push(...bandLines);
          }
        };
        for (let idx = 0; idx < rawLines.length; idx++) {
          const l = rawLines[idx];
          const spansCenter = l.x <= mid - 10 && l.rightX >= mid + 10;
          if (spansCenter) {
            if (idx > segStart) flushBand(rawLines.slice(segStart, idx));
            lines.push(l);
            segStart = idx + 1;
          }
        }
        if (segStart < rawLines.length) flushBand(rawLines.slice(segStart));

        const plainCell = (segs: SpanSeg[]) => segs.map((s) => s.text).join('');
        const heights = lines.map((l) => l.h).sort((a, b) => a - b);
        const medianH = heights[Math.floor(heights.length / 2)] || 11;
        const maxRight = Math.max(0, ...lines.map((l) => l.rightX));
        const minLeft = Math.min(120, ...lines.filter((l) => !l.mono).map((l) => l.x));

        type FlowItem =
          | { kind: 'para'; runs: SpanSeg[]; isHeading: boolean; isToc: boolean; bold: boolean; mono: boolean; centered: boolean; indentPt: number; yTop: number; lastY: number; lastRight: number; h: number }
          | { kind: 'table'; rows: SpanSeg[][][]; colXs: number[]; yTop: number; lastY: number; bordered: boolean }
          | { kind: 'image'; fig: ExtractedFigure; yTop: number };

        const horizRules = strokes.filter((s) => s.isHorizRule).map((s) => s.y1).sort((a, b) => a - b);
        let inAlgorithmBlock = false;
        const flow: FlowItem[] = [];

        for (const line of lines) {
          const joined = line.cells.map(plainCell).join(' ').trim();
          if (/^Algorithm\s+\d+/i.test(joined)) inAlgorithmBlock = true;
          else if (/^(Chapter\s+\d+|\d+\.\d+\s+[A-Z]|Table\s+\d+|Fig\.\s+\d+)/i.test(joined)) inAlgorithmBlock = false;

          const isAlgoLine = inAlgorithmBlock || /^\d+:\s/.test(joined);
          const isTocLine = /\.{3,}/.test(joined);
          const isEqLine = /\(\d+\.\d+\)\s*$/.test(joined);

          if (!isAlgoLine && !isTocLine && !isEqLine && !line.mono && line.cells.length >= 2) {
            const prev = flow[flow.length - 1];
            const hasRuleBetween = prev && prev.kind === 'table' && horizRules.some((ry) => ry > prev.lastY + 2 && ry < line.yTop - 2);
            if (prev && prev.kind === 'table' && line.yTop - prev.lastY <= 36) {
              const allSlots = [...prev.colXs];
              const mapped: Array<{ slot: number; segs: SpanSeg[] }> = [];
              let fitsTable = true;
              for (let c = 0; c < line.cellXs.length; c++) {
                const cx = line.cellXs[c];
                let slotIdx = allSlots.findIndex((sx) => Math.abs(sx - cx) <= 24);
                if (slotIdx === -1 && allSlots.length < 7) {
                  allSlots.push(cx);
                  allSlots.sort((a, b) => a - b);
                  slotIdx = allSlots.findIndex((sx) => Math.abs(sx - cx) <= 24);
                }
                if (slotIdx === -1) {
                  fitsTable = false;
                  break;
                }
                mapped.push({ slot: slotIdx, segs: line.cells[c] });
              }
              if (fitsTable) {
                const newCols = allSlots.length;
                if (newCols > prev.colXs.length) {
                  const insertIdx = allSlots.findIndex((sx) => !prev.colXs.some((px) => Math.abs(px - sx) <= 24));
                  for (const r of prev.rows) {
                    if (insertIdx >= 0 && insertIdx <= r.length) r.splice(insertIdx, 0, []);
                    while (r.length < newCols) r.push([]);
                  }
                  prev.colXs = allSlots;
                }
                if (!hasRuleBetween && prev.rows.length >= 2 && mapped[0].slot > 0 && line.yTop - prev.lastY <= 15) {
                  const targetRow = prev.rows[prev.rows.length - 1];
                  for (const m of mapped) {
                    if (targetRow[m.slot].length > 0) {
                      targetRow[m.slot].push({ text: ' ', bold: false, italic: false, superScript: false, subScript: false });
                    }
                    targetRow[m.slot].push(...m.segs);
                  }
                } else {
                  const rowArr: SpanSeg[][] = Array.from({ length: prev.colXs.length }, () => []);
                  for (const m of mapped) rowArr[m.slot] = m.segs;
                  prev.rows.push(rowArr);
                }
                prev.lastY = line.yTop;
                continue;
              }
            }
            flow.push({ kind: 'table', rows: [line.cells], colXs: [...line.cellXs], yTop: line.yTop, lastY: line.yTop, bordered: true });
            continue;
          }

          const prevFlow = flow[flow.length - 1];
          if (
            !isAlgoLine &&
            !isTocLine &&
            prevFlow &&
            prevFlow.kind === 'table' &&
            prevFlow.rows.length >= 2 &&
            line.cells.length === 1 &&
            line.yTop - prevFlow.lastY <= 15 &&
            !horizRules.some((ry) => ry > prevFlow.lastY + 2 && ry < line.yTop - 2)
          ) {
            const slotIdx = prevFlow.colXs.findIndex((sx) => Math.abs(sx - line.cellXs[0]) <= 28);
            if (slotIdx >= 0) {
              const targetRow = prevFlow.rows[prevFlow.rows.length - 1];
              if (targetRow[slotIdx].length > 0) {
                targetRow[slotIdx].push({ text: ' ', bold: false, italic: false, superScript: false, subScript: false });
              }
              targetRow[slotIdx].push(...line.cells[0]);
              prevFlow.lastY = line.yTop;
              continue;
            }
          }

          const flatRuns: SpanSeg[] = [];
          line.cells.forEach((c, idx) => {
            if (idx > 0) flatRuns.push({ text: '   ', bold: false, italic: false, superScript: false, subScript: false });
            flatRuns.push(...c);
          });
          const text = plainCell(flatRuns);
          const isHeading = !line.mono && !isAlgoLine && !isTocLine && line.h >= medianH * 1.24;
          const lineCenter = (line.x + line.rightX) / 2;
          const centered = !line.mono && !isAlgoLine && !isTocLine && line.rightX - line.x < vp1.width * 0.72 && Math.abs(lineCenter - vp1.width / 2) < 22;
          const prev = flow[flow.length - 1];
          const dy = prev && prev.kind === 'para' ? line.yTop - prev.lastY : 999;

          const canMerge =
            prev &&
            prev.kind === 'para' &&
            !prev.isHeading &&
            !isHeading &&
            !prev.isToc &&
            !isTocLine &&
            !prev.mono &&
            !line.mono &&
            !isAlgoLine &&
            prev.centered === centered &&
            Math.abs(line.h - prev.h) <= 1.6 &&
            dy > 0 &&
            dy <= line.h * 1.55 &&
            !isStandaloneLine(text) &&
            !isStandaloneLine(plainCell(prev.runs)) &&
            !(prev.lastRight < maxRight - 85 && /[.?!:;]$/.test(plainCell(prev.runs)));

          if (canMerge) {
            const prevText = plainCell(prev.runs);
            if (prevText.endsWith('-')) {
              const last = prev.runs[prev.runs.length - 1];
              last.text = last.text.slice(0, -1);
            } else {
              prev.runs.push({ text: ' ', bold: false, italic: false, superScript: false, subScript: false });
            }
            prev.runs.push(...flatRuns);
            prev.lastY = line.yTop;
            prev.lastRight = line.rightX;
          } else {
            flow.push({
              kind: 'para',
              runs: flatRuns,
              isHeading,
              isToc: isTocLine,
              bold: line.bold,
              mono: line.mono,
              centered,
              indentPt: line.mono || isAlgoLine ? Math.max(0, line.x - minLeft) : 0,
              yTop: line.yTop,
              lastY: line.yTop,
              lastRight: line.rightX,
              h: line.h,
            });
          }
        }

        for (let fIdx = 0; fIdx < flow.length; fIdx++) {
          const item = flow[fIdx];
          if (item.kind === 'table') {
            if (item.rows.length === 1) {
              const flat: SpanSeg[] = [];
              item.rows[0].forEach((c, idx) => {
                if (idx > 0) flat.push({ text: '   ', bold: false, italic: false, superScript: false, subScript: false });
                flat.push(...c);
              });
              flow[fIdx] = {
                kind: 'para',
                runs: flat,
                isHeading: false,
                isToc: false,
                bold: false,
                mono: false,
                centered: false,
                indentPt: 0,
                yTop: item.yTop,
                lastY: item.yTop,
                lastRight: maxRight,
                h: medianH,
              };
            } else {
              const hasRulingLines = strokes.some((s) => s.y1 >= item.yTop - 10 && s.y2 <= item.lastY + 14);
              const looksLikeDataHeader = /^(S\.N\.|Component|Symbol|Depth|Class|Abbreviation|Tigers|Metric|Parameter|Name|Item|No\.|Sl\.|Feature|Module)/i.test(plainCell(item.rows[0][0] || []));
              item.bordered = hasRulingLines || item.rows.length > 4 || item.rows[0].length > 2 || looksLikeDataHeader;
            }
          }
        }

        for (const fig of figures) {
          flow.push({ kind: 'image', fig, yTop: fig.yTop });
          figureCount++;
        }
        flow.sort((a, b) => a.yTop - b.yTop);

        for (const item of flow) {
          if (item.kind === 'image') {
            const maxW = 450;
            const scale = Math.min(1, maxW / Math.max(1, item.fig.wPx));
            children.push(
              new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 120, after: 120 },
                children: [
                  new ImageRun({
                    data: item.fig.bytes,
                    transformation: {
                      width: Math.max(36, Math.round(item.fig.wPx * scale)),
                      height: Math.max(28, Math.round(item.fig.hPx * scale)),
                    },
                  }),
                ],
              })
            );
          } else if (item.kind === 'table') {
            const cols = Math.max(...item.rows.map((r) => r.length));
            const cellBorder = item.bordered
              ? { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' }
              : { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
            children.push(
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                layout: TableLayoutType.AUTOFIT,
                rows: item.rows.map(
                  (r, rIdx) =>
                    new TableRow({
                      children: Array.from({ length: cols }, (_, cIdx) =>
                        new TableCell({
                          shading: item.bordered && rIdx === 0 ? { type: ShadingType.CLEAR, color: 'auto', fill: 'F1F5F9' } : undefined,
                          borders: { top: cellBorder, bottom: cellBorder, left: cellBorder, right: cellBorder },
                          children: [
                            new Paragraph({
                              spacing: { before: 30, after: 30 },
                              children: (r[cIdx]?.length ? r[cIdx] : [{ text: '', bold: false, italic: false, superScript: false, subScript: false }]).map(
                                (seg) =>
                                  new TextRun({
                                    text: seg.text,
                                    bold: (item.bordered && rIdx === 0) || seg.bold,
                                    italics: seg.italic,
                                    superScript: seg.superScript,
                                    subScript: seg.subScript,
                                    size: 20,
                                  })
                              ),
                            }),
                          ],
                        })
                      ),
                    })
                ),
              })
            );
            paragraphCount += item.rows.length;
            if (previewLines.length < 40) previewLines.push(item.rows[0].map(plainCell).join(' | '));
          } else if (item.isToc) {
            const rawToc = plainCell(item.runs);
            const tocMatch = rawToc.match(/^(.*?)\s*\.{3,}\s*([ivxlcdm]+|\d+)\s*$/i);
            children.push(
              new Paragraph({
                tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
                spacing: { before: 20, after: 40 },
                children: tocMatch
                  ? [
                      new TextRun({ text: tocMatch[1].trim(), bold: item.bold, size: 22 }),
                      new TextRun({ text: `\t${tocMatch[2].trim()}`, bold: item.bold, size: 22 }),
                    ]
                  : [new TextRun({ text: rawToc, bold: item.bold, size: 22 })],
              })
            );
            paragraphCount++;
            if (previewLines.length < 40) previewLines.push(rawToc);
          } else {
            const ptSize = item.mono ? 19 : Math.max(18, Math.min(36, Math.round(item.h * 1.95)));
            children.push(
              new Paragraph({
                alignment: item.centered ? AlignmentType.CENTER : AlignmentType.LEFT,
                indent: item.indentPt > 0 ? { left: Math.round(item.indentPt * 20) } : undefined,
                spacing: item.mono ? { before: 15, after: 15 } : item.isHeading ? { before: 160, after: 80 } : { after: 100, line: 264 },
                shading: item.mono ? { type: ShadingType.CLEAR, color: 'auto', fill: 'F8FAFC' } : undefined,
                children: item.runs.map(
                  (seg) =>
                    new TextRun({
                      text: seg.text,
                      bold: item.isHeading || seg.bold,
                      italics: seg.italic,
                      superScript: seg.superScript,
                      subScript: seg.subScript,
                      font: item.mono ? 'Consolas' : 'Calibri',
                      size: ptSize,
                    })
                ),
              })
            );
            paragraphCount++;
            if (previewLines.length < 40) previewLines.push(plainCell(item.runs));
          }
        }

        if (opts.includePageSnapshots) {
          const snapBytes = new Uint8Array(await (await canvasToBlob(canvas, 'image/jpeg', 0.8)).arrayBuffer());
          const scale = Math.min(1, 450 / canvas.width);
          children.push(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new ImageRun({ data: snapBytes, transformation: { width: Math.round(canvas.width * scale), height: Math.round(canvas.height * scale) } })],
            })
          );
          figureCount++;
        }

        if (i < pageNumbers.length - 1) {
          children.push(new Paragraph({ children: [new PageBreak()] }));
        }
        opts.onLog?.(`Processed page ${pageNum} (${i + 1}/${pageNumbers.length})`);
        await yieldToMain();
      } finally {
        page.cleanup();
        releaseCanvas(canvas);
      }
    }

    const doc = new DocxDocument({
      sections: [
        {
          properties: {
            page: {
              size: { width: docWTwips, height: docHTwips },
              margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 },
            },
          },
          children: children.length ? children : [new Paragraph('')],
        },
      ],
    });

    opts.onLog?.(`Built .docx with ${paragraphCount} blocks/rows and ${figureCount} inline figure(s).`);
    const blob = await Packer.toBlob(doc);
    return { blob, pageCount: pageNumbers.length, paragraphCount, previewLines };
  } finally {
    await pdf.destroy();
  }
}

// === SERVER_CONVERTER_BRIDGE ===
const CONVERTER_API_URL =
  process.env.NEXT_PUBLIC_CONVERTER_API_URL || 'http://localhost:8000';

async function renderPdfPreviewThumbs(pdfBlob: Blob, maxPages = 6): Promise<{ pageCount: number; previewThumbs: Blob[] }> {
  const pdfjs = getPdfJs();
  const doc = await pdfjs.getDocument({ data: await pdfBlob.arrayBuffer() }).promise;
  const pageCount = doc.numPages;
  const previewThumbs: Blob[] = [];
  try {
    for (let i = 1; i <= Math.min(maxPages, pageCount); i++) {
      const page = await doc.getPage(i);
      const canvas = document.createElement('canvas');
      try {
        const vp = page.getViewport({ scale: 1.0 });
        canvas.width = Math.round(vp.width);
        canvas.height = Math.round(vp.height);
        const ctx = canvas.getContext('2d')!;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp, canvas } as Parameters<typeof page.render>[0]).promise;
        previewThumbs.push(await canvasToBlob(canvas, 'image/jpeg', 0.78));
      } finally {
        page.cleanup();
        releaseCanvas(canvas);
      }
    }
  } finally {
    await doc.destroy();
  }
  return { pageCount, previewThumbs };
}

export async function convertOfficeToPdfServer(
  file: File,
  onLog?: (msg: string) => void
): Promise<{ blob: Blob; pageCount: number; previewThumbs: Blob[] }> {
  const form = new FormData();
  form.append('file', file);
  onLog?.('Converting via Headless LibreOffice layout engine...');
  const res = await fetch(`${CONVERTER_API_URL}/api/convert/office-to-pdf`, {
    method: 'POST',
    body: form,
  });
  if (!res.ok) throw new Error(await res.text());
  const blob = await res.blob();
  const { pageCount, previewThumbs } = await renderPdfPreviewThumbs(blob);
  onLog?.(`Converted via Headless LibreOffice (${pageCount} page(s)) with exact font metrics.`);
  return { blob, pageCount, previewThumbs };
}

export async function convertPdfToWordServer(
  file: File,
  opts: { pageRange?: string; includePageSnapshots?: boolean; aiMode?: boolean; onLog?: (msg: string) => void }
): Promise<{ blob: Blob; pageCount: number; paragraphCount: number; previewLines: string[] }> {
  const form = new FormData();
  form.append('file', file);
  if (opts?.pageRange) form.append('page_range', opts.pageRange);
  form.append('include_page_snapshots', String(Boolean(opts?.includePageSnapshots)));
  form.append('ai_mode', String(Boolean(opts?.aiMode)));

  const isAi = Boolean(opts?.aiMode);
  opts?.onLog?.(
    isAi
      ? 'Running AI Vision layout analysis (Gemini/Groq)...'
      : 'Converting via Fast Native C++ engine + 300 DPI vector protection...'
  );

  const startedAt = Date.now();
  const ticker = setInterval(() => {
    const sec = Math.round((Date.now() - startedAt) / 1000);
    opts?.onLog?.((isAi ? 'AI Vision parsing in progress... (' : 'Processing... (') + sec + 's elapsed)');
  }, 4000);

  let res: Response;
  try {
    res = await fetch(CONVERTER_API_URL + '/api/convert/pdf-to-word', {
      method: 'POST',
      body: form,
    });
  } finally {
    clearInterval(ticker);
  }

  if (!res.ok) throw new Error(await res.text());

  const blob = await res.blob();
  const pageCount = Number(res.headers.get('X-Page-Count') || 1);
  const paragraphCount = Number(res.headers.get('X-Paragraph-Count') || 0);
  const engine = res.headers.get('X-Conversion-Engine') || (isAi ? 'AI Vision' : 'pymupdf-semantic-native-v3');
  const quality = res.headers.get('X-Quality-Status') || 'passed';
  const cacheStatus = res.headers.get('X-Cache') || 'MISS';
  const serverMs = res.headers.get('X-Elapsed-Ms');
  const elapsedSec = ((Date.now() - startedAt) / 1000).toFixed(2);
  const timingInfo = serverMs ? `${elapsedSec}s total / ${serverMs}ms server` : `${elapsedSec}s`;

  opts?.onLog?.(
    `Built .docx in ${timingInfo} (${pageCount} page(s), ${paragraphCount} blocks, engine: ${engine}, cache: ${cacheStatus}).`
  );

  return {
    blob,
    pageCount,
    paragraphCount,
    previewLines: [
      'Converted ' + pageCount + ' page(s) in ' + elapsedSec + 's | Engine: ' + engine + ' | Status: ' + quality + '.',
    ],
  };
}
