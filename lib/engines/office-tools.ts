import JSZip from 'jszip';
import pdfMake from 'pdfmake/build/pdfmake';
import pdfFonts from 'pdfmake/build/vfs_fonts';
import type { TDocumentDefinitions } from 'pdfmake/interfaces';
import { getPdfJs } from '@/lib/pdf-worker';
import {
  computeSafeCanvasDimensions,
  releaseCanvas,
  yieldToMain,
  canvasToBlob,
  friendlyPdfError,
} from '@/lib/canvas-engine';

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
  opts: { pageSize?: 'NATIVE' | 'A4' | 'LETTER'; onLog?: (msg: string) => void }
): Promise<{ blob: Blob; pageCount: number; previewThumbs: Blob[] }> {
  try {
    return await convertOfficeToPdfServer(file, opts?.onLog, opts?.pageSize || 'NATIVE');
  } catch (serverErr) {
    const reason = serverErr instanceof Error ? serverErr.message : 'Server unavailable';
    opts?.onLog?.(`Word->PDF: backend unavailable (${reason}). Falling back to offline browser renderer...`);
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

function getConverterApiUrl(): string {
  if (process.env.NEXT_PUBLIC_CONVERTER_API_URL) {
    return process.env.NEXT_PUBLIC_CONVERTER_API_URL.replace(/\/$/, '');
  }
  if (typeof window !== 'undefined' && window.location?.hostname) {
    return `${window.location.protocol}//${window.location.hostname}:8000`;
  }
  return 'http://127.0.0.1:8000';
}


async function renderPdfPreviewThumbs(pdfBlob: Blob, maxPages = 12): Promise<{ pageCount: number; previewThumbs: Blob[] }> {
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
  onLog?: (msg: string) => void,
  pageSize: 'NATIVE' | 'A4' | 'LETTER' = 'NATIVE'
): Promise<{ blob: Blob; pageCount: number; previewThumbs: Blob[] }> {
  const form = new FormData();
  form.append('file', file);
  form.append('page_size', pageSize);
  onLog?.(`Converting via Headless LibreOffice layout engine (${pageSize})...`);
  const res = await fetch(`${getConverterApiUrl()}/api/convert/office-to-pdf`, {
    method: 'POST',
    body: form,
  });
  if (!res.ok) throw new Error(await res.text());
  const blob = await res.blob();
  const { pageCount, previewThumbs } = await renderPdfPreviewThumbs(blob);
  onLog?.(`Converted via Headless LibreOffice (${pageCount} page(s)) with exact font metrics.`);
  return { blob, pageCount, previewThumbs };
}

