import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { getPdfJs } from '@/lib/pdf-worker';
import {
  computeSafeCanvasDimensions,
  releaseCanvas,
  yieldToMain,
  canvasToBlob,
  friendlyPdfError,
} from '@/lib/canvas-engine';
import { buildZipBlob } from '@/lib/zip-bundle';
import { sanitizeFileName } from '@/lib/file-sniffer';

export type PdfImageMime = 'image/png' | 'image/jpeg' | 'image/webp';

export interface RenderedPdfPage {
  pageNumber: number;
  fileName: string;
  blob: Blob;
  width: number;
  height: number;
}

export function parsePageRange(rangeInput: string | undefined, totalPages: number): number[] {
  const clean = (rangeInput || '').trim();
  if (!clean) return Array.from({ length: totalPages }, (_, i) => i + 1);
  const selected = new Set<number>();
  for (const part of clean.split(',')) {
    const token = part.trim();
    if (!token) continue;
    if (token.includes('-')) {
      const pieces = token.split('-').map((s) => s.trim());
      if (pieces.length !== 2 || !/^\d+$/.test(pieces[0]) || !/^\d+$/.test(pieces[1])) {
        throw new Error(`Invalid page range "${token}". Use formats like "1-3, 5".`);
      }
      const rawStart = parseInt(pieces[0], 10);
      const rawEnd = parseInt(pieces[1], 10);
      if (rawStart < 1 || rawEnd < 1 || rawStart > totalPages || rawEnd > totalPages) {
        throw new Error(`Page range "${token}" is out of range (1-${totalPages}).`);
      }
      const start = Math.min(rawStart, rawEnd);
      const end = Math.max(rawStart, rawEnd);
      for (let p = start; p <= end; p++) selected.add(p);
    } else {
      if (!/^\d+$/.test(token)) {
        throw new Error(`Invalid page number "${token}". Use formats like "1-3, 5".`);
      }
      const num = parseInt(token, 10);
      if (num < 1 || num > totalPages) {
        throw new Error(`Page "${token}" is out of range (1-${totalPages}).`);
      }
      selected.add(num);
    }
  }
  const result = Array.from(selected).sort((a, b) => a - b);
  if (result.length === 0) throw new Error('No valid pages selected.');
  return result;
}

export async function probePdfDocument(file: File): Promise<{
  pageCount: number;
  widthPt: number;
  heightPt: number;
}> {
  const pdfjs = getPdfJs();
  let pdf;
  try {
    pdf = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise;
  } catch (e) {
    throw friendlyPdfError(e);
  }
  try {
    const page1 = await pdf.getPage(1);
    const vp = page1.getViewport({ scale: 1 });
    page1.cleanup();
    return {
      pageCount: pdf.numPages,
      widthPt: Math.round(vp.width),
      heightPt: Math.round(vp.height),
    };
  } finally {
    await pdf.destroy();
  }
}


function getPdfExportApiUrl(): string {
  if (process.env.NEXT_PUBLIC_CONVERTER_API_URL) {
    return process.env.NEXT_PUBLIC_CONVERTER_API_URL.replace(/\/$/, '');
  }
  if (typeof window !== 'undefined' && window.location?.hostname) {
    return `${window.location.protocol}//${window.location.hostname}:8000`;
  }
  return 'http://127.0.0.1:8000';
}

async function convertPdfToImagesServer(
  file: File,
  opts: {
    format: PdfImageMime;
    scale: number;
    quality: number;
    pageRange?: string;
    onLog?: (msg: string) => void;
  }
): Promise<{ pages: RenderedPdfPage[]; zipBlob: Blob }> {
  const ext = opts.format === 'image/jpeg' ? 'jpg' : opts.format === 'image/webp' ? 'webp' : 'png';
  const dpi = Math.max(72, Math.min(300, Math.round(72 * (opts.scale || 2))));
  const form = new FormData();
  form.append('file', file);
  form.append('target_format', ext);
  form.append('dpi', String(dpi));
  form.append('quality', String(Math.round((opts.quality || 0.92) * 100)));
  if (opts.pageRange && opts.pageRange.trim()) {
    form.append('pages', opts.pageRange.trim());
  }

  opts.onLog?.(`Rendering via Multi-Core MuPDF C engine (${dpi} DPI ${ext.toUpperCase()})...`);
  const startedAt = Date.now();
  const res = await fetch(`${getPdfExportApiUrl()}/api/v2/convert`, {
    method: 'POST',
    body: form,
  });
  if (!res.ok) {
    throw new Error(await res.text());
  }

  const zipBlob = await res.blob();
  const cacheStatus = res.headers.get('X-Cache') || 'MISS';
  let metaInfo = '';
  try {
    const metaRaw = res.headers.get('X-Conversion-Meta');
    if (metaRaw) {
      const meta = JSON.parse(metaRaw) as { engine?: string; elapsed_ms?: number };
      if (meta.engine) {
        metaInfo = ` | engine: ${meta.engine}${meta.elapsed_ms !== undefined ? ` (${meta.elapsed_ms}ms)` : ''}`;
      }
    }
  } catch {
    // ignore metadata header parse failure
  }

  const zip = await JSZip.loadAsync(await zipBlob.arrayBuffer());
  const baseName = sanitizeFileName(file.name, 'PDF_Page');
  const entries = Object.values(zip.files)
    .filter((entry) => !entry.dir)
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));

  const padLen = Math.max(2, String(entries.length).length);
  const pages: RenderedPdfPage[] = [];

  for (let i = 0; i < entries.length; i++) {
    const entry = entries[i];
    const match = entry.name.match(/(\d+)/);
    const pageNum = match ? parseInt(match[1], 10) : i + 1;
    const u8 = await entry.async('uint8array');
    const ab = u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
    const blob = new Blob([ab], { type: opts.format });

    let width = 0;
    let height = 0;
    try {
      const bmp = await createImageBitmap(blob);
      width = bmp.width;
      height = bmp.height;
      bmp.close();
    } catch {
      width = Math.round(595 * (dpi / 72));
      height = Math.round(842 * (dpi / 72));
    }

    const fileName = `${baseName}_page_${String(pageNum).padStart(padLen, '0')}.${ext}`;
    pages.push({ pageNumber: pageNum, fileName, blob, width, height });
  }

  const elapsedSec = ((Date.now() - startedAt) / 1000).toFixed(2);
  opts.onLog?.(`Rendered ${pages.length} page(s) in ${elapsedSec}s (cache: ${cacheStatus}${metaInfo}).`);
  return { pages, zipBlob };
}

export async function pdfToImagesEngine(
  file: File,
  opts: {
    format: PdfImageMime;
    scale: number;
    quality: number;
    pageRange?: string;
    onLog?: (msg: string) => void;
  }
): Promise<{ pages: RenderedPdfPage[]; zipBlob: Blob }> {
  // SERVER_FIRST_BRIDGE_pdfToImagesEngine
  try {
    return await convertPdfToImagesServer(file, opts);
  } catch (serverErr) {
    const reason = serverErr instanceof Error ? serverErr.message : 'Server unavailable';
    opts.onLog?.(`PDF->Images: local MuPDF server skipped (${reason}). Falling back to browser renderer...`);
  }

  const pdfjs = getPdfJs();
  let pdf;
  try {
    pdf = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise;
  } catch (e) {
    throw friendlyPdfError(e);
  }
  const baseName = sanitizeFileName(file.name, 'PDF_Page');
  const ext = opts.format === 'image/jpeg' ? 'jpg' : opts.format === 'image/webp' ? 'webp' : 'png';

  try {
    const pageNumbers = parsePageRange(opts.pageRange, pdf.numPages);
    const padLen = String(pdf.numPages).length;
    const pages: RenderedPdfPage[] = [];

    for (let i = 0; i < pageNumbers.length; i++) {
      const pageNum = pageNumbers[i];
      const page = await pdf.getPage(pageNum);
      const canvas = document.createElement('canvas');
      try {
        const rawVp = page.getViewport({ scale: opts.scale });
        const safe = computeSafeCanvasDimensions(rawVp.width, rawVp.height);
        const vp = safe.wasClamped ? page.getViewport({ scale: opts.scale * safe.scale }) : rawVp;

        canvas.width = Math.max(1, Math.round(vp.width));
        canvas.height = Math.max(1, Math.round(vp.height));
        const ctx = canvas.getContext('2d')!;
        // Always paint opaque white paper background so PNG/WebP exports remain readable
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        await page.render({ canvasContext: ctx, viewport: vp, canvas } as Parameters<typeof page.render>[0]).promise;
        const blob = await canvasToBlob(canvas, opts.format, opts.quality);
        const fileName = `${baseName}_page_${String(pageNum).padStart(padLen, '0')}.${ext}`;
        pages.push({ pageNumber: pageNum, fileName, blob, width: canvas.width, height: canvas.height });

        opts.onLog?.(`Rendered page ${pageNum} (${i + 1}/${pageNumbers.length}) - ${canvas.width}x${canvas.height}px`);
        await yieldToMain();
      } finally {
        page.cleanup();
        releaseCanvas(canvas);
      }
    }

    opts.onLog?.('Bundling pages into ZIP archive...');
    const zipBlob = await buildZipBlob(pages.map((p) => ({ name: p.fileName, data: p.blob })));
    return { pages, zipBlob };
  } finally {
    await pdf.destroy();
  }
}
function mulMat(m1: number[], m2: number[]): number[] {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result || ''));
    r.onerror = () => reject(new Error('Failed to encode image asset.'));
    r.readAsDataURL(blob);
  });
}

async function extractPageImageAssets(
  page: Awaited<ReturnType<Awaited<ReturnType<ReturnType<typeof getPdfJs>['getDocument']>['promise']>['getPage']>>,
  pageH: number
): Promise<Array<{ dataUrl: string; x: number; yTop: number; w: number; h: number }>> {
  const opList = await page.getOperatorList();
  const stack: number[][] = [];
  let ctm = [1, 0, 0, 1, 0, 0];
  const assets: Array<{ dataUrl: string; x: number; yTop: number; w: number; h: number }> = [];

  for (let k = 0; k < opList.fnArray.length; k++) {
    const fn = opList.fnArray[k];
    const args = opList.argsArray[k];
    if (fn === 10) stack.push([...ctm]);
    else if (fn === 11) ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
    else if (fn === 12 && Array.isArray(args) && args.length >= 6) ctm = mulMat(ctm, args as number[]);
    else if (fn === 85 || fn === 82) {
      const objId = String(args?.[0] || '');
      const wPt = Math.hypot(ctm[0], ctm[1]);
      const hPt = Math.hypot(ctm[2], ctm[3]);
      if (!objId || wPt < 16 || hPt < 16) continue;
      const x = Math.min(ctm[4], ctm[4] + ctm[2]);
      const yBottom = Math.min(ctm[5], ctm[5] + ctm[3]);
      const yTop = Math.max(0, pageH - (yBottom + hPt));

      const imgObj = await new Promise<Record<string, unknown> | null>((resolve) => {
        const t = setTimeout(() => resolve(null), 200);
        try {
          page.objs.get(objId, (res: unknown) => { clearTimeout(t); resolve((res as Record<string, unknown>) || null); });
        } catch { clearTimeout(t); resolve(null); }
      });
      if (!imgObj) continue;
      const bmp = imgObj.bitmap as ImageBitmap | undefined;
      const iw = Number(bmp?.width || imgObj.width || 0);
      const ih = Number(bmp?.height || imgObj.height || 0);
      if (iw < 16 || ih < 16) continue;

      const c = document.createElement('canvas');
      c.width = iw;
      c.height = ih;
      const ctx = c.getContext('2d')!;
      try {
        if (bmp) {
          ctx.drawImage(bmp, 0, 0);
          assets.push({ dataUrl: await blobToDataUrl(await canvasToBlob(c, 'image/png')), x, yTop, w: wPt, h: hPt });
        } else if (imgObj.data instanceof Uint8ClampedArray || imgObj.data instanceof Uint8Array) {
          const raw = imgObj.data;
          const rgba = new Uint8ClampedArray(iw * ih * 4);
          if (raw.length === iw * ih * 4) rgba.set(raw);
          else if (raw.length === iw * ih * 3) {
            for (let p = 0, q = 0; p < raw.length; p += 3, q += 4) {
              rgba[q] = raw[p]; rgba[q + 1] = raw[p + 1]; rgba[q + 2] = raw[p + 2]; rgba[q + 3] = 255;
            }
          } else continue;
          ctx.putImageData(new ImageData(rgba, iw, ih), 0, 0);
          assets.push({ dataUrl: await blobToDataUrl(await canvasToBlob(c, 'image/png')), x, yTop, w: wPt, h: hPt });
        }
      } finally {
        releaseCanvas(c);
      }
    }
  }
  return assets;
}

async function convertPdfToPowerpointServer(
  file: File,
  opts: { scale: number; quality: number; pageRange?: string; mode?: 'editable' | 'visual'; onLog?: (msg: string) => void }
): Promise<{ blob: Blob; slideCount: number; aspectLabel: string; previewThumbs: Blob[] }> {
  const mode = opts.mode || 'editable';
  const dpi = Math.max(100, Math.min(300, Math.round(72 * (opts.scale || 2))));
  const form = new FormData();
  form.append('file', file);
  form.append('mode', mode);
  form.append('dpi', String(dpi));
  form.append('quality', String(Math.round((opts.quality || 0.88) * 100)));
  if (opts.pageRange?.trim()) form.append('page_range', opts.pageRange.trim());

  opts.onLog?.(`Building ${mode} PowerPoint deck via backend MuPDF + python-pptx engine...`);
  const res = await fetch(`${getPdfExportApiUrl()}/api/convert/pdf-to-pptx`, {
    method: 'POST',
    body: form,
  });
  if (!res.ok) throw new Error(await res.text());
  const blob = await res.blob();
  const slideCount = Number(res.headers.get('X-Slide-Count') || 1);
  const aspectLabel = res.headers.get('X-Aspect-Label') || '10" x 7.5"';

  // Render preview thumbnails from source PDF pages matching selected range
  const pdfjs = getPdfJs();
  const pdf = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise;
  const previewThumbs: Blob[] = [];
  try {
    const pages = parsePageRange(opts.pageRange, pdf.numPages);
    for (let i = 0; i < Math.min(12, pages.length); i++) {
      const p = await pdf.getPage(pages[i]);
      const c = document.createElement('canvas');
      try {
        const vp = p.getViewport({ scale: 1.0 });
        c.width = Math.round(vp.width);
        c.height = Math.round(vp.height);
        const ctx = c.getContext('2d')!;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, c.width, c.height);
        await p.render({ canvasContext: ctx, viewport: vp, canvas: c } as Parameters<typeof p.render>[0]).promise;
        previewThumbs.push(await canvasToBlob(c, 'image/jpeg', 0.72));
      } finally {
        p.cleanup();
        releaseCanvas(c);
      }
    }
  } finally {
    await pdf.destroy();
  }
  return { blob, slideCount, aspectLabel, previewThumbs };
}

export async function pdfToPowerpointEngine(
  file: File,
  opts: {
    scale: number;
    quality: number;
    pageRange?: string;
    mode?: 'editable' | 'visual';
    onLog?: (msg: string) => void;
  }
): Promise<{ blob: Blob; slideCount: number; aspectLabel: string; previewThumbs: Blob[] }> {
  try {
    return await convertPdfToPowerpointServer(file, opts);
  } catch (err) {
    opts.onLog?.(`Backend PPTX skipped (${err instanceof Error ? err.message : 'offline'}), using offline PptxGenJS engine...`);
  }
  const pdfjs = getPdfJs();
  let pdf;
  try {
    pdf = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise;
  } catch (e) {
    throw friendlyPdfError(e);
  }

  try {
    const pageNumbers = parsePageRange(opts.pageRange, pdf.numPages);
    const firstPage = await pdf.getPage(pageNumbers[0]);
    const baseVp = firstPage.getViewport({ scale: 1 });
    firstPage.cleanup();

    const slideW = 10;
    const slideH = Number(Math.max(4, Math.min(16, (baseVp.height / baseVp.width) * slideW)).toFixed(3));
    const aspectLabel = `${slideW}" x ${slideH}"`;

    const pptx = new PptxGenJS();
    pptx.defineLayout({ name: 'ADAPTIVE_PDF', width: slideW, height: slideH });
    pptx.layout = 'ADAPTIVE_PDF';
    pptx.title = sanitizeFileName(file.name, 'Presentation');

    const previewThumbs: Blob[] = [];
    const mode = opts.mode || 'editable';

    for (let i = 0; i < pageNumbers.length; i++) {
      const pageNum = pageNumbers[i];
      const page = await pdf.getPage(pageNum);
      const vp1 = page.getViewport({ scale: 1 });
      const fitScale = Math.min(slideW / vp1.width, slideH / vp1.height);
      const offX = (slideW - vp1.width * fitScale) / 2;
      const offY = (slideH - vp1.height * fitScale) / 2;

      const slide = pptx.addSlide();
      slide.background = { color: 'FFFFFF' };

      if (mode === 'editable') {
        const imgs = await extractPageImageAssets(page, vp1.height);
        for (const img of imgs) {
          slide.addImage({
            data: img.dataUrl,
            x: offX + img.x * fitScale,
            y: offY + img.yTop * fitScale,
            w: Math.max(0.15, img.w * fitScale),
            h: Math.max(0.15, img.h * fitScale),
          });
        }

        const tc = await page.getTextContent();
        type TItem = { str: string; x: number; rightX: number; yTop: number; h: number; bold: boolean };
        const items: TItem[] = [];
        for (const raw of tc.items) {
          if ('str' in raw && typeof raw.str === 'string' && raw.str.trim()) {
            const h = Math.abs(raw.transform[3] || raw.height || 11);
            const w = Math.abs(raw.width || raw.str.length * h * 0.5);
            const yTop = Math.max(0, vp1.height - raw.transform[5] - h);
            items.push({ str: raw.str, x: raw.transform[4], rightX: raw.transform[4] + w, yTop, h, bold: /bold|black|heavy/i.test(raw.fontName || '') });
          }
        }
        items.sort((a, b) => (Math.abs(a.yTop - b.yTop) > 4 ? a.yTop - b.yTop : a.x - b.x));

        type Line = { text: string; x: number; rightX: number; yTop: number; h: number; bold: boolean };
        const lines: Line[] = [];
        for (const it of items) {
          const prev = lines[lines.length - 1];
          if (prev && Math.abs(prev.yTop - it.yTop) <= Math.max(3.5, it.h * 0.35) && it.x - prev.rightX < it.h * 3) {
            prev.text += (it.x - prev.rightX > it.h * 0.25 ? ' ' : '') + it.str.trim();
            prev.rightX = Math.max(prev.rightX, it.rightX);
            prev.h = Math.max(prev.h, it.h);
            prev.bold = prev.bold || it.bold;
          } else {
            lines.push({ text: it.str.trim(), x: it.x, rightX: it.rightX, yTop: it.yTop, h: it.h, bold: it.bold });
          }
        }

        type Box = { lines: string[]; x: number; rightX: number; yTop: number; yBot: number; h: number; bold: boolean };
        const boxes: Box[] = [];
        for (const ln of lines) {
          const prev = boxes[boxes.length - 1];
          const gapY = prev ? ln.yTop - prev.yBot : 999;
          if (prev && Math.abs(ln.h - prev.h) <= 1.8 && Math.abs(ln.x - prev.x) <= 24 && gapY >= -2 && gapY <= ln.h * 0.85) {
            prev.lines.push(ln.text);
            prev.rightX = Math.max(prev.rightX, ln.rightX);
            prev.yBot = ln.yTop + ln.h;
          } else {
            boxes.push({ lines: [ln.text], x: ln.x, rightX: ln.rightX, yTop: ln.yTop, yBot: ln.yTop + ln.h, h: ln.h, bold: ln.bold });
          }
        }

        for (const b of boxes) {
          const fontSizePt = Math.max(8, Math.min(44, Math.round(b.h * (fitScale * 72))));
          const boxW = Math.min(slideW - 0.3, Math.max(0.6, (b.rightX - b.x) * fitScale + 0.35));
          const boxH = Math.max(0.25, (b.yBot - b.yTop) * fitScale + 0.14);
          slide.addText(b.lines.join('\n'), {
            x: Math.max(0.1, offX + b.x * fitScale),
            y: Math.max(0.1, offY + b.yTop * fitScale),
            w: boxW,
            h: boxH,
            fontSize: fontSizePt,
            bold: b.bold,
            color: '111827',
            margin: 1,
            valign: 'top',
          });
        }
      }

      const canvas = document.createElement('canvas');
      try {
        const renderScale = mode === 'visual' ? opts.scale : 1.1;
        const rawVp = page.getViewport({ scale: renderScale });
        const safe = computeSafeCanvasDimensions(rawVp.width, rawVp.height);
        const vp = safe.wasClamped ? page.getViewport({ scale: renderScale * safe.scale }) : rawVp;
        canvas.width = Math.max(1, Math.round(vp.width));
        canvas.height = Math.max(1, Math.round(vp.height));
        const ctx = canvas.getContext('2d')!;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp, canvas } as Parameters<typeof page.render>[0]).promise;

        if (mode === 'visual') {
          slide.addImage({
            data: await blobToDataUrl(await canvasToBlob(canvas, 'image/jpeg', opts.quality)),
            x: offX,
            y: offY,
            w: vp1.width * fitScale,
            h: vp1.height * fitScale,
          });
        }
        if (previewThumbs.length < 12) {
          previewThumbs.push(await canvasToBlob(canvas, 'image/jpeg', 0.72));
        }
      } finally {
        page.cleanup();
        releaseCanvas(canvas);
      }

      opts.onLog?.(`Built ${mode} slide ${i + 1}/${pageNumbers.length} from PDF page ${pageNum}`);
      await yieldToMain();
    }

    opts.onLog?.('Packaging .pptx archive...');
    const blob = (await pptx.write({ outputType: 'blob' })) as Blob;
    return { blob, slideCount: pageNumbers.length, aspectLabel, previewThumbs };
  } finally {
    await pdf.destroy();
  }
}