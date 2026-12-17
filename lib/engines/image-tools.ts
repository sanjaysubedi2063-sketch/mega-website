import { PDFDocument, PageSizes } from 'pdf-lib';
import {
  computeSafeCanvasDimensions,
  releaseCanvas,
  yieldToMain,
  canvasToBlob,
  decodeImageEXIFSafe,
} from '@/lib/canvas-engine';

export type ImageOutputFormat = 'image/png' | 'image/jpeg' | 'image/webp';

export async function probeImageDimensions(file: Blob): Promise<{ width: number; height: number }> {
  const bmp = await decodeImageEXIFSafe(file);
  try {
    return { width: bmp.width, height: bmp.height };
  } finally {
    bmp.close();
  }
}

export async function mergeImagesEngine(
  files: File[],
  opts: {
    direction: 'vertical' | 'horizontal';
    gap: number;
    bgColor: string;
    format: ImageOutputFormat;
    quality: number;
    normalizeSize?: boolean;
    onLog?: (m: string) => void;
  }
): Promise<{ blob: Blob; width: number; height: number }> {
  if (!files.length) throw new Error('Select at least one image to merge.');

  const dimsList: Array<{ width: number; height: number }> = [];
  for (let i = 0; i < files.length; i++) {
    try {
      dimsList.push(await probeImageDimensions(files[i]));
    } catch (e) {
      throw new Error(`Failed to decode "${files[i].name}": ${e instanceof Error ? e.message : 'Invalid image'}`);
    }
  }

  const isV = opts.direction === 'vertical';
  const normalize = opts.normalizeSize !== false;
  const gap = Math.max(0, Number.isFinite(opts.gap) ? opts.gap : 0);
  const gapSum = gap * Math.max(0, dimsList.length - 1);

  const targetCross = isV
    ? Math.max(...dimsList.map((d) => d.width))
    : Math.max(...dimsList.map((d) => d.height));

  const scaledDims = dimsList.map((d) => {
    if (!normalize) return { w: d.width, h: d.height };
    const ratio = isV ? targetCross / Math.max(1, d.width) : targetCross / Math.max(1, d.height);
    return {
      w: Math.max(1, Math.round(d.width * ratio)),
      h: Math.max(1, Math.round(d.height * ratio)),
    };
  });

  const rawW = isV ? Math.max(...scaledDims.map((d) => d.w)) : scaledDims.reduce((s, d) => s + d.w, 0) + gapSum;
  const rawH = isV ? scaledDims.reduce((s, d) => s + d.h, 0) + gapSum : Math.max(...scaledDims.map((d) => d.h));

  const safe = computeSafeCanvasDimensions(rawW, rawH);
  if (safe.wasClamped) {
    opts.onLog?.(`Scaled stitched canvas to ${safe.width}x${safe.height}px to stay within browser memory limits.`);
  }

  const canvas = document.createElement('canvas');
  canvas.width = safe.width;
  canvas.height = safe.height;
  const ctx = canvas.getContext('2d')!;
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';

  try {
    if (opts.format === 'image/jpeg' || opts.bgColor !== 'transparent') {
      ctx.fillStyle = opts.bgColor === 'transparent' ? '#ffffff' : opts.bgColor;
      ctx.fillRect(0, 0, safe.width, safe.height);
    }

    let cursor = 0;
    for (let i = 0; i < files.length; i++) {
      const bmp = await decodeImageEXIFSafe(files[i]);
      try {
        const w = Math.max(1, Math.round(scaledDims[i].w * safe.scale));
        const h = Math.max(1, Math.round(scaledDims[i].h * safe.scale));
        const dx = isV ? Math.round((safe.width - w) / 2) : Math.round(cursor);
        const dy = isV ? Math.round(cursor) : Math.round((safe.height - h) / 2);
        ctx.drawImage(bmp, dx, dy, w, h);
        cursor += (isV ? scaledDims[i].h : scaledDims[i].w) * safe.scale + gap * safe.scale;
        opts.onLog?.(`Stitched ${i + 1}/${files.length}: ${files[i].name} (${w}x${h}px)`);
      } finally {
        bmp.close();
      }
      await yieldToMain();
    }

    const blob = await canvasToBlob(canvas, opts.format, opts.quality);
    return { blob, width: safe.width, height: safe.height };
  } finally {
    releaseCanvas(canvas);
  }
}

export async function resizeImageEngine(
  file: File,
  opts: {
    width: number;
    height: number;
    fit?: 'fill' | 'contain' | 'cover';
    bgColor?: string;
    format: ImageOutputFormat;
    quality: number;
  }
): Promise<{ blob: Blob; width: number; height: number }> {
  if (!Number.isFinite(opts.width) || !Number.isFinite(opts.height) || opts.width < 1 || opts.height < 1) {
    throw new Error('Target width and height must be positive numbers.');
  }

  const bmp = await decodeImageEXIFSafe(file);
  const safe = computeSafeCanvasDimensions(Math.round(opts.width), Math.round(opts.height));
  const fit = opts.fit || 'contain';

  const drawBox =
    fit === 'contain'
      ? (() => {
          const r = Math.min(safe.width / bmp.width, safe.height / bmp.height);
          const w = Math.max(1, Math.round(bmp.width * r));
          const h = Math.max(1, Math.round(bmp.height * r));
          return { x: Math.round((safe.width - w) / 2), y: Math.round((safe.height - h) / 2), w, h };
        })()
      : fit === 'cover'
      ? (() => {
          const r = Math.max(safe.width / bmp.width, safe.height / bmp.height);
          const w = Math.max(1, Math.round(bmp.width * r));
          const h = Math.max(1, Math.round(bmp.height * r));
          return { x: Math.round((safe.width - w) / 2), y: Math.round((safe.height - h) / 2), w, h };
        })()
      : { x: 0, y: 0, w: safe.width, h: safe.height };

  let cur: HTMLCanvasElement | ImageBitmap = bmp;
  const out = document.createElement('canvas');
  try {
    while (cur.width * 0.5 > drawBox.w || cur.height * 0.5 > drawBox.h) {
      const nextW = cur.width * 0.5 > drawBox.w ? Math.max(drawBox.w, Math.round(cur.width * 0.5)) : cur.width;
      const nextH = cur.height * 0.5 > drawBox.h ? Math.max(drawBox.h, Math.round(cur.height * 0.5)) : cur.height;
      if (nextW === cur.width && nextH === cur.height) break;
      const step = document.createElement('canvas');
      step.width = nextW;
      step.height = nextH;
      const sctx = step.getContext('2d')!;
      sctx.imageSmoothingEnabled = true;
      sctx.imageSmoothingQuality = 'high';
      sctx.drawImage(cur, 0, 0, nextW, nextH);
      if (cur instanceof HTMLCanvasElement) releaseCanvas(cur);
      else cur.close();
      cur = step;
    }

    out.width = safe.width;
    out.height = safe.height;
    const ctx = out.getContext('2d')!;
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    if (opts.format === 'image/jpeg' || (opts.bgColor && opts.bgColor !== 'transparent')) {
      ctx.fillStyle = !opts.bgColor || opts.bgColor === 'transparent' ? '#ffffff' : opts.bgColor;
      ctx.fillRect(0, 0, safe.width, safe.height);
    }
    ctx.drawImage(cur, drawBox.x, drawBox.y, drawBox.w, drawBox.h);
    return { blob: await canvasToBlob(out, opts.format, opts.quality), width: safe.width, height: safe.height };
  } finally {
    if (cur instanceof HTMLCanvasElement) releaseCanvas(cur);
    else cur.close();
    releaseCanvas(out);
  }
}

export async function imagesToPdfEngine(
  files: File[],
  opts: {
    pageMode: 'auto' | 'a4-portrait' | 'a4-landscape' | 'fit-image';
    marginMm: number;
    maxEdgePx: number;
    quality: number;
    onLog?: (m: string) => void;
  }
): Promise<{ blob: Blob; pageCount: number }> {
  if (!files.length) throw new Error('Stage at least one image before compiling a PDF.');

  const pdfDoc = await PDFDocument.create();
  const mmToPt = 72 / 25.4;
  const marginPt = opts.pageMode === 'fit-image' ? 0 : Math.max(0, Math.min(72, opts.marginMm * mmToPt));

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    const bmp = await decodeImageEXIFSafe(file);
    const canvas = document.createElement('canvas');
    try {
      const safe = computeSafeCanvasDimensions(bmp.width, bmp.height, opts.maxEdgePx, opts.maxEdgePx * opts.maxEdgePx);
      const isPngSource = file.type === 'image/png' || /\.png$/i.test(file.name);
      const useLosslessPng = isPngSource && !safe.wasClamped;

      let embeddedImg;
      if (useLosslessPng) {
        canvas.width = bmp.width;
        canvas.height = bmp.height;
        const ctx = canvas.getContext('2d')!;
        ctx.drawImage(bmp, 0, 0);
        const pngBlob = await canvasToBlob(canvas, 'image/png');
        embeddedImg = await pdfDoc.embedPng(await pngBlob.arrayBuffer());
      } else {
        canvas.width = safe.width;
        canvas.height = safe.height;
        const ctx = canvas.getContext('2d')!;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, safe.width, safe.height);
        ctx.imageSmoothingQuality = 'high';
        ctx.drawImage(bmp, 0, 0, safe.width, safe.height);
        const jpgBlob = await canvasToBlob(canvas, 'image/jpeg', opts.quality);
        embeddedImg = await pdfDoc.embedJpg(await jpgBlob.arrayBuffer());
      }

      if (opts.pageMode === 'fit-image') {
        const pw = embeddedImg.width * 0.75;
        const ph = embeddedImg.height * 0.75;
        const page = pdfDoc.addPage([pw, ph]);
        page.drawImage(embeddedImg, { x: 0, y: 0, width: pw, height: ph });
      } else {
        const isLandscape =
          opts.pageMode === 'a4-landscape' || (opts.pageMode === 'auto' && embeddedImg.width > embeddedImg.height);
        const [pw, ph] = isLandscape ? [PageSizes.A4[1], PageSizes.A4[0]] : [PageSizes.A4[0], PageSizes.A4[1]];
        const page = pdfDoc.addPage([pw, ph]);

        const availW = Math.max(36, pw - marginPt * 2);
        const availH = Math.max(36, ph - marginPt * 2);
        const scale = Math.min(availW / embeddedImg.width, availH / embeddedImg.height);
        const drawW = embeddedImg.width * scale;
        const drawH = embeddedImg.height * scale;

        page.drawImage(embeddedImg, {
          x: (pw - drawW) / 2,
          y: (ph - drawH) / 2,
          width: drawW,
          height: drawH,
        });
      }

      opts.onLog?.(`Compiled page ${i + 1}/${files.length}: ${file.name}${useLosslessPng ? ' (lossless PNG)' : ''}`);
      await yieldToMain();
    } catch (e) {
      throw new Error(`Failed on image #${i + 1} (${file.name}): ${e instanceof Error ? e.message : 'Decode error'}`);
    } finally {
      bmp.close();
      releaseCanvas(canvas);
    }
  }

  const bytes = await pdfDoc.save();
  return { blob: new Blob([new Uint8Array(bytes)], { type: 'application/pdf' }), pageCount: files.length };
}