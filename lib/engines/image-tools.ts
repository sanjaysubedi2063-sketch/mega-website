import {
  releaseCanvas,
  renderToBlob,
  yieldToMain,
  decodeImageEXIFSafe,
} from '../canvas-engine';
import { explainUnreadableImage, type DetectedFileKind } from '../file-sniffer';

export type ImageOutputFormat = 'image/png' | 'image/jpeg' | 'image/webp';

export interface ImageResult {
  blob: Blob;
  width: number;
  height: number;
  /** The wanted size was too large for the browser or the format, so the picture is smaller. */
  reduced: boolean;
}

/** JPG pictures stay JPG and WebP stays WebP. Everything else, or a mix, becomes PNG so nothing is lost. */
export function matchingFormat(kinds: DetectedFileKind[]): ImageOutputFormat {
  if (kinds.length > 0 && kinds.every((k) => k === 'jpeg' || k === 'heic')) return 'image/jpeg';
  if (kinds.length > 0 && kinds.every((k) => k === 'webp')) return 'image/webp';
  return 'image/png';
}

/** File name ending for what was really saved: some browsers save PNG when asked for WebP. */
export function extensionFor(blob: Blob): 'jpg' | 'webp' | 'png' {
  return blob.type === 'image/jpeg' ? 'jpg' : blob.type === 'image/webp' ? 'webp' : 'png';
}

/** What the person should know about a result that is not exactly what was asked for. */
export function resultNotes(out: ImageResult, format: ImageOutputFormat): string {
  const notes: string[] = [];
  if (out.reduced) notes.push(`The full size is too large for ${format === 'image/webp' ? 'WebP or ' : ''}this browser, so the picture was made smaller: ${out.width}x${out.height}px.`);
  if (out.blob.type && out.blob.type !== format) notes.push(`This browser cannot save that format, so the picture is ${extensionFor(out.blob).toUpperCase()}.`);
  return notes.join(' ');
}

/** Where each picture starts and ends along the strip. Shared edges leave no thin line between pictures. */
export function stripEdges(lengths: number[], gap: number, scale: number): Array<{ start: number; end: number }> {
  let at = 0;
  return lengths.map((length) => {
    const start = Math.round(at * scale);
    const end = Math.max(start + 1, Math.round((at + length) * scale));
    at += length + gap;
    return { start, end };
  });
}

async function openImage(file: File): Promise<ImageBitmap> {
  try {
    return await decodeImageEXIFSafe(file);
  } catch {
    throw new Error(await explainUnreadableImage(file));
  }
}

export async function probeImageDimensions(file: File): Promise<{ width: number; height: number }> {
  const bmp = await openImage(file);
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
): Promise<ImageResult> {
  if (!files.length) throw new Error('Select at least one image to merge.');

  const dimsList: Array<{ width: number; height: number }> = [];
  for (const file of files) dimsList.push(await probeImageDimensions(file));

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

  const { blob, size } = await renderToBlob(rawW, rawH, opts.format, opts.quality, async (ctx, target) => {
    if (opts.format === 'image/jpeg' || opts.bgColor !== 'transparent') {
      ctx.fillStyle = opts.bgColor === 'transparent' ? '#ffffff' : opts.bgColor;
      ctx.fillRect(0, 0, target.width, target.height);
    }
    const edges = stripEdges(scaledDims.map((d) => (isV ? d.h : d.w)), gap, target.scale);
    for (let i = 0; i < files.length; i++) {
      const bmp = await openImage(files[i]);
      try {
        const { start, end } = edges[i];
        const cross = Math.max(1, Math.round((isV ? scaledDims[i].w : scaledDims[i].h) * target.scale));
        const side = Math.round(((isV ? target.width : target.height) - cross) / 2);
        if (isV) ctx.drawImage(bmp, side, start, cross, end - start);
        else ctx.drawImage(bmp, start, side, end - start, cross);
        opts.onLog?.(`Added ${i + 1}/${files.length}: ${files[i].name}`);
      } finally {
        bmp.close();
      }
      await yieldToMain();
    }
  });
  return { blob, width: size.width, height: size.height, reduced: size.wasClamped };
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
): Promise<ImageResult> {
  if (!Number.isFinite(opts.width) || !Number.isFinite(opts.height) || opts.width < 1 || opts.height < 1) {
    throw new Error('Target width and height must be positive numbers.');
  }

  const bmp = await openImage(file);
  const wanted = { width: Math.round(opts.width), height: Math.round(opts.height) };
  const fit = opts.fit || 'contain';
  const boxFor = (width: number, height: number) => {
    if (fit === 'fill') return { x: 0, y: 0, w: width, h: height };
    const r = (fit === 'contain' ? Math.min : Math.max)(width / original.width, height / original.height);
    const w = Math.max(1, Math.round(original.width * r));
    const h = Math.max(1, Math.round(original.height * r));
    return { x: Math.round((width - w) / 2), y: Math.round((height - h) / 2), w, h };
  };
  const original = { width: bmp.width, height: bmp.height };
  const drawBox = boxFor(wanted.width, wanted.height);

  let cur: HTMLCanvasElement | ImageBitmap = bmp;
  try {
    // Halving step by step keeps strongly reduced pictures smooth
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

    const { blob, size } = await renderToBlob(wanted.width, wanted.height, opts.format, opts.quality, (ctx, target) => {
      if (opts.format === 'image/jpeg' || (opts.bgColor && opts.bgColor !== 'transparent')) {
        ctx.fillStyle = !opts.bgColor || opts.bgColor === 'transparent' ? '#ffffff' : opts.bgColor;
        ctx.fillRect(0, 0, target.width, target.height);
      }
      const box = boxFor(target.width, target.height);
      ctx.drawImage(cur, box.x, box.y, box.w, box.h);
    });
    return { blob, width: size.width, height: size.height, reduced: size.wasClamped };
  } finally {
    if (cur instanceof HTMLCanvasElement) releaseCanvas(cur);
    else cur.close();
  }
}

