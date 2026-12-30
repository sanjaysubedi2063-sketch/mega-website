export const MAX_CANVAS_DIM = 8192;
export const MAX_CANVAS_AREA = 16_777_216;

export interface SafeDimensions {
  width: number;
  height: number;
  scale: number;
  wasClamped: boolean;
}

export function computeSafeCanvasDimensions(
  rawWidth: number,
  rawHeight: number,
  maxDim = MAX_CANVAS_DIM,
  maxArea = MAX_CANVAS_AREA
): SafeDimensions {
  const w = Math.max(1, Number.isFinite(rawWidth) ? rawWidth : 1);
  const h = Math.max(1, Number.isFinite(rawHeight) ? rawHeight : 1);
  const dimScale = Math.min(1, maxDim / Math.max(w, h));
  const areaScale = Math.min(1, Math.sqrt(maxArea / (w * h)));
  const scale = Math.min(dimScale, areaScale);

  return {
    width: Math.max(1, Math.round(w * scale)),
    height: Math.max(1, Math.round(h * scale)),
    scale,
    wasClamped: scale < 0.999,
  };
}

/** Largest sides the file formats themselves allow. */
export const MAX_SIDE = { 'image/png': 65_500, 'image/jpeg': 65_500, 'image/webp': 16_383 } as const;

/** Canvas sizes to try, from large (desktop browsers) to the size every phone can handle. */
const CANVAS_TIERS = [
  { dim: 65_500, area: 120_000_000 },
  { dim: 32_767, area: 120_000_000 },
  { dim: 16_384, area: 64_000_000 },
  { dim: MAX_CANVAS_DIM, area: MAX_CANVAS_AREA },
];

/** The different sizes to try for a picture, the wanted size first. */
export function canvasSizesToTry(width: number, height: number, maxSide: number): SafeDimensions[] {
  const sizes: SafeDimensions[] = [];
  for (const tier of CANVAS_TIERS) {
    const next = computeSafeCanvasDimensions(width, height, Math.min(maxSide, tier.dim), tier.area);
    const last = sizes[sizes.length - 1];
    if (!last || last.width !== next.width || last.height !== next.height) sizes.push(next);
  }
  return sizes;
}

/**
 * Browsers do not say how large a canvas may be: one that is too large just stays blank or cannot be saved.
 * So each size is checked, and the next smaller one is used when it does not work.
 */
export async function renderToBlob(
  width: number,
  height: number,
  mimeType: keyof typeof MAX_SIDE,
  quality: number,
  draw: (ctx: CanvasRenderingContext2D, size: SafeDimensions) => void | Promise<void>,
): Promise<{ blob: Blob; size: SafeDimensions }> {
  const sizes = canvasSizesToTry(width, height, MAX_SIDE[mimeType]);
  let failure: unknown = null;
  for (const size of sizes) {
    const canvas = document.createElement('canvas');
    try {
      canvas.width = size.width;
      canvas.height = size.height;
      const ctx = canvas.getContext('2d');
      if (!ctx) throw new Error('This picture is too large for your browser.');
      ctx.fillStyle = '#000';
      ctx.fillRect(size.width - 1, size.height - 1, 1, 1);
      if (ctx.getImageData(size.width - 1, size.height - 1, 1, 1).data[3] !== 255) {
        throw new Error('This picture is too large for your browser.');
      }
      ctx.clearRect(0, 0, size.width, size.height);
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      await draw(ctx, size);
      return { blob: await canvasToBlob(canvas, mimeType, quality), size };
    } catch (e) {
      failure = e;
    } finally {
      releaseCanvas(canvas);
    }
  }
  throw failure instanceof Error ? failure : new Error('This picture could not be created.');
}

export function releaseCanvas(canvas: HTMLCanvasElement | null | undefined): void {
  if (!canvas) return;
  canvas.width = 0;
  canvas.height = 0;
}

export function yieldToMain(): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, 0));
}

export function canvasToBlob(
  canvas: HTMLCanvasElement,
  mimeType: 'image/png' | 'image/jpeg' | 'image/webp' = 'image/png',
  quality = 0.92
): Promise<Blob> {
  if (canvas.width < 1 || canvas.height < 1) {
    return Promise.reject(new Error('Cannot encode an empty 0x0 canvas.'));
  }
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (!blob || blob.size === 0) {
          reject(new Error('Canvas encoding returned an empty Blob (browser memory limit reached).'));
          return;
        }
        resolve(blob);
      },
      mimeType,
      mimeType === 'image/png' ? undefined : quality
    );
  });
}

export async function decodeImageEXIFSafe(file: Blob): Promise<ImageBitmap> {
  if (typeof createImageBitmap === 'function') {
    try {
      return await createImageBitmap(file, { imageOrientation: 'from-image' });
    } catch {
      // Fallback for SVGs or browsers without imageOrientation support
    }
  }
  const url = URL.createObjectURL(file);
  const tmpCanvas = document.createElement('canvas');
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error('Browser could not decode this image file.'));
      el.src = url;
    });
    if (typeof img.decode === 'function') {
      try { await img.decode(); } catch {}
    }
    const w = Math.max(1, img.naturalWidth || img.width || 1024);
    const h = Math.max(1, img.naturalHeight || img.height || 1024);
    const safe = computeSafeCanvasDimensions(w, h);
    tmpCanvas.width = safe.width;
    tmpCanvas.height = safe.height;
    const ctx = tmpCanvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0, safe.width, safe.height);
    return await createImageBitmap(tmpCanvas);
  } finally {
    URL.revokeObjectURL(url);
    releaseCanvas(tmpCanvas);
  }
}

export function friendlyPdfError(err: unknown, fallback = 'Unable to read PDF document.'): Error {
  const msg = err instanceof Error ? err.message : String(err || '');
  const name = err instanceof Error ? err.name : '';
  if (/password/i.test(name) || /password/i.test(msg)) {
    return new Error('This PDF is password-protected. Please unlock it before converting.');
  }
  if (/InvalidPDF|corrupt|header|XRef/i.test(name + ' ' + msg)) {
    return new Error('This PDF appears corrupted or malformed and could not be parsed.');
  }
  return err instanceof Error ? err : new Error(fallback);
}