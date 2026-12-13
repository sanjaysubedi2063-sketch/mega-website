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