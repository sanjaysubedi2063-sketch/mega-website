import type JSZip from 'jszip';
import { canvasToBlob } from '@/lib/canvas-engine';
import { openMetafile, openTiff } from './docx-metafile';

/** Opens the pictures of a Word package and keeps them ready for the PDF, each one once. */

function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(new Error('Failed to encode embedded image.'));
    r.readAsDataURL(blob);
  });
}

type Drawable = { source: CanvasImageSource; width: number; height: number; close: () => void };

export class DocxImages {
  readonly data: Record<string, string> = {};
  private cache = new Map<string, Promise<string | null>>();
  private count = 0;

  constructor(private zip: JSZip) {}

  /** Key of the picture in `data`, or null when it cannot be opened. `size` is its size on paper in points. */
  load(path: string, crop: [number, number, number, number], size: [number, number]): Promise<string | null> {
    const vector = /\.(emf|wmf|emz|wmz|svg)$/i.test(path);
    const id = `${path}|${crop.map((c) => c.toFixed(4)).join(',')}|${vector ? size.map((s) => Math.round(s)).join('x') : ''}`;
    let job = this.cache.get(id);
    if (!job) {
      job = this.decode(path, crop, size)
        .catch(() => null)
        .then((url) => {
          if (!url) return null;
          const key = `img${this.count++}`;
          this.data[key] = url;
          return key;
        });
      this.cache.set(id, job);
    }
    return job;
  }

  private async decode(path: string, crop: [number, number, number, number], size: [number, number]): Promise<string | null> {
    const inline = /^data:image\/[a-z+.-]+;base64,/i.test(path);
    const entry = inline ? null : this.zip.file(path) || this.zip.file(decodeURIComponent(path));
    if (!entry && !inline) return null;
    let bytes: Uint8Array = entry ? await entry.async('uint8array') : Uint8Array.from(atob(path.split(',')[1]), (c) => c.charCodeAt(0));
    if (bytes[0] === 0x1f && bytes[1] === 0x8b) bytes = await gunzip(bytes);

    const isPng = bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47;
    const isJpg = bytes[0] === 0xff && bytes[1] === 0xd8;
    const head = new TextDecoder('latin1').decode(bytes.subarray(0, 400));
    const isSvg = /<svg[\s>]/i.test(head) || (/\.svg$/i.test(path) && /<\?xml|<!--/.test(head));
    // Trust the bytes, not the file extension: the PDF library stops on a mislabelled or damaged image
    const blob = new Blob([bytes as BlobPart], { type: isPng ? 'image/png' : isJpg ? 'image/jpeg' : isSvg ? 'image/svg+xml' : '' });
    const cropped = crop.some((c) => c > 0.001);
    const full: [number, number] = [size[0] / Math.max(0.01, 1 - crop[0] - crop[2]), size[1] / Math.max(0.01, 1 - crop[1] - crop[3])];
    const picture = isSvg ? await openSvg(blob, full) : (await openBitmap(blob)) || fromCanvas((await openMetafile(bytes, full)) || (await openTiff(bytes)));
    if (!picture) return null;
    try {
      const plainPng = isPng && bytes[24] <= 8 && bytes[28] === 0;
      if (!cropped && (isJpg || plainPng)) return await blobToDataUrl(blob);
      const [l, t, r, b] = crop;
      const sw = Math.max(1, picture.width * (1 - l - r));
      const sh = Math.max(1, picture.height * (1 - t - b));
      const c = document.createElement('canvas');
      c.width = Math.round(sw);
      c.height = Math.round(sh);
      const ctx = c.getContext('2d');
      if (!ctx) return null;
      ctx.drawImage(picture.source, picture.width * l, picture.height * t, sw, sh, 0, 0, c.width, c.height);
      // Photos stay small as JPEG; everything else may have transparent parts
      const url = await blobToDataUrl(await canvasToBlob(c, isJpg ? 'image/jpeg' : 'image/png', 0.92));
      c.width = 0;
      c.height = 0;
      return url;
    } finally {
      picture.close();
    }
  }
}

async function gunzip(bytes: Uint8Array): Promise<Uint8Array> {
  const stream = new Blob([bytes as BlobPart]).stream().pipeThrough(new DecompressionStream('gzip'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

function fromCanvas(c: HTMLCanvasElement | null): Drawable | null {
  return c && { source: c, width: c.width, height: c.height, close: () => { c.width = 0; c.height = 0; } };
}

async function openBitmap(blob: Blob): Promise<Drawable | null> {
  try {
    const bmp = await createImageBitmap(blob, { imageOrientation: 'none' }).catch(() => createImageBitmap(blob));
    return { source: bmp, width: bmp.width, height: bmp.height, close: () => bmp.close() };
  } catch {
    return null;
  }
}

/** Drawings without pixels are painted at about 300 dots per inch for their size on paper. */
async function openSvg(blob: Blob, full: [number, number]): Promise<Drawable | null> {
  const url = URL.createObjectURL(blob);
  try {
    const img = new Image();
    await new Promise<void>((resolve, reject) => {
      img.onload = () => resolve();
      img.onerror = () => reject(new Error('not an SVG'));
      img.src = url;
    });
    const k = Math.min(4, 4000 / Math.max(full[0], full[1], 1));
    const c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(full[0] * k));
    c.height = Math.max(1, Math.round(full[1] * k));
    c.getContext('2d')?.drawImage(img, 0, 0, c.width, c.height);
    return fromCanvas(c);
  } catch {
    return null;
  } finally {
    URL.revokeObjectURL(url);
  }
}
