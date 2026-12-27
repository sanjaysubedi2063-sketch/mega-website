import { canvasToBlob } from '@/lib/canvas-engine';
import { getPdfJs } from '@/lib/pdf-worker';

export interface PdfThumbnailResult {
  pageCount: number;
  previewThumbs: Blob[];
}

export interface PdfThumbnailOptions {
  maxPages?: number;
  scale?: number;
  onLog?: (msg: string) => void;
}

export async function renderPdfThumbnails(
  pdfBlob: Blob,
  opts: PdfThumbnailOptions = {},
): Promise<PdfThumbnailResult> {
  const maxPages = Math.max(1, opts.maxPages ?? 12);
  const scale = opts.scale ?? 0.65;
  const pdfjs = getPdfJs();
  const data = new Uint8Array(await pdfBlob.arrayBuffer());
  const loadingTask = pdfjs.getDocument({ data });
  const pdfDoc = await loadingTask.promise;

  try {
    const pageCount = pdfDoc.numPages;
    const renderCount = Math.min(pageCount, maxPages);
    const previewThumbs: Blob[] = [];

    for (let pageNum = 1; pageNum <= renderCount; pageNum++) {
      const page = await pdfDoc.getPage(pageNum);
      const viewport = page.getViewport({ scale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round(viewport.width));
      canvas.height = Math.max(1, Math.round(viewport.height));

      const ctx = canvas.getContext('2d');
      if (!ctx) {
        page.cleanup();
        continue;
      }

      try {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport }).promise;
        previewThumbs.push(await canvasToBlob(canvas, 'image/png'));
      } finally {
        page.cleanup();
        canvas.width = 0;
        canvas.height = 0;
      }
    }

    if (pageCount > renderCount) {
      opts.onLog?.(`Rendered preview thumbnails for first ${renderCount} of ${pageCount} pages.`);
    }
    return { pageCount, previewThumbs };
  } finally {
    await pdfDoc.destroy();
  }
}