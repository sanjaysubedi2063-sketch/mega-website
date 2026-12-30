import {
  convertDocxViaServer,
  getConfiguredConverterApiUrl,
  isServerConversionConfigured,
  type OfficePageSize,
} from './office-server-client';
import { resolveEffectivePageCount } from './docx-draft-utils';
import type { CustomFontFiles } from './docx-pdfmake-fallback';

export type WordToPdfMode = 'offline-draft' | 'server-libreoffice';
export type WordToPdfPageSize = OfficePageSize;

export interface WordToPdfOptions {
  pageSize: WordToPdfPageSize;
  /**
   * Explicit conversion mode. Defaults to strictly local `offline-draft` so no file is ever uploaded silently.
   */
  mode?: WordToPdfMode;
  apiUrl?: string;
  signal?: AbortSignal;
  customFontFamily?: string;
  onLog?: (msg: string) => void;
}

export interface WordToPdfResult {
  blob: Blob;
  pageCount: number;
  previewThumbs: Blob[];
  engine: 'libreoffice-server' | 'browser-pdfmake-draft';
  warnings: string[];
  elapsedMs?: number;
  cacheStatus?: string;
}

export { getConfiguredConverterApiUrl, isServerConversionConfigured };

export async function loadCustomFontFromUrl(
  familyName: string,
  urls: CustomFontFiles,
): Promise<void> {
  const mod = await import('./docx-pdfmake-fallback');
  return mod.loadCustomFontFromUrl(familyName, urls);
}

export async function loadSafeOoxmlZip(file: File, expectedMarker = 'word/document.xml') {
  const mod = await import('./docx-pdfmake-fallback');
  return mod.loadSafeOoxmlZip(file, expectedMarker);
}

export async function wordToPdfEngine(
  file: File,
  opts: WordToPdfOptions,
): Promise<WordToPdfResult> {
  const mode: WordToPdfMode = opts.mode ?? 'offline-draft';

  if (mode === 'server-libreoffice') {
    const serverRes = await convertDocxViaServer(file, {
      pageSize: opts.pageSize,
      apiUrl: opts.apiUrl,
      signal: opts.signal,
      onLog: opts.onLog,
    });
    const { renderPdfThumbnails } = await import('./pdf-thumbnails');
    const thumbs = await renderPdfThumbnails(serverRes.blob, { onLog: opts.onLog });
    return {
      blob: serverRes.blob,
      pageCount: resolveEffectivePageCount(thumbs.pageCount, serverRes.pageCount),
      previewThumbs: thumbs.previewThumbs,
      engine: 'libreoffice-server',
      warnings: [],
      elapsedMs: serverRes.elapsedMs,
      cacheStatus: serverRes.cacheStatus,
    };
  }

  // Strictly client-side Offline Browser Draft mode (zero network upload; lazy-loaded on demand)
  const [{ compileDocxToPdfDraft }, { renderPdfThumbnails }] = await Promise.all([
    import('./docx-pdfmake-fallback'),
    import('./pdf-thumbnails'),
  ]);
  const draft = await compileDocxToPdfDraft(file, {
    pageSize: opts.pageSize,
    customFontFamily: opts.customFontFamily,
    onLog: opts.onLog,
  });
  for (const w of draft.warnings) {
    opts.onLog?.(`Warning: ${w}`);
  }
  const thumbs = await renderPdfThumbnails(draft.blob, { onLog: opts.onLog });
  return {
    blob: draft.blob,
    pageCount: thumbs.pageCount,
    previewThumbs: thumbs.previewThumbs,
    engine: 'browser-pdfmake-draft',
    warnings: draft.warnings,
  };
}