'use client';

import { useEffect, useMemo, useState } from 'react';
import { Archive, Download, Images } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { pdfToImagesEngine, probePdfDocument, PdfImageMime } from '@/lib/engines/pdf-export';

interface PagePreviewItem {
  pageNumber: number;
  fileName: string;
  blob: Blob;
  url: string;
  dims: string;
}

export default function PdfToImagesPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const [source, setSource] = useState<{ file: File; pageCount: number; dimsPt: string } | null>(null);
  const [format, setFormat] = useState<PdfImageMime>('image/png');
  const [scale, setScale] = useState(2);
  const [quality, setQuality] = useState(0.92);
  const [pageRange, setPageRange] = useState('');
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Upload a PDF document to export pages as images.']);
  const [result, setResult] = useState<{ pages: PagePreviewItem[]; zipBlob: Blob; info: string } | null>(null);

  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);

  const clearResult = () => {
    setResult((prev) => {
      if (prev) prev.pages.forEach((p) => pool.revoke(p.url));
      return null;
    });
  };

  const handleFiles = async (files: File[]) => {
    const file = files[0];
    setBanner(null);
    clearResult();
    const check = await validateUploadedFile(file, 'pdf');
    if (!check.ok) {
      setSource(null);
      setBanner({ type: 'error', message: check.error || 'Invalid PDF file.' });
      return;
    }
    try {
      const meta = await probePdfDocument(file);
      setSource({ file, pageCount: meta.pageCount, dimsPt: `${meta.widthPt}x${meta.heightPt} pt` });
      setPageRange('');
      log(`Loaded "${file.name}" (${meta.pageCount} page(s), ${formatBytes(file.size)})`);
    } catch (err) {
      setSource(null);
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'Could not read PDF structure.' });
    }
  };

  const handleExport = async () => {
    if (!source || busy) return;
    setBusy(true);
    setBanner(null);
    clearResult();
    try {
      const out = await pdfToImagesEngine(source.file, { format, scale, quality, pageRange, onLog: log });
      const previewPages: PagePreviewItem[] = out.pages.map((p) => ({
        pageNumber: p.pageNumber,
        fileName: p.fileName,
        blob: p.blob,
        url: pool.create(p.blob),
        dims: `${p.width}x${p.height}px`,
      }));
      const info = `${previewPages.length} image(s) • ZIP ${formatBytes(out.zipBlob.size)}`;
      setResult({ pages: previewPages, zipBlob: out.zipBlob, info });
      setBanner({ type: 'success', message: `Exported ${previewPages.length} page(s) (${info}).` });
    } catch (err) {
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'PDF image export failed.' });
    } finally {
      setBusy(false);
    }
  };
  return (
    <ConverterShell
      title="PDF to Images"
      subtitle="Render PDF pages to PNG, JPEG, or WebP with single-click ZIP bundling."
      accept=".pdf,application/pdf"
      busy={busy}
      dropLabel={source ? `${source.file.name} (${source.pageCount} pages)` : 'Drop a PDF file to export pages'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3 text-xs">
          <div className="grid grid-cols-2 gap-2">
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Image Format</span>
              <select
                value={format}
                onChange={(e) => setFormat(e.target.value as PdfImageMime)}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value="image/png">PNG (Crisp text)</option>
                <option value="image/jpeg">JPEG (Compact)</option>
                <option value="image/webp">WebP (Modern)</option>
              </select>
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Render Scale</span>
              <select
                value={scale}
                onChange={(e) => setScale(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value={1.5}>1.5x (108 DPI)</option>
                <option value={2}>2.0x (144 DPI)</option>
                <option value={3}>3.0x (216 DPI)</option>
              </select>
            </label>
            <label className="col-span-2 space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">
                Page Range (optional — blank for all {source ? source.pageCount : ''} pages)
              </span>
              <input
                type="text"
                placeholder="e.g. 1-3, 5"
                value={pageRange}
                onChange={(e) => setPageRange(e.target.value)}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              />
            </label>
          </div>

          {format !== 'image/png' && (
            <label className="block">
              <span className="font-medium text-slate-600 dark:text-zinc-400">
                Compression Quality: {Math.round(quality * 100)}%
              </span>
              <input
                type="range"
                min={0.5}
                max={1}
                step={0.02}
                value={quality}
                onChange={(e) => setQuality(Number(e.target.value))}
                className="w-full"
              />
            </label>
          )}

          <button
            type="button"
            disabled={busy || !source}
            onClick={handleExport}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <Images className="h-4 w-4" />
            {busy ? 'Rendering Pages...' : 'Export PDF Pages'}
          </button>

          {result && (
            <button
              type="button"
              onClick={() =>
                triggerBlobDownload(result.zipBlob, `${sanitizeFileName(source?.file.name || 'PDF_Pages')}_images.zip`)
              }
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700"
            >
              <Archive className="h-4 w-4" />
              Download All ({result.pages.length}) as ZIP
            </button>
          )}
        </div>
      }
      preview={
        result ? (
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            {result.pages.map((p) => (
              <div key={p.pageNumber} className="flex flex-col justify-between rounded-lg border border-slate-300 bg-white p-2.5 shadow-xs">
                <img src={p.url} alt={`Page ${p.pageNumber}`} className="mx-auto max-h-64 rounded border border-slate-200 object-contain" />
                <div className="mt-2 flex items-center justify-between text-xs text-slate-700">
                  <span className="font-medium">Page {p.pageNumber} ({p.dims})</span>
                  <button
                    type="button"
                    onClick={() => triggerBlobDownload(p.blob, p.fileName)}
                    className="inline-flex items-center gap-1 rounded bg-slate-100 px-2 py-1 font-medium text-indigo-700 hover:bg-indigo-50"
                  >
                    <Download className="h-3.5 w-3.5" /> Save
                  </button>
                </div>
              </div>
            ))}
          </div>
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">Exported page thumbnails and ZIP download will appear here.</p>
        )
      }
    />
  );
}