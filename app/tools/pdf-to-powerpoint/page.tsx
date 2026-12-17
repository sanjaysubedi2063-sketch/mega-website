'use client';

import { useEffect, useMemo, useState } from 'react';
import { Download, Presentation } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { pdfToPowerpointEngine, probePdfDocument } from '@/lib/engines/pdf-export';

export default function PdfToPowerpointPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const [source, setSource] = useState<{ file: File; pageCount: number } | null>(null);
  const [mode, setMode] = useState<'editable' | 'visual'>('editable');
  const [scale, setScale] = useState(2);
  const [quality, setQuality] = useState(0.88);
  const [pageRange, setPageRange] = useState('');
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Upload a PDF to generate a .pptx slide deck.']);
  const [result, setResult] = useState<{ blob: Blob; info: string; thumbUrls: string[] } | null>(null);

  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);

  const clearResult = () => {
    setResult((prev) => {
      if (prev) prev.thumbUrls.forEach((u) => pool.revoke(u));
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
      setSource({ file, pageCount: meta.pageCount });
      setPageRange('');
      log(`Loaded "${file.name}" (${meta.pageCount} page(s), ${meta.widthPt}x${meta.heightPt} pt)`);
    } catch (err) {
      setSource(null);
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'Unable to parse PDF.' });
    }
  };

  const handleConvert = async () => {
    if (!source || busy) return;
    setBusy(true);
    setBanner(null);
    clearResult();
    try {
      const out = await pdfToPowerpointEngine(source.file, { mode, scale, quality, pageRange, onLog: log });
      const thumbUrls = out.previewThumbs.map((b) => pool.create(b));
      const info = `${out.slideCount} slide(s) • ${out.aspectLabel} • ${formatBytes(out.blob.size)}`;
      setResult({ blob: out.blob, info, thumbUrls });
      setBanner({ type: 'success', message: `Generated PowerPoint deck (${info}).` });
    } catch (err) {
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'PPTX generation failed.' });
    } finally {
      setBusy(false);
    }
  };
  return (
    <ConverterShell
      title="PDF to PowerPoint (.pptx)"
      subtitle="Renders PDF pages into crisp slides with adaptive aspect ratio and balanced compression."
      accept=".pdf,application/pdf"
      busy={busy}
      dropLabel={source ? `${source.file.name} (${source.pageCount} pages)` : 'Drop a PDF file to convert to PPTX'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3 text-xs">
          <div className="grid grid-cols-1 gap-2">
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Slide Conversion Mode</span>
              <select
                value={mode}
                onChange={(e) => setMode(e.target.value as 'editable' | 'visual')}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value="editable">Editable Slides (Native Text Boxes + Figures)</option>
                <option value="visual">Exact Visual Slides (High-DPI Slide Images)</option>
              </select>
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Slide Render Sharpness</span>
              <select
                value={scale}
                onChange={(e) => setScale(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value={1.5}>1.5x (Fast / Compact Deck)</option>
                <option value={2}>2.0x (Balanced HD Slides)</option>
                <option value={2.5}>2.5x (High-Detail Projector)</option>
              </select>
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">
                Page Range (optional -- blank for all {source ? source.pageCount : ''} pages)
              </span>
              <input
                type="text"
                placeholder="e.g. 1-10"
                value={pageRange}
                onChange={(e) => setPageRange(e.target.value)}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              />
            </label>
          </div>

          <label className="block">
            <span className="font-medium text-slate-600 dark:text-zinc-400">
              JPEG Slide Quality: {Math.round(quality * 100)}%
            </span>
            <input
              type="range"
              min={0.55}
              max={0.98}
              step={0.03}
              value={quality}
              onChange={(e) => setQuality(Number(e.target.value))}
              className="w-full"
            />
          </label>

          <button
            type="button"
            disabled={busy || !source}
            onClick={handleConvert}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <Presentation className="h-4 w-4" />
            {busy ? 'Building Slides...' : 'Convert PDF to PowerPoint'}
          </button>

          {result && (
            <button
              type="button"
              onClick={() =>
                triggerBlobDownload(result.blob, `${sanitizeFileName(source?.file.name || 'Presentation')}.pptx`)
              }
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700"
            >
              <Download className="h-4 w-4" />
              Download PowerPoint (.pptx)
            </button>
          )}
        </div>
      }
      preview={
        result ? (
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            {result.thumbUrls.map((url, idx) => (
              <div key={idx} className="rounded-lg border border-slate-300 bg-white p-2 shadow-xs">
                <img src={url} alt={`Slide ${idx + 1}`} className="mx-auto max-h-52 rounded border border-slate-200 object-contain" />
                <div className="mt-1.5 text-center text-xs font-medium text-slate-600">Slide {idx + 1}</div>
              </div>
            ))}
          </div>
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">Generated slide previews will appear here.</p>
        )
      }
    />
  );
}