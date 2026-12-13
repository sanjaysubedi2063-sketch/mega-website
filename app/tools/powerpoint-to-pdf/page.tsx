'use client';

import { useEffect, useMemo, useState } from 'react';
import { Download, FileSpreadsheet } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { powerpointToPdfEngine } from '@/lib/engines/office-tools';

export default function PowerpointToPdfPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Upload a .pptx presentation to export as PDF.']);
  const [result, setResult] = useState<{ blob: Blob; info: string; thumbUrls: string[] } | null>(null);

  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);

  const clearResult = () => {
    setResult((prev) => {
      if (prev) prev.thumbUrls.forEach((u) => pool.revoke(u));
      return null;
    });
  };

  const handleFiles = async (files: File[]) => {
    const f = files[0];
    setBanner(null);
    clearResult();
    if (!f.name.toLowerCase().endsWith('.pptx')) {
      setFile(null);
      setBanner({ type: 'error', message: 'Please upload a valid .pptx PowerPoint deck.' });
      return;
    }
    setFile(f);
    log(`Loaded "${f.name}" (${formatBytes(f.size)})`);
  };

  const handleConvert = async () => {
    if (!file || busy) return;
    setBusy(true);
    setBanner(null);
    clearResult();
    try {
      const out = await powerpointToPdfEngine(file, { onLog: log });
      const thumbUrls = out.previewThumbs.map((b) => pool.create(b));
      const info = `${out.slideCount} slide(s) | ${formatBytes(out.blob.size)}`;
      setResult({ blob: out.blob, info, thumbUrls });
      setBanner({ type: 'success', message: `Converted presentation to PDF (${info}).` });
    } catch (err) {
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'PPTX to PDF conversion failed.' });
    } finally {
      setBusy(false);
    }
  };
  return (
    <ConverterShell
      title="PowerPoint to PDF (.pptx)"
      subtitle="Renders PPTX slides, backgrounds, shapes, and embedded images into a shareable PDF."
      accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
      busy={busy}
      dropLabel={file ? `${file.name} (${formatBytes(file.size)})` : 'Drop a .pptx deck to convert to PDF'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3 text-xs">
          <button
            type="button"
            disabled={busy || !file}
            onClick={handleConvert}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <FileSpreadsheet className="h-4 w-4" />
            {busy ? 'Rendering Slides...' : 'Convert PowerPoint to PDF'}
          </button>

          {result && (
            <button
              type="button"
              onClick={() =>
                triggerBlobDownload(result.blob, `${sanitizeFileName(file?.name || 'Presentation')}.pdf`)
              }
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700"
            >
              <Download className="h-4 w-4" />
              Download PDF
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
          <p className="py-16 text-center text-sm text-slate-500">Converted slide previews will appear here.</p>
        )
      }
    />
  );
}