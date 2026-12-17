'use client';

import { useEffect, useMemo, useState } from 'react';
import { Download, FileText } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { wordToPdfEngine } from '@/lib/engines/office-tools';

export default function WordToPdfPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const [file, setFile] = useState<File | null>(null);
  const [pageSize, setPageSize] = useState<'NATIVE' | 'A4' | 'LETTER'>('NATIVE');
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Upload a .docx Word document to convert to PDF.']);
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
    const check = await validateUploadedFile(f, 'docx');
    if (!check.ok) {
      setFile(null);
      setBanner({ type: 'error', message: check.error || 'Please upload a valid .docx Word document.' });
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
      const out = await wordToPdfEngine(file, { pageSize, onLog: log });
      const thumbUrls = out.previewThumbs.map((b) => pool.create(b));
      const info = `${out.pageCount} page(s) • ${pageSize} • ${formatBytes(out.blob.size)}`;
      setResult({ blob: out.blob, info, thumbUrls });
      setBanner({ type: 'success', message: `Converted Word document to PDF (${info}).` });
    } catch (err) {
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'Word to PDF conversion failed.' });
    } finally {
      setBusy(false);
    }
  };
  return (
    <ConverterShell
      title="Word to PDF"
      subtitle="Turn .docx files into clean, print-ready PDFs with preserved headings, tables, and images."
      accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
      busy={busy}
      dropLabel={file ? `${file.name} (${formatBytes(file.size)})` : 'Drop a .docx Word file to convert'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3 text-xs">
          <label className="block space-y-1">
            <span className="font-medium text-slate-600 dark:text-zinc-400">PDF Page Size</span>
            <select
              value={pageSize}
              onChange={(e) => setPageSize(e.target.value as 'NATIVE' | 'A4' | 'LETTER')}
              className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
            >
              <option value="NATIVE">Original Word Page Size</option>
              <option value="A4">A4 (210 x 297 mm)</option>
              <option value="LETTER">US Letter (8.5 x 11 in)</option>
            </select>
          </label>

          <button
            type="button"
            disabled={busy || !file}
            onClick={handleConvert}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <FileText className="h-4 w-4" />
            {busy ? 'Rendering PDF...' : 'Convert Word to PDF'}
          </button>

          {result && (
            <button
              type="button"
              onClick={() =>
                triggerBlobDownload(result.blob, `${sanitizeFileName(file?.name || 'Document')}.pdf`)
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
                <img src={url} alt={`Page ${idx + 1}`} className="mx-auto max-h-64 rounded border border-slate-200 object-contain" />
                <div className="mt-1.5 text-center text-xs font-medium text-slate-600">Page {idx + 1}</div>
              </div>
            ))}
          </div>
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">Rendered PDF page previews will appear here.</p>
        )
      }
    />
  );
}