'use client';

import { useEffect, useMemo, useRef, useState } from 'react';
import { AlertTriangle, Download, FileText, Laptop, Server, X } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import {
  getConfiguredConverterApiUrl,
  wordToPdfEngine,
  type WordToPdfMode,
  type WordToPdfPageSize,
} from '@/lib/engines/office-tools';

export default function WordToPdfPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const abortRef = useRef<AbortController | null>(null);
  useEffect(() => () => abortRef.current?.abort(), []);

  const [configuredApiUrl, setConfiguredApiUrl] = useState<string | null>(null);
  const [mode, setMode] = useState<WordToPdfMode>('offline-draft');
  const [file, setFile] = useState<File | null>(null);
  const [pageSize, setPageSize] = useState<WordToPdfPageSize>('NATIVE');
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>([
    'Ready. Upload a .docx Word document and choose Offline Browser Draft or LibreOffice Server mode.',
  ]);
  const [result, setResult] = useState<{
    blob: Blob;
    info: string;
    thumbUrls: string[];
    engine: 'libreoffice-server' | 'browser-pdfmake-draft';
    warnings: string[];
  } | null>(null);

  useEffect(() => {
    const apiUrl = getConfiguredConverterApiUrl();
    setConfiguredApiUrl(apiUrl);
    if (apiUrl) {
      setMode('server-libreoffice');
    }
  }, []);

  const serverAvailable = Boolean(configuredApiUrl);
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

  const handleCancel = () => {
    abortRef.current?.abort();
  };

  const handleConvert = async () => {
    if (!file || busy) return;
    if (mode === 'server-libreoffice' && !serverAvailable) {
      setBanner({
        type: 'error',
        message:
          'Server / Local LibreOffice mode requires NEXT_PUBLIC_CONVERTER_API_URL. Switch to Offline Browser Draft to convert strictly in your browser.',
      });
      return;
    }

    const controller = new AbortController();
    abortRef.current = controller;
    setBusy(true);
    setBanner(null);
    clearResult();

    try {
      const out = await wordToPdfEngine(file, {
        pageSize,
        mode,
        apiUrl: configuredApiUrl ?? undefined,
        signal: controller.signal,
        onLog: log,
      });
      const thumbUrls = out.previewThumbs.map((b) => pool.create(b));
      const modeTag = out.engine === 'libreoffice-server' ? 'LibreOffice' : 'Offline Draft';
      const info = `${out.pageCount} page(s) \u00b7 ${pageSize} \u00b7 ${modeTag} \u00b7 ${formatBytes(out.blob.size)}`;
      setResult({
        blob: out.blob,
        info,
        thumbUrls,
        engine: out.engine,
        warnings: out.warnings,
      });
      setBanner({
        type: 'success',
        message:
          out.warnings.length > 0
            ? `Converted Word document to PDF (${info}) with ${out.warnings.length} draft fidelity notice(s).`
            : `Converted Word document to PDF (${info}).`,
      });
    } catch (err) {
      setBanner({
        type: 'error',
        message: err instanceof Error ? err.message : 'Word to PDF conversion failed.',
      });
    } finally {
      abortRef.current = null;
      setBusy(false);
    }
  };

  const privacyBadgeText =
    mode === 'server-libreoffice'
      ? 'LibreOffice Server \u00b7 Uploads to Configured Backend'
      : 'Offline Browser Draft \u00b7 Zero Upload';

  return (
    <ConverterShell
      title="Word to PDF"
      subtitle="Convert .docx files locally in Offline Browser Draft mode, or use a configured LibreOffice backend for high-fidelity layout."
      accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
      busy={busy}
      dropLabel={file ? `${file.name} (${formatBytes(file.size)})` : 'Drop a .docx Word file to convert'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      privacyBadgeText={privacyBadgeText}
      privacyBadgeTone={mode === 'server-libreoffice' ? 'server' : 'local'}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3.5 text-xs">
          <fieldset className="space-y-2">
            <legend className="font-medium text-slate-600 dark:text-zinc-400">Conversion Mode</legend>
            <div className="grid grid-cols-1 gap-2">
              <button
                type="button"
                disabled={busy}
                aria-pressed={mode === 'offline-draft'}
                onClick={() => setMode('offline-draft')}
                className={`flex items-start gap-2.5 rounded-xl border p-3 text-left transition-colors ${
                  mode === 'offline-draft'
                    ? 'border-indigo-500 bg-indigo-50/70 dark:border-indigo-400 dark:bg-indigo-950/50'
                    : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-zinc-800 dark:bg-zinc-950 dark:hover:bg-zinc-900'
                }`}
              >
                <Laptop className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" />
                <span className="min-w-0 space-y-0.5">
                  <span className="block font-semibold text-slate-900 dark:text-zinc-100">
                    Offline Browser Draft (DOCX)
                  </span>
                  <span className="block text-[11px] leading-relaxed text-slate-600 dark:text-zinc-400">
                    Runs 100% locally in your browser with zero uploads. Best for text, headings, standard tables, and inline images; complex equations, charts, and floating layouts may simplify.
                  </span>
                </span>
              </button>

              <button
                type="button"
                disabled={busy || !serverAvailable}
                aria-pressed={mode === 'server-libreoffice'}
                onClick={() => serverAvailable && setMode('server-libreoffice')}
                className={`flex items-start gap-2.5 rounded-xl border p-3 text-left transition-colors ${
                  !serverAvailable
                    ? 'cursor-not-allowed border-slate-200/70 bg-slate-50/70 opacity-65 dark:border-zinc-800/70 dark:bg-zinc-950/50'
                    : mode === 'server-libreoffice'
                    ? 'border-indigo-500 bg-indigo-50/70 dark:border-indigo-400 dark:bg-indigo-950/50'
                    : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-zinc-800 dark:bg-zinc-950 dark:hover:bg-zinc-900'
                }`}
              >
                <Server className="mt-0.5 h-4 w-4 shrink-0 text-indigo-600 dark:text-indigo-400" />
                <span className="min-w-0 space-y-0.5">
                  <span className="flex flex-wrap items-center gap-1.5 font-semibold text-slate-900 dark:text-zinc-100">
                    <span>Server / Local LibreOffice (High Fidelity)</span>
                    <span
                      className={`rounded-full px-1.5 py-0.5 font-mono text-[10px] font-medium ${
                        serverAvailable
                          ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-300'
                          : 'bg-slate-200 text-slate-600 dark:bg-zinc-800 dark:text-zinc-400'
                      }`}
                    >
                      {serverAvailable ? 'Configured' : 'Not configured'}
                    </span>
                  </span>
                  <span className="block text-[11px] leading-relaxed text-slate-600 dark:text-zinc-400">
                    {serverAvailable
                      ? `Uploads your .docx to ${configuredApiUrl} for full LibreOffice layout, equations, and fonts.`
                      : 'Unavailable on static hosting without NEXT_PUBLIC_CONVERTER_API_URL configured. Self-host converter-backend to enable.'}
                  </span>
                </span>
              </button>
            </div>
          </fieldset>

          <label className="block space-y-1">
            <span className="font-medium text-slate-600 dark:text-zinc-400">PDF Page Size</span>
            <select
              value={pageSize}
              disabled={busy}
              onChange={(e) => setPageSize(e.target.value as WordToPdfPageSize)}
              className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
            >
              <option value="NATIVE">Original Word Page Size</option>
              <option value="A4">A4 (210 x 297 mm)</option>
              <option value="LETTER">US Letter (8.5 x 11 in)</option>
            </select>
          </label>

          <div className="flex gap-2">
            <button
              type="button"
              disabled={busy || !file}
              onClick={handleConvert}
              className="flex flex-1 items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
            >
              <FileText className="h-4 w-4" />
              {busy
                ? mode === 'server-libreoffice'
                  ? 'Converting via LibreOffice...'
                  : 'Rendering Offline Draft...'
                : mode === 'server-libreoffice'
                ? 'Convert via LibreOffice'
                : 'Convert Offline Draft'}
            </button>

            {busy && mode === 'server-libreoffice' && (
              <button
                type="button"
                onClick={handleCancel}
                aria-label="Cancel server conversion"
                className="inline-flex items-center justify-center gap-1 rounded-xl border border-slate-300 bg-white px-3 py-2.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200"
              >
                <X className="h-4 w-4" />
                Cancel
              </button>
            )}
          </div>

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

          {result && result.warnings.length > 0 && (
            <div
              role="note"
              className="space-y-1.5 rounded-xl border border-amber-200 bg-amber-50/90 p-3 text-[11px] text-amber-900 dark:border-amber-900/60 dark:bg-amber-950/40 dark:text-amber-200"
            >
              <div className="flex items-center gap-1.5 font-semibold">
                <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                Offline Draft Fidelity Notes
              </div>
              <ul className="list-disc space-y-1 pl-4 leading-relaxed">
                {result.warnings.map((w, idx) => (
                  <li key={idx}>{w}</li>
                ))}
              </ul>
            </div>
          )}
        </div>
      }
      preview={
        result ? (
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            {result.thumbUrls.map((url, idx) => (
              <div key={idx} className="rounded-lg border border-slate-300 bg-white p-2 shadow-xs">
                <img
                  src={url}
                  alt={`Page ${idx + 1}`}
                  className="mx-auto max-h-64 rounded border border-slate-200 object-contain"
                />
                <div className="mt-1.5 text-center text-xs font-medium text-slate-600">
                  Page {idx + 1}
                </div>
              </div>
            ))}
          </div>
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">
            Rendered PDF page previews will appear here.
          </p>
        )
      }
    />
  );
}