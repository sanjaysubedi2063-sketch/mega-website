'use client';

import { useEffect, useMemo, useRef, useState } from 'react';
import Link from 'next/link';
import {
  AlertCircle,
  AlertTriangle,
  Download,
  FileText,
  Laptop,
  Loader2,
  Server,
  Trash2,
  X,
} from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import {
  wordToPdfEngine,
  type WordToPdfMode,
  type WordToPdfPageSize,
} from '@/lib/engines/office-tools';
import {
  PREFS_CHANGE_EVENT,
  readPreferences,
  resolveEffectiveConverterApiUrl,
} from '@/lib/preferences';

interface WordResultState {
  blob: Blob;
  info: string;
  pageCount: number;
  pageSize: WordToPdfPageSize;
  thumbUrls: string[];
  engine: 'libreoffice-server' | 'browser-pdfmake-draft';
  warnings: string[];
}

function getPreviewAspectClass(pageSize: WordToPdfPageSize): string {
  if (pageSize === 'A4') return 'aspect-[210/297]';
  if (pageSize === 'LETTER') return 'aspect-[8.5/11]';
  return 'aspect-[3/4]';
}

export default function WordToPdfPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const abortRef = useRef<AbortController | null>(null);
  useEffect(() => () => abortRef.current?.abort(), []);

  const [configuredApiUrl, setConfiguredApiUrl] = useState<string | null>(null);
  const [apiUrlSource, setApiUrlSource] = useState<'override' | 'env' | 'none'>('none');
  // Privacy invariant: always default to strictly local 'offline-draft' (zero silent uploads)
  const [mode, setMode] = useState<WordToPdfMode>('offline-draft');
  const [file, setFile] = useState<File | null>(null);
  const [pageSize, setPageSize] = useState<WordToPdfPageSize>('NATIVE');
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>([
    'Ready. Offline Browser Draft mode is active by default (zero uploads).',
  ]);
  const [result, setResult] = useState<WordResultState | null>(null);
  const [failedThumbs, setFailedThumbs] = useState<Record<number, boolean>>({});

  // Hydrate persisted page size once on mount; keep backend availability synced without overriding mode
  useEffect(() => {
    const initialPrefs = readPreferences();
    setPageSize(initialPrefs.defaultWordPageSize);

    const syncBackendAvailability = () => {
      const resolved = resolveEffectiveConverterApiUrl();
      setConfiguredApiUrl(resolved.url);
      setApiUrlSource(resolved.source);
      if (!resolved.url) {
        setMode((current) => (current === 'server-libreoffice' ? 'offline-draft' : current));
      }
    };

    syncBackendAvailability();
    window.addEventListener(PREFS_CHANGE_EVENT, syncBackendAvailability);
    window.addEventListener('storage', syncBackendAvailability);
    return () => {
      window.removeEventListener(PREFS_CHANGE_EVENT, syncBackendAvailability);
      window.removeEventListener('storage', syncBackendAvailability);
    };
  }, []);

  const serverAvailable = Boolean(configuredApiUrl);
  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);

  const clearResult = () => {
    setFailedThumbs({});
    setResult((prev) => {
      if (prev) prev.thumbUrls.forEach((u) => pool.revoke(u));
      return null;
    });
  };

  const clearAll = () => {
    abortRef.current?.abort();
    clearResult();
    setFile(null);
    setBanner(null);
    log('Cleared loaded document and preview.');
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
          'Server / Local LibreOffice mode requires a configured backend URL (in Preferences or NEXT_PUBLIC_CONVERTER_API_URL). Switch to Offline Browser Draft to convert strictly in your browser.',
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
        pageCount: out.pageCount,
        pageSize,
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

  const aspectClass = result ? getPreviewAspectClass(result.pageSize) : 'aspect-[210/297]';

  return (
    <ConverterShell
      title="Word to PDF"
      subtitle="Convert .docx files locally in Offline Browser Draft mode by default, or opt into a configured LibreOffice backend for high-fidelity layout."
      accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
      busy={busy}
      hasInput={Boolean(file)}
      hasOutput={Boolean(result)}
      dropLabel={file ? `${file.name} (${formatBytes(file.size)})` : 'Drop a .docx Word file to convert'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      privacyBadgeText={privacyBadgeText}
      privacyBadgeTone={mode === 'server-libreoffice' ? 'server' : 'local'}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3.5 text-xs">
          {file && (
            <div className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-slate-50/90 px-3 py-2 dark:border-zinc-800 dark:bg-zinc-950/70">
              <div className="min-w-0">
                <p className="truncate font-medium text-slate-900 dark:text-zinc-100">{file.name}</p>
                <p className="text-[11px] text-slate-600 dark:text-zinc-400">{formatBytes(file.size)}</p>
              </div>
              <button
                type="button"
                disabled={busy}
                onClick={clearAll}
                className="inline-flex min-h-8 shrink-0 items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-rose-700 hover:bg-rose-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-40 dark:text-rose-300 dark:hover:bg-rose-950/60"
              >
                <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                Clear
              </button>
            </div>
          )}

          <fieldset className="space-y-2">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <legend className="font-semibold text-slate-700 dark:text-zinc-300">
                Conversion Mode
              </legend>
              {serverAvailable && (
                <span className="inline-flex items-center gap-1 rounded-full border border-emerald-300 bg-emerald-50 px-2 py-0.5 font-mono text-[10px] font-semibold text-emerald-800 dark:border-emerald-800 dark:bg-emerald-950/70 dark:text-emerald-200">
                  <Server className="h-3 w-3" aria-hidden="true" />
                  Backend available
                </span>
              )}
            </div>

            <div className="grid grid-cols-1 gap-2">
              <button
                type="button"
                disabled={busy}
                aria-pressed={mode === 'offline-draft'}
                onClick={() => setMode('offline-draft')}
                className={`flex min-h-11 items-start gap-2.5 rounded-xl border p-3 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 focus-visible:ring-offset-white dark:focus-visible:ring-indigo-400 dark:focus-visible:ring-offset-zinc-900 ${
                  mode === 'offline-draft'
                    ? 'border-indigo-600 bg-indigo-50/80 dark:border-indigo-400 dark:bg-indigo-950/60'
                    : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-zinc-800 dark:bg-zinc-950 dark:hover:bg-zinc-900'
                }`}
              >
                <Laptop className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
                <span className="min-w-0 space-y-0.5">
                  <span className="flex flex-wrap items-center gap-1.5 font-semibold text-slate-900 dark:text-zinc-100">
                    <span>Offline Browser Draft (DOCX)</span>
                    <span className="rounded-full bg-emerald-100 px-1.5 py-0.5 font-mono text-[10px] font-medium text-emerald-800 dark:bg-emerald-950 dark:text-emerald-200">
                      Default
                    </span>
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
                className={`flex min-h-11 items-start gap-2.5 rounded-xl border p-3 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 focus-visible:ring-offset-white dark:focus-visible:ring-indigo-400 dark:focus-visible:ring-offset-zinc-900 ${
                  !serverAvailable
                    ? 'cursor-not-allowed border-slate-200 bg-slate-50/80 opacity-70 dark:border-zinc-800 dark:bg-zinc-950/60'
                    : mode === 'server-libreoffice'
                    ? 'border-indigo-600 bg-indigo-50/80 dark:border-indigo-400 dark:bg-indigo-950/60'
                    : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-zinc-800 dark:bg-zinc-950 dark:hover:bg-zinc-900'
                }`}
              >
                <Server className="mt-0.5 h-4 w-4 shrink-0 text-indigo-600 dark:text-indigo-400" aria-hidden="true" />
                <span className="min-w-0 space-y-0.5">
                  <span className="flex flex-wrap items-center gap-1.5 font-semibold text-slate-900 dark:text-zinc-100">
                    <span>Server / Local LibreOffice (High Fidelity)</span>
                    <span
                      className={`rounded-full px-1.5 py-0.5 font-mono text-[10px] font-medium ${
                        serverAvailable
                          ? 'bg-emerald-100 text-emerald-800 dark:bg-emerald-950 dark:text-emerald-200'
                          : 'bg-slate-200 text-slate-700 dark:bg-zinc-800 dark:text-zinc-300'
                      }`}
                    >
                      {serverAvailable ? 'Backend available' : 'Not configured'}
                    </span>
                  </span>
                  <span className="block break-words text-[11px] leading-relaxed text-slate-600 dark:text-zinc-400">
                    {serverAvailable
                      ? `Opt-in upload to ${configuredApiUrl}${apiUrlSource === 'override' ? ' (from Preferences)' : ''} for full LibreOffice layout, equations, and fonts.`
                      : 'Unavailable until a backend URL is configured in Preferences or NEXT_PUBLIC_CONVERTER_API_URL.'}
                  </span>
                </span>
              </button>
            </div>

            {!serverAvailable && (
              <p className="text-[11px] text-slate-600 dark:text-zinc-400">
                Running your own LibreOffice backend? Configure and test it in{' '}
                <Link
                  href="/settings/"
                  className="font-medium text-indigo-700 underline hover:text-indigo-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:text-indigo-300"
                >
                  Preferences
                </Link>
                .
              </p>
            )}
          </fieldset>

          <label className="block space-y-1">
            <span className="font-medium text-slate-700 dark:text-zinc-300">PDF Page Size</span>
            <select
              value={pageSize}
              disabled={busy}
              onChange={(e) => setPageSize(e.target.value as WordToPdfPageSize)}
              className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
            >
              <option value="NATIVE">Original Word Page Size</option>
              <option value="A4">A4 (210 x 297 mm)</option>
              <option value="LETTER">US Letter (8.5 x 11 in)</option>
            </select>
          </label>

          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              disabled={busy || !file}
              onClick={handleConvert}
              className="flex min-h-11 flex-1 items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-indigo-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 disabled:opacity-45 dark:focus-visible:ring-offset-zinc-900"
            >
              {busy ? (
                <Loader2 className="h-4 w-4 animate-spin" aria-hidden="true" />
              ) : (
                <FileText className="h-4 w-4" aria-hidden="true" />
              )}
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
                className="inline-flex min-h-11 items-center justify-center gap-1 rounded-xl border border-slate-300 bg-white px-3 py-2.5 text-xs font-semibold text-slate-700 hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200"
              >
                <X className="h-4 w-4" aria-hidden="true" />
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
              className="flex min-h-11 w-full items-center justify-center gap-2 rounded-xl bg-emerald-700 px-4 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-emerald-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 dark:focus-visible:ring-offset-zinc-900"
            >
              <Download className="h-4 w-4" aria-hidden="true" />
              Download PDF ({formatBytes(result.blob.size)})
            </button>
          )}
        </div>
      }
      preview={
        busy ? (
          <div
            role="status"
            aria-live="polite"
            className="flex min-h-[260px] flex-col items-center justify-center gap-3 px-4 py-12 text-center"
          >
            <Loader2 className="h-7 w-7 animate-spin text-indigo-600" aria-hidden="true" />
            <div className="space-y-1">
              <p className="text-sm font-semibold text-slate-900">
                {mode === 'server-libreoffice'
                  ? 'Converting via LibreOffice backend...'
                  : 'Compiling PDF draft locally in your browser...'}
              </p>
              <p className="text-xs text-slate-600">
                {mode === 'server-libreoffice'
                  ? 'Generating page previews as soon as the PDF returns.'
                  : 'Zero data is leaving your device.'}
              </p>
            </div>
          </div>
        ) : result ? (
          <div className="space-y-4">
            {result.warnings.length > 0 && (
              <div
                role="status"
                className="rounded-xl border border-amber-300 bg-amber-50 p-3 text-xs text-amber-950"
              >
                <div className="flex items-center gap-1.5 font-semibold">
                  <AlertTriangle className="h-4 w-4 shrink-0 text-amber-700" aria-hidden="true" />
                  Offline Browser Draft Fidelity Notices
                </div>
                <ul className="mt-1.5 list-disc space-y-1 pl-5">
                  {result.warnings.map((w, idx) => (
                    <li key={idx}>{w}</li>
                  ))}
                </ul>
              </div>
            )}

            {result.thumbUrls.length > 0 ? (
              <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                {result.thumbUrls.map((url, idx) => (
                  <figure
                    key={url}
                    className="overflow-hidden rounded-xl border border-slate-300 bg-white shadow-xs"
                  >
                    <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-3 py-1.5 text-[11px] font-medium text-slate-700">
                      <span>
                        Page {idx + 1} of {result.pageCount}
                      </span>
                      <span className="font-mono text-[10px] text-slate-600">{result.pageSize}</span>
                    </div>
                    <div
                      className={`flex w-full items-center justify-center bg-white p-2 ${aspectClass}`}
                    >
                      {failedThumbs[idx] ? (
                        <div className="flex flex-col items-center gap-2 px-3 text-center text-xs text-slate-600">
                          <AlertCircle className="h-5 w-5 text-amber-700" aria-hidden="true" />
                          <span>
                            Preview thumbnail unavailable for page {idx + 1}. Your generated PDF is still ready to download.
                          </span>
                        </div>
                      ) : (
                        <img
                          src={url}
                          alt={`Rendered PDF page ${idx + 1} of ${result.pageCount}`}
                          onError={() =>
                            setFailedThumbs((prev) => ({
                              ...prev,
                              [idx]: true,
                            }))
                          }
                          className="h-full w-full object-contain"
                        />
                      )}
                    </div>
                  </figure>
                ))}
              </div>
            ) : (
              <div className="flex min-h-[220px] flex-col items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white p-6 text-center">
                <FileText className="h-6 w-6 text-indigo-600" aria-hidden="true" />
                <p className="text-sm font-semibold text-slate-900">
                  PDF generated ({result.pageCount} page(s))
                </p>
                <p className="max-w-sm text-xs text-slate-600">
                  Page thumbnails could not be rendered in this browser session, but your PDF file is ready to download.
                </p>
              </div>
            )}
          </div>
        ) : banner?.type === 'error' ? (
          <div className="flex min-h-[240px] flex-col items-center justify-center gap-2 rounded-xl border border-rose-200 bg-white p-6 text-center">
            <AlertCircle className="h-6 w-6 text-rose-700" aria-hidden="true" />
            <p className="text-sm font-semibold text-slate-900">Unable to render preview</p>
            <p className="max-w-md break-words text-xs text-slate-600">{banner.message}</p>
          </div>
        ) : (
          <div className="flex min-h-[240px] flex-col items-center justify-center gap-2 px-4 py-12 text-center">
            <FileText className="h-6 w-6 text-slate-500" aria-hidden="true" />
            <p className="text-sm font-medium text-slate-700">
              Rendered PDF page previews will appear here.
            </p>
            <p className="max-w-sm text-xs text-slate-600">
              Upload a .docx file and click Convert Offline Draft to inspect each page before downloading.
            </p>
          </div>
        )
      }
    />
  );
}