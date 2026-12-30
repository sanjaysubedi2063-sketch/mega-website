'use client';

import { useEffect, useMemo, useRef, useState } from 'react';
import Link from 'next/link';
import {
  AlertCircle,
  AlertTriangle,
  ChevronDown,
  Download,
  FileText,
  Info,
  Laptop,
  Loader2,
  Server,
  RotateCcw,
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
import { getPreviewCapNotice } from '@/lib/engines/docx-draft-utils';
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

const PAGE_SIZE_NAMES: Record<WordToPdfPageSize, string> = {
  NATIVE: 'Original size',
  A4: 'A4',
  LETTER: 'US Letter',
};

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

  const chooseMode = (next: WordToPdfMode) => {
    if (next === mode || (next === 'server-libreoffice' && !serverAvailable)) return;
    clearResult();
    setBanner(null);
    setMode(next);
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
      const info = `${out.pageCount} ${out.pageCount === 1 ? 'page' : 'pages'} \u00b7 ${PAGE_SIZE_NAMES[pageSize]} \u00b7 ${formatBytes(out.blob.size)}`;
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
            ? 'Your PDF is ready. Some parts may look different from Word; see the notes in the preview.'
            : 'Your PDF is ready.',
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
  const previewCapNotice = result
    ? getPreviewCapNotice(result.thumbUrls.length, result.pageCount)
    : null;

  const download = () => {
    if (result) triggerBlobDownload(result.blob, `${sanitizeFileName(file?.name || 'Document')}.pdf`);
  };

  const modeButtonClass = (selected: boolean, enabled = true) =>
    `flex min-h-11 w-full items-start gap-2.5 rounded-xl border p-3 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 ${
      !enabled
        ? 'cursor-not-allowed border-slate-200 bg-slate-50/80 opacity-70 dark:border-zinc-800 dark:bg-zinc-950/60'
        : selected
        ? 'border-indigo-600 bg-indigo-50/80 dark:border-indigo-400 dark:bg-indigo-950/60'
        : 'border-slate-200 bg-white hover:bg-slate-50 dark:border-zinc-800 dark:bg-zinc-950 dark:hover:bg-zinc-900'
    }`;

  return (
    <ConverterShell
      title="Word to PDF"
      subtitle="Turn a .docx file into a PDF right in your browser. Your file is not uploaded unless you choose server conversion."
      accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
      busy={busy}
      hasInput={Boolean(file)}
      hasOutput={Boolean(result)}
      dropLabel="Choose a Word file (.docx)"
      actionStepLabel="Convert"
      selectedFile={file ? { name: file.name, detail: formatBytes(file.size), onRemove: clearAll } : null}
      statusBanner={banner}
      logs={logs}
      previewTitle="PDF preview"
      previewBadge={result?.info}
      privacyBadgeText={privacyBadgeText}
      privacyBadgeTone={mode === 'server-libreoffice' ? 'server' : 'local'}
      onFilesSelected={handleFiles}
      primaryAction={
        result ? (
          <div className="space-y-2">
            <button
              type="button"
              onClick={download}
              className="flex min-h-12 w-full items-center justify-center gap-2 rounded-xl bg-emerald-700 px-4 py-3 text-base font-semibold text-white shadow-xs transition-colors hover:bg-emerald-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 dark:focus-visible:ring-offset-zinc-900"
            >
              <Download className="h-5 w-5" aria-hidden="true" />
              Download PDF ({formatBytes(result.blob.size)})
            </button>
            <button
              type="button"
              onClick={clearAll}
              className="flex min-h-10 w-full items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:bg-zinc-800"
            >
              <RotateCcw className="h-4 w-4" aria-hidden="true" />
              Convert another file
            </button>
          </div>
        ) : (
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              disabled={busy || !file}
              onClick={handleConvert}
              className="flex min-h-12 flex-1 items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-3 text-base font-semibold text-white shadow-xs transition-colors hover:bg-indigo-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-45 dark:focus-visible:ring-offset-zinc-900"
            >
              {busy ? (
                <Loader2 className="h-5 w-5 animate-spin" aria-hidden="true" />
              ) : (
                <FileText className="h-5 w-5" aria-hidden="true" />
              )}
              {busy ? 'Converting...' : 'Convert to PDF'}
            </button>
            {busy && mode === 'server-libreoffice' && (
              <button
                type="button"
                onClick={handleCancel}
                aria-label="Cancel server conversion"
                className="inline-flex min-h-12 items-center justify-center gap-1 rounded-xl border border-slate-300 bg-white px-3 py-2.5 text-sm font-semibold text-slate-700 hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200"
              >
                <X className="h-4 w-4" aria-hidden="true" />
                Cancel
              </button>
            )}
          </div>
        )
      }
      previewAction={
        result && (
          <button
            type="button"
            onClick={download}
            className="inline-flex min-h-9 items-center gap-1.5 rounded-lg bg-emerald-700 px-3 text-xs font-semibold text-white hover:bg-emerald-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            Download
          </button>
        )
      }
      controls={
        <div className="space-y-3 text-xs">
          <label className="block space-y-1">
            <span className="font-medium text-slate-700 dark:text-zinc-300">Page size</span>
            <select
              value={pageSize}
              disabled={busy}
              onChange={(e) => {
                // The finished PDF no longer matches the settings, so offer Convert again
                clearResult();
                setBanner(null);
                setPageSize(e.target.value as WordToPdfPageSize);
              }}
              className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
            >
              <option value="NATIVE">Same as the Word file</option>
              <option value="A4">A4 (210 x 297 mm)</option>
              <option value="LETTER">US Letter (8.5 x 11 in)</option>
            </select>
          </label>

          <details className="group rounded-xl border border-slate-200 dark:border-zinc-800">
            <summary className="flex min-h-10 cursor-pointer list-none items-center justify-between gap-2 rounded-xl px-3 py-2 text-slate-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 [&::-webkit-details-marker]:hidden dark:text-zinc-300">
              <span>
                <span className="font-medium">Advanced:</span>{' '}
                {mode === 'server-libreoffice' ? 'converting on your server' : 'converting in this browser'}
              </span>
              <ChevronDown className="h-3.5 w-3.5 shrink-0 transition-transform group-open:rotate-180" aria-hidden="true" />
            </summary>
            <fieldset className="space-y-2 border-t border-slate-200 p-3 dark:border-zinc-800">
              <legend className="sr-only">Where to convert</legend>
              <button
                type="button"
                disabled={busy}
                aria-pressed={mode === 'offline-draft'}
                onClick={() => chooseMode('offline-draft')}
                className={modeButtonClass(mode === 'offline-draft')}
              >
                <Laptop className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
                <span className="min-w-0 space-y-0.5">
                  <span className="block font-semibold text-slate-900 dark:text-zinc-100">In this browser (default)</span>
                  <span className="block text-[11px] leading-relaxed text-slate-600 dark:text-zinc-400">
                    Nothing is uploaded. Charts and complex layouts may be simplified.
                  </span>
                </span>
              </button>
              <button
                type="button"
                disabled={busy || !serverAvailable}
                aria-pressed={mode === 'server-libreoffice'}
                onClick={() => chooseMode('server-libreoffice')}
                className={modeButtonClass(mode === 'server-libreoffice', serverAvailable)}
              >
                <Server className="mt-0.5 h-4 w-4 shrink-0 text-indigo-600 dark:text-indigo-400" aria-hidden="true" />
                <span className="min-w-0 space-y-0.5">
                  <span className="block font-semibold text-slate-900 dark:text-zinc-100">On a LibreOffice server</span>
                  <span className="block break-words text-[11px] leading-relaxed text-slate-600 dark:text-zinc-400">
                    {serverAvailable
                      ? `Uploads the file to ${configuredApiUrl}${apiUrlSource === 'override' ? ' (from Preferences)' : ''}.`
                      : 'Not set up. For people who run their own server.'}
                  </span>
                </span>
              </button>
              {!serverAvailable && (
                <p className="text-[11px] text-slate-600 dark:text-zinc-400">
                  Add a server address in{' '}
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
          </details>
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
                  What may look different from Word
                </div>
                <ul className="mt-1.5 list-disc space-y-1 pl-5">
                  {result.warnings.map((w, idx) => (
                    <li key={idx}>{w}</li>
                  ))}
                </ul>
              </div>
            )}

            {previewCapNotice && (
              <div
                role="status"
                className="flex items-start gap-2 rounded-xl border border-indigo-200 bg-indigo-50 px-3 py-2.5 text-xs text-indigo-950"
              >
                <Info className="mt-0.5 h-4 w-4 shrink-0 text-indigo-700" aria-hidden="true" />
                <span>{previewCapNotice}</span>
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
                      <span className="font-mono text-[10px] text-slate-600">{PAGE_SIZE_NAMES[result.pageSize]}</span>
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
              Your PDF pages will appear here
            </p>
            <p className="max-w-sm text-xs text-slate-600">
              Choose a .docx file, then click Convert to PDF. You can check the pages here before downloading.
            </p>
          </div>
        )
      }
    />
  );
}