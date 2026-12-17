'use client';

import React, { useRef, useState } from 'react';
import { UploadCloud, AlertCircle, CheckCircle2, Info, ShieldCheck, ChevronDown } from 'lucide-react';
import { DocumentPreviewFrame } from './DocumentPreviewFrame';

export interface StatusBanner {
  type: 'error' | 'success' | 'info';
  message: string;
}

interface ConverterShellProps {
  title: string;
  subtitle: string;
  accept: string;
  multiple?: boolean;
  busy?: boolean;
  dropLabel: string;
  statusBanner?: StatusBanner | null;
  logs: string[];
  previewTitle?: string;
  previewBadge?: string;
  controls: React.ReactNode;
  preview: React.ReactNode;
  onFilesSelected: (files: File[]) => void;
}

export function ConverterShell({
  title,
  subtitle,
  accept,
  multiple = false,
  busy = false,
  dropLabel,
  statusBanner,
  logs,
  previewTitle,
  previewBadge,
  controls,
  preview,
  onFilesSelected,
}: ConverterShellProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [dragOver, setDragOver] = useState(false);

  const emitFiles = (list: FileList | null) => {
    if (!list || list.length === 0 || busy) return;
    onFilesSelected(Array.from(list));
    if (inputRef.current) inputRef.current.value = '';
  };

  const latestLog = logs.length > 0 ? logs[logs.length - 1] : null;

  return (
    <div className="space-y-6">
      <header className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
        <div className="space-y-1">
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 sm:text-3xl dark:text-zinc-50">
            {title}
          </h1>
          <p className="max-w-2xl text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
            {subtitle}
          </p>
        </div>
        <span className="inline-flex w-fit shrink-0 items-center gap-1.5 rounded-full border border-slate-200/90 bg-white px-3 py-1 text-xs font-medium text-slate-600 shadow-xs dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-400">
          <ShieldCheck className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
          Private by design
        </span>
      </header>

      {statusBanner && (
        <div
          role="alert"
          className={`flex items-start gap-2.5 rounded-xl border px-4 py-3 text-sm ${
            statusBanner.type === 'error'
              ? 'border-rose-200 bg-rose-50 text-rose-800 dark:border-rose-900/60 dark:bg-rose-950/50 dark:text-rose-200'
              : statusBanner.type === 'success'
              ? 'border-emerald-200 bg-emerald-50 text-emerald-800 dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-200'
              : 'border-indigo-200 bg-indigo-50 text-indigo-800 dark:border-indigo-900/60 dark:bg-indigo-950/50 dark:text-indigo-200'
          }`}
        >
          {statusBanner.type === 'error' ? (
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
          ) : statusBanner.type === 'success' ? (
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0" />
          ) : (
            <Info className="mt-0.5 h-4 w-4 shrink-0" />
          )}
          <span>{statusBanner.message}</span>
        </div>
      )}

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        <section className="space-y-4 rounded-2xl border border-slate-200/90 bg-white p-5 shadow-xs dark:border-zinc-800/90 dark:bg-zinc-900 lg:col-span-5">
          <div
            role="button"
            tabIndex={0}
            aria-disabled={busy}
            onClick={() => !busy && inputRef.current?.click()}
            onKeyDown={(e) => {
              if (!busy && (e.key === 'Enter' || e.key === ' ')) {
                e.preventDefault();
                inputRef.current?.click();
              }
            }}
            onDragOver={(e) => {
              e.preventDefault();
              if (!busy) setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOver(false);
              emitFiles(e.dataTransfer.files);
            }}
            className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed px-4 py-8 text-center transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 ${
              busy
                ? 'cursor-not-allowed border-slate-200 opacity-60 dark:border-zinc-800'
                : dragOver
                ? 'border-indigo-500 bg-indigo-50/70 dark:border-indigo-400 dark:bg-indigo-950/40'
                : 'border-slate-200 bg-slate-50/50 hover:border-indigo-400 hover:bg-indigo-50/30 dark:border-zinc-700/80 dark:bg-zinc-950/40 dark:hover:border-indigo-500 dark:hover:bg-zinc-800/40'
            }`}
          >
            <div className="mb-3 flex h-11 w-11 items-center justify-center rounded-xl bg-indigo-50 text-indigo-600 ring-1 ring-inset ring-indigo-200/70 dark:bg-indigo-950/60 dark:text-indigo-400 dark:ring-indigo-800/60">
              <UploadCloud className="h-5 w-5" />
            </div>
            <p className="text-sm font-medium text-slate-800 dark:text-zinc-200">{dropLabel}</p>
            <p className="mt-1 text-xs text-slate-500 dark:text-zinc-400">
              Drag &amp; drop here, or click to browse
            </p>
            <input
              ref={inputRef}
              type="file"
              accept={accept}
              multiple={multiple}
              disabled={busy}
              onChange={(e) => emitFiles(e.target.files)}
              className="hidden"
            />
          </div>
          {controls}
        </section>

        <section className="space-y-4 lg:col-span-7">
          <DocumentPreviewFrame title={previewTitle} badge={previewBadge}>
            {preview}
          </DocumentPreviewFrame>

          {logs.length > 0 && (
            <details className="group rounded-xl border border-slate-200/90 bg-white dark:border-zinc-800/90 dark:bg-zinc-900">
              <summary className="flex cursor-pointer list-none items-center justify-between gap-3 px-4 py-2.5 text-xs text-slate-500 transition-colors hover:text-slate-800 [&::-webkit-details-marker]:hidden dark:text-zinc-400 dark:hover:text-zinc-200">
                <span className="flex min-w-0 items-center gap-2">
                  <span className="shrink-0 font-medium text-slate-700 dark:text-zinc-300">
                    Activity log
                  </span>
                  {latestLog && (
                    <span className="truncate font-mono text-[11px] opacity-75">{latestLog}</span>
                  )}
                </span>
                <ChevronDown className="h-3.5 w-3.5 shrink-0 transition-transform duration-200 group-open:rotate-180" />
              </summary>
              <div className="max-h-36 space-y-1 overflow-y-auto border-t border-slate-100 px-4 py-3 font-mono text-[11px] leading-relaxed text-slate-600 dark:border-zinc-800/80 dark:text-zinc-400">
                {logs.map((line, idx) => (
                  <div key={idx} className="break-words">
                    {line}
                  </div>
                ))}
              </div>
            </details>
          )}
        </section>
      </div>
    </div>
  );
}