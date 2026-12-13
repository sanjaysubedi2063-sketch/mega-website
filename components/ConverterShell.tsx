'use client';

import React, { useRef, useState } from 'react';
import { UploadCloud, AlertCircle, CheckCircle2, Terminal, ShieldCheck } from 'lucide-react';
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

  return (
    <div className="space-y-6">
      <header className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900 dark:text-zinc-100">{title}</h1>
          <p className="text-sm text-slate-600 dark:text-zinc-400">{subtitle}</p>
        </div>
        <span className="inline-flex w-fit items-center gap-1.5 rounded-full border border-emerald-200 bg-emerald-50 px-3 py-1 text-xs font-medium text-emerald-700 dark:border-emerald-900/60 dark:bg-emerald-950/50 dark:text-emerald-300">
          <ShieldCheck className="h-3.5 w-3.5" />
          Client-Side Safe Execution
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
          {statusBanner.type === 'error' ? <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" /> : <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0" />}
          <span>{statusBanner.message}</span>
        </div>
      )}

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        <section className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 shadow-xs dark:border-zinc-800 dark:bg-zinc-900 lg:col-span-5">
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
            onDragOver={(e) => { e.preventDefault(); if (!busy) setDragOver(true); }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => { e.preventDefault(); setDragOver(false); emitFiles(e.dataTransfer.files); }}
            className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed px-4 py-8 text-center transition-colors ${
              busy
                ? 'cursor-not-allowed border-slate-200 opacity-60 dark:border-zinc-800'
                : dragOver
                ? 'border-indigo-500 bg-indigo-50/70 dark:border-indigo-400 dark:bg-indigo-950/40'
                : 'border-slate-300 hover:border-indigo-400 hover:bg-slate-50 dark:border-zinc-700 dark:hover:border-indigo-500 dark:hover:bg-zinc-800/40'
            }`}
          >
            <UploadCloud className="mb-2 h-8 w-8 text-indigo-600 dark:text-indigo-400" />
            <p className="text-sm font-medium text-slate-800 dark:text-zinc-200">{dropLabel}</p>
            <p className="mt-1 text-xs text-slate-500 dark:text-zinc-400">Drag &amp; drop or press Enter / Click to browse</p>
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
          <div className="rounded-xl border border-slate-200 bg-slate-900 p-3.5 text-xs text-slate-200 dark:border-zinc-800">
            <div className="mb-1.5 flex items-center gap-1.5 font-semibold text-slate-400">
              <Terminal className="h-3.5 w-3.5 text-emerald-400" />
              Diagnostic Log
            </div>
            <div className="max-h-28 space-y-1 overflow-y-auto font-mono text-[11px] leading-relaxed">
              {logs.map((line, idx) => (
                <div key={idx} className="text-slate-300">
                  <span className="text-emerald-400">&gt; </span>
                  {line}
                </div>
              ))}
            </div>
          </div>
          <DocumentPreviewFrame title={previewTitle} badge={previewBadge}>
            {preview}
          </DocumentPreviewFrame>
        </section>
      </div>
    </div>
  );
}
