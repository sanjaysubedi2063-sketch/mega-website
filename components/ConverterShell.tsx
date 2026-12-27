'use client';

import React, { useEffect, useRef, useState } from 'react';
import { usePathname } from 'next/navigation';
import {
  AlertCircle,
  Check,
  CheckCircle2,
  ChevronDown,
  Info,
  Server,
  ShieldCheck,
  UploadCloud,
} from 'lucide-react';
import { DocumentPreviewFrame } from './DocumentPreviewFrame';
import { useQuickDrop } from './QuickDropContext';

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
  privacyBadgeText?: string;
  privacyBadgeTone?: 'local' | 'server';
  controls: React.ReactNode;
  preview: React.ReactNode;
  onFilesSelected: (files: File[]) => void;
}

const STEPS = [
  { id: 1, label: 'Upload' },
  { id: 2, label: 'Adjust' },
  { id: 3, label: 'Download' },
] as const;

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
  privacyBadgeText = '100% Local in Browser',
  privacyBadgeTone = 'local',
  controls,
  preview,
  onFilesSelected,
}: ConverterShellProps) {
  const pathname = usePathname() || '/';
  const { consumeStagedFiles } = useQuickDrop();
  const inputRef = useRef<HTMLInputElement | null>(null);
  const onFilesSelectedRef = useRef(onFilesSelected);
  onFilesSelectedRef.current = onFilesSelected;

  const [dragOver, setDragOver] = useState(false);

  // Consume any files dropped into the homepage Quick-Drop bar (StrictMode-safe)
  useEffect(() => {
    const timer = window.setTimeout(() => {
      const staged = consumeStagedFiles(pathname);
      if (staged && staged.length > 0) {
        onFilesSelectedRef.current(staged);
      }
    }, 0);
    return () => window.clearTimeout(timer);
  }, [pathname, consumeStagedFiles]);

  const emitFiles = (list: FileList | null) => {
    if (!list || list.length === 0 || busy) return;
    onFilesSelected(Array.from(list));
    if (inputRef.current) inputRef.current.value = '';
  };

  const latestLog = logs.length > 0 ? logs[logs.length - 1] : null;
  const activeStep =
    Boolean(previewBadge) || statusBanner?.type === 'success'
      ? 3
      : busy || logs.length > 1
      ? 2
      : 1;

  return (
    <div className="space-y-6">
      <header className="space-y-4">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
          <div className="space-y-1">
            <h1 className="text-2xl font-semibold tracking-tight text-slate-900 sm:text-3xl dark:text-zinc-50">
              {title}
            </h1>
            <p className="max-w-2xl text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
              {subtitle}
            </p>
          </div>
          <span
            className={`inline-flex w-fit shrink-0 items-center gap-1.5 rounded-full border px-3 py-1 text-xs font-medium shadow-xs ${
              privacyBadgeTone === 'server'
                ? 'border-indigo-200/90 bg-indigo-50/80 text-indigo-700 dark:border-indigo-800/70 dark:bg-indigo-950/60 dark:text-indigo-300'
                : 'border-slate-200/90 bg-white text-slate-600 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-400'
            }`}
          >
            {privacyBadgeTone === 'server' ? (
              <Server className="h-3.5 w-3.5 text-indigo-600 dark:text-indigo-400" />
            ) : (
              <ShieldCheck className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
            )}
            {privacyBadgeText}
          </span>
        </div>

        <ol
          aria-label="Workflow progress"
          className="flex flex-wrap items-center gap-2 text-xs font-medium"
        >
          {STEPS.map((step, index) => {
            const completed = activeStep > step.id;
            const current = activeStep === step.id;
            return (
              <li key={step.id} className="flex items-center gap-2">
                <span
                  aria-current={current ? 'step' : undefined}
                  className={`inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 transition-colors ${
                    completed
                      ? 'bg-emerald-50 text-emerald-700 ring-1 ring-inset ring-emerald-200/80 dark:bg-emerald-950/50 dark:text-emerald-300 dark:ring-emerald-800/60'
                      : current
                      ? 'bg-indigo-50 text-indigo-700 ring-1 ring-inset ring-indigo-200/80 dark:bg-indigo-950/60 dark:text-indigo-300 dark:ring-indigo-800/60'
                      : 'bg-slate-100/90 text-slate-500 dark:bg-zinc-900 dark:text-zinc-500'
                  }`}
                >
                  <span
                    className={`flex h-4 w-4 items-center justify-center rounded-full font-mono text-[10px] ${
                      completed
                        ? 'bg-emerald-600 text-white dark:bg-emerald-500 dark:text-zinc-950'
                        : current
                        ? 'bg-indigo-600 text-white dark:bg-indigo-500 dark:text-white'
                        : 'bg-slate-200 text-slate-600 dark:bg-zinc-800 dark:text-zinc-400'
                    }`}
                  >
                    {completed ? <Check className="h-2.5 w-2.5" /> : step.id}
                  </span>
                  {step.label}
                </span>
                {index < STEPS.length - 1 && (
                  <span
                    aria-hidden="true"
                    className="h-px w-4 bg-slate-200 dark:bg-zinc-800"
                  />
                )}
              </li>
            );
          })}
        </ol>
      </header>

      {statusBanner && (
        <div
          role="alert"
          aria-live="polite"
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
        <section
          aria-label="Upload and options"
          className="space-y-4 rounded-2xl border border-slate-200/90 bg-white p-5 shadow-xs dark:border-zinc-800/90 dark:bg-zinc-900 lg:col-span-5"
        >
          <div
            role="button"
            tabIndex={busy ? -1 : 0}
            aria-disabled={busy}
            aria-label={dropLabel}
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
            className={`group flex cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed px-4 py-7 text-center transition-all duration-150 ${
              busy
                ? 'cursor-not-allowed border-slate-200 opacity-60 dark:border-zinc-800'
                : dragOver
                ? 'scale-[1.01] border-indigo-500 bg-indigo-50/80 ring-4 ring-indigo-500/10 dark:border-indigo-400 dark:bg-indigo-950/45'
                : 'border-slate-200 bg-slate-50/60 hover:border-indigo-400 hover:bg-indigo-50/30 dark:border-zinc-700/80 dark:bg-zinc-950/40 dark:hover:border-indigo-500 dark:hover:bg-zinc-800/40'
            }`}
          >
            <div
              className={`mb-3 flex h-11 w-11 items-center justify-center rounded-xl ring-1 ring-inset transition-colors ${
                dragOver
                  ? 'bg-indigo-600 text-white ring-indigo-600'
                  : 'bg-indigo-50 text-indigo-600 ring-indigo-200/70 group-hover:bg-indigo-100/80 dark:bg-indigo-950/60 dark:text-indigo-400 dark:ring-indigo-800/60'
              }`}
            >
              <UploadCloud className="h-5 w-5" />
            </div>
            <p className="text-sm font-medium text-slate-800 dark:text-zinc-200">
              {dragOver ? 'Release to load file' : dropLabel}
            </p>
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

        <section aria-label="Result preview" className="space-y-4 lg:col-span-7">
          <DocumentPreviewFrame title={previewTitle} badge={previewBadge}>
            {preview}
          </DocumentPreviewFrame>

          {logs.length > 0 && (
            <details className="group rounded-xl border border-slate-200/90 bg-white dark:border-zinc-800/90 dark:bg-zinc-900">
              <summary className="flex cursor-pointer list-none items-center justify-between gap-3 rounded-xl px-4 py-2.5 text-xs text-slate-500 transition-colors hover:text-slate-800 [&::-webkit-details-marker]:hidden dark:text-zinc-400 dark:hover:text-zinc-200">
                <span className="flex min-w-0 items-center gap-2">
                  <span className="shrink-0 font-medium text-slate-700 dark:text-zinc-300">
                    Activity log
                  </span>
                  {latestLog && (
                    <span className="truncate font-mono text-[11px] opacity-80">{latestLog}</span>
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