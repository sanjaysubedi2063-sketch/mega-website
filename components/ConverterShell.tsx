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
  FileText,
  Trash2,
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
  hasInput?: boolean;
  hasOutput?: boolean;
  dropLabel: string;
  /** Shows the chosen file as a compact row in place of the large drop area. */
  selectedFile?: { name: string; detail: string; onRemove: () => void } | null;
  /** Main buttons, shown directly under the file so they are visible without scrolling. */
  primaryAction?: React.ReactNode;
  /** Name of step 2 in the progress list. */
  actionStepLabel?: string;
  /** Shown at the right of the preview heading. */
  previewAction?: React.ReactNode;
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

export function ConverterShell({
  title,
  subtitle,
  accept,
  multiple = false,
  busy = false,
  hasInput = false,
  hasOutput = false,
  dropLabel,
  selectedFile,
  primaryAction,
  actionStepLabel = 'Adjust',
  previewAction,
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

  const steps = [
    { id: 1, label: 'Upload' },
    { id: 2, label: actionStepLabel },
    { id: 3, label: 'Download' },
  ];
  const dropHandlers = {
    onDragOver: (e: React.DragEvent) => {
      e.preventDefault();
      if (!busy) setDragOver(true);
    },
    onDragLeave: () => setDragOver(false),
    onDrop: (e: React.DragEvent) => {
      e.preventDefault();
      setDragOver(false);
      emitFiles(e.dataTransfer.files);
    },
  };

  const latestLog = logs.length > 0 ? logs[logs.length - 1] : null;
  // Step 3 is strictly gated on verified completed output (never previewBadge alone)
  const activeStep = hasOutput ? 3 : hasInput || busy ? 2 : 1;

  return (
    <div className="space-y-5 sm:space-y-6">
      <header className="space-y-4">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
          <div className="min-w-0 space-y-1">
            <h1 className="text-2xl font-semibold tracking-tight text-slate-900 sm:text-3xl dark:text-zinc-50">
              {title}
            </h1>
            <p className="max-w-2xl text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
              {subtitle}
            </p>
          </div>
          <span
            className={`inline-flex max-w-full w-fit shrink-0 items-center gap-1.5 rounded-full border px-3 py-1 text-xs font-medium shadow-xs ${
              privacyBadgeTone === 'server'
                ? 'border-indigo-300/90 bg-indigo-50 text-indigo-800 dark:border-indigo-700/80 dark:bg-indigo-950/70 dark:text-indigo-200'
                : 'border-slate-200/90 bg-white text-slate-700 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200'
            }`}
          >
            {privacyBadgeTone === 'server' ? (
              <Server className="h-3.5 w-3.5 shrink-0 text-indigo-600 dark:text-indigo-400" aria-hidden="true" />
            ) : (
              <ShieldCheck className="h-3.5 w-3.5 shrink-0 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
            )}
            <span className="break-words">{privacyBadgeText}</span>
          </span>
        </div>

        <ol
          aria-label="Workflow progress"
          className="flex flex-wrap items-center gap-1.5 text-xs font-medium sm:gap-2"
        >
          {steps.map((step, index) => {
            const completed = activeStep > step.id;
            const current = activeStep === step.id;
            return (
              <li key={step.id} className="flex items-center gap-1.5 sm:gap-2">
                <span
                  aria-current={current ? 'step' : undefined}
                  className={`inline-flex items-center gap-1.5 rounded-full px-2.5 py-1 transition-colors ${
                    completed
                      ? 'bg-emerald-50 text-emerald-800 ring-1 ring-inset ring-emerald-300/80 dark:bg-emerald-950/60 dark:text-emerald-200 dark:ring-emerald-700/70'
                      : current
                      ? 'bg-indigo-50 text-indigo-800 ring-1 ring-inset ring-indigo-300/80 dark:bg-indigo-950/70 dark:text-indigo-200 dark:ring-indigo-700/70'
                      : 'bg-slate-100 text-slate-600 dark:bg-zinc-900 dark:text-zinc-300'
                  }`}
                >
                  <span
                    className={`flex h-4 w-4 items-center justify-center rounded-full font-mono text-[10px] ${
                      completed
                        ? 'bg-emerald-700 text-white dark:bg-emerald-500 dark:text-zinc-950'
                        : current
                        ? 'bg-indigo-600 text-white dark:bg-indigo-500 dark:text-white'
                        : 'bg-slate-200 text-slate-700 dark:bg-zinc-800 dark:text-zinc-300'
                    }`}
                  >
                    {completed ? <Check className="h-2.5 w-2.5" aria-hidden="true" /> : step.id}
                  </span>
                  {step.label}
                </span>
                {index < steps.length - 1 && (
                  <span
                    aria-hidden="true"
                    className="h-px w-3 bg-slate-300 sm:w-4 dark:bg-zinc-700"
                  />
                )}
              </li>
            );
          })}
        </ol>
      </header>

      {/* Assertive region strictly for errors; polite status region for info/success */}
      {statusBanner && statusBanner.type === 'error' && (
        <div
          role="alert"
          aria-live="assertive"
          aria-atomic="true"
          className="flex items-start gap-2.5 rounded-xl border border-rose-300 bg-rose-50 px-4 py-3 text-sm text-rose-900 dark:border-rose-800/80 dark:bg-rose-950/60 dark:text-rose-100"
        >
          <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
          <span className="min-w-0 break-words">{statusBanner.message}</span>
        </div>
      )}

      {statusBanner && statusBanner.type !== 'error' && (
        <div
          role="status"
          aria-live="polite"
          aria-atomic="true"
          className={`flex items-start gap-2.5 rounded-xl border px-4 py-3 text-sm ${
            statusBanner.type === 'success'
              ? 'border-emerald-300 bg-emerald-50 text-emerald-900 dark:border-emerald-800/80 dark:bg-emerald-950/60 dark:text-emerald-100'
              : 'border-indigo-300 bg-indigo-50 text-indigo-900 dark:border-indigo-800/80 dark:bg-indigo-950/60 dark:text-indigo-100'
          }`}
        >
          {statusBanner.type === 'success' ? (
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
          ) : (
            <Info className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
          )}
          <span className="min-w-0 break-words">{statusBanner.message}</span>
        </div>
      )}

      <div className="grid grid-cols-1 gap-5 sm:gap-6 lg:grid-cols-12">
        <section
          aria-label="Upload and options"
          className={`min-w-0 space-y-4 rounded-2xl border border-slate-200/90 bg-white p-4 shadow-xs sm:p-5 dark:border-zinc-800/90 dark:bg-zinc-900 lg:col-span-5 ${
            primaryAction ? 'lg:sticky lg:top-20 lg:self-start' : ''
          }`}
        >
          <input
            ref={inputRef}
            type="file"
            accept={accept}
            multiple={multiple}
            disabled={busy}
            tabIndex={-1}
            aria-hidden="true"
            onChange={(e) => emitFiles(e.target.files)}
            className="hidden"
          />
          {selectedFile ? (
            <div
              {...dropHandlers}
              className={`flex items-center gap-3 rounded-xl border px-3 py-2.5 transition-colors ${
                dragOver
                  ? 'border-indigo-500 bg-indigo-50/80 dark:border-indigo-400 dark:bg-indigo-950/45'
                  : 'border-slate-200 bg-slate-50/90 dark:border-zinc-800 dark:bg-zinc-950/70'
              }`}
            >
              <FileText className="h-6 w-6 shrink-0 text-indigo-600 dark:text-indigo-400" aria-hidden="true" />
              <div className="min-w-0 flex-1">
                <p className="truncate text-sm font-medium text-slate-900 dark:text-zinc-100" title={selectedFile.name}>
                  {selectedFile.name}
                </p>
                <p className="text-xs text-slate-600 dark:text-zinc-400">{selectedFile.detail}</p>
              </div>
              <button
                type="button"
                disabled={busy}
                onClick={() => inputRef.current?.click()}
                className="inline-flex min-h-10 shrink-0 items-center rounded-lg px-2.5 text-xs font-semibold text-indigo-700 hover:bg-indigo-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-40 dark:text-indigo-300 dark:hover:bg-indigo-950/60"
              >
                Change
              </button>
              <button
                type="button"
                disabled={busy}
                onClick={selectedFile.onRemove}
                aria-label={`Remove ${selectedFile.name}`}
                className="inline-flex h-10 w-10 shrink-0 items-center justify-center rounded-lg text-slate-600 hover:bg-rose-50 hover:text-rose-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-40 dark:text-zinc-400 dark:hover:bg-rose-950/60 dark:hover:text-rose-300"
              >
                <Trash2 className="h-4 w-4" aria-hidden="true" />
              </button>
            </div>
          ) : (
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
              {...dropHandlers}
              className={`group flex min-h-[120px] cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed px-3 py-6 text-center transition-all duration-150 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 focus-visible:ring-offset-white sm:px-4 sm:py-7 dark:focus-visible:ring-indigo-400 dark:focus-visible:ring-offset-zinc-900 ${
                busy
                  ? 'cursor-not-allowed border-slate-200 opacity-60 dark:border-zinc-800'
                  : dragOver
                  ? 'scale-[1.01] border-indigo-500 bg-indigo-50/80 ring-4 ring-indigo-500/10 dark:border-indigo-400 dark:bg-indigo-950/45'
                  : 'border-slate-300 bg-slate-50/70 hover:border-indigo-400 hover:bg-indigo-50/40 dark:border-zinc-700 dark:bg-zinc-950/50 dark:hover:border-indigo-500 dark:hover:bg-zinc-800/40'
              }`}
            >
              <div
                className={`mb-3 flex h-11 w-11 items-center justify-center rounded-xl ring-1 ring-inset transition-colors ${
                  dragOver
                    ? 'bg-indigo-600 text-white ring-indigo-600'
                    : 'bg-indigo-50 text-indigo-700 ring-indigo-200/80 group-hover:bg-indigo-100/80 dark:bg-indigo-950/70 dark:text-indigo-300 dark:ring-indigo-800/70'
                }`}
              >
                <UploadCloud className="h-5 w-5" aria-hidden="true" />
              </div>
              <p className="max-w-full break-words text-sm font-medium text-slate-900 dark:text-zinc-100">
                {dragOver ? 'Release to load file' : dropLabel}
              </p>
              <p className="mt-1 text-xs text-slate-600 dark:text-zinc-400">
                Drag &amp; drop here, or click to browse
              </p>
            </div>
          )}
          {primaryAction}
          {controls}
        </section>

        <section aria-label="Result preview" className="min-w-0 space-y-4 lg:col-span-7">
          <DocumentPreviewFrame title={previewTitle} badge={previewBadge} action={previewAction} busy={busy}>
            {preview}
          </DocumentPreviewFrame>

          {logs.length > 0 && (
            <details className="group rounded-xl border border-slate-200/90 bg-white dark:border-zinc-800/90 dark:bg-zinc-900">
              <summary className="flex min-h-10 cursor-pointer list-none items-center justify-between gap-3 rounded-xl px-4 py-2.5 text-xs text-slate-600 transition-colors hover:text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 [&::-webkit-details-marker]:hidden dark:text-zinc-300 dark:hover:text-zinc-100">
                <span className="flex min-w-0 items-center gap-2">
                  <span className="shrink-0 font-medium text-slate-800 dark:text-zinc-200">
                    Activity log
                  </span>
                  {latestLog && (
                    <span className="truncate font-mono text-[11px] text-slate-600 dark:text-zinc-400">
                      {latestLog}
                    </span>
                  )}
                </span>
                <ChevronDown
                  className="h-3.5 w-3.5 shrink-0 transition-transform duration-200 group-open:rotate-180"
                  aria-hidden="true"
                />
              </summary>
              <div className="max-h-36 space-y-1 overflow-y-auto border-t border-slate-200/80 px-4 py-3 font-mono text-[11px] leading-relaxed text-slate-700 dark:border-zinc-800 dark:text-zinc-300">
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