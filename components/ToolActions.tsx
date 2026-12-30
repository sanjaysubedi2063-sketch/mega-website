'use client';

import type { ReactNode } from 'react';
import { Download, Loader2, RotateCcw } from 'lucide-react';

const FOCUS = 'focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500';
const LARGE = `flex min-h-12 w-full items-center justify-center gap-2 rounded-xl px-4 py-3 text-base font-semibold text-white shadow-xs transition-colors ${FOCUS} focus-visible:ring-offset-2 dark:focus-visible:ring-offset-zinc-900`;

interface ToolActionsProps {
  /** Set once there is something to download. */
  downloadLabel?: string | null;
  runLabel: string;
  busyLabel: string;
  againLabel: string;
  icon: ReactNode;
  busy: boolean;
  disabled: boolean;
  onRun: () => void;
  onDownload: () => void;
  onAgain: () => void;
}

/** The main button of a tool: first the action, then the download. */
export function ToolActions(p: ToolActionsProps) {
  if (p.downloadLabel) {
    return (
      <div className="space-y-2">
        <button type="button" onClick={p.onDownload} className={`${LARGE} bg-emerald-700 hover:bg-emerald-800`}>
          <Download className="h-5 w-5" aria-hidden="true" />
          {p.downloadLabel}
        </button>
        <button
          type="button"
          onClick={p.onAgain}
          className={`flex min-h-10 w-full items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:bg-zinc-800 ${FOCUS}`}
        >
          <RotateCcw className="h-4 w-4" aria-hidden="true" />
          {p.againLabel}
        </button>
      </div>
    );
  }
  return (
    <button
      type="button"
      disabled={p.disabled || p.busy}
      onClick={p.onRun}
      className={`${LARGE} bg-indigo-600 hover:bg-indigo-700 disabled:cursor-not-allowed disabled:opacity-45`}
    >
      {p.busy ? <Loader2 className="h-5 w-5 animate-spin" aria-hidden="true" /> : p.icon}
      {p.busy ? p.busyLabel : p.runLabel}
    </button>
  );
}

export function SmallDownloadButton({ onClick }: { onClick: () => void }) {
  return (
    <button
      type="button"
      onClick={onClick}
      className={`inline-flex min-h-9 items-center gap-1.5 rounded-lg bg-emerald-700 px-3 text-xs font-semibold text-white hover:bg-emerald-800 ${FOCUS}`}
    >
      <Download className="h-3.5 w-3.5" aria-hidden="true" />
      Download
    </button>
  );
}
