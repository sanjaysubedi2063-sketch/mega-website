import React from 'react';

interface DocumentPreviewFrameProps {
  title?: string;
  badge?: string;
  action?: React.ReactNode;
  busy?: boolean;
  children: React.ReactNode;
}

export function DocumentPreviewFrame({
  title = 'Output & Document Preview',
  badge,
  action,
  busy = false,
  children,
}: DocumentPreviewFrameProps) {
  return (
    <div className="flex flex-col overflow-hidden rounded-xl border border-slate-200/90 bg-white shadow-xs dark:border-zinc-800 dark:bg-zinc-900">
      <div
        className={`flex flex-wrap items-center gap-2 border-b border-slate-200/90 px-4 py-2.5 dark:border-zinc-800 ${
          action ? '' : 'justify-between'
        }`}
      >
        <span className="text-xs font-semibold uppercase tracking-wider text-slate-700 dark:text-zinc-300">
          {title}
        </span>
        {badge && (
          <span className="max-w-full break-words rounded-full bg-indigo-50 px-2.5 py-0.5 text-xs font-medium text-indigo-800 dark:bg-indigo-950/80 dark:text-indigo-200">
            {badge}
          </span>
        )}
        {action && <span className="ml-auto">{action}</span>}
      </div>
      <div
        aria-busy={busy || undefined}
        className="max-h-[620px] min-h-[300px] overflow-y-auto bg-slate-100 p-3 text-slate-900 sm:p-4 dark:bg-slate-200"
      >
        {children}
      </div>
    </div>
  );
}