import React from 'react';

interface DocumentPreviewFrameProps {
  title?: string;
  badge?: string;
  children: React.ReactNode;
}

export function DocumentPreviewFrame({
  title = 'Output & Document Preview',
  badge,
  children,
}: DocumentPreviewFrameProps) {
  return (
    <div className="flex flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xs dark:border-zinc-800 dark:bg-zinc-900">
      <div className="flex items-center justify-between border-b border-slate-200 px-4 py-2.5 dark:border-zinc-800">
        <span className="text-xs font-semibold uppercase tracking-wider text-slate-600 dark:text-zinc-400">
          {title}
        </span>
        {badge && (
          <span className="rounded-full bg-indigo-50 px-2.5 py-0.5 text-xs font-medium text-indigo-700 dark:bg-indigo-950/70 dark:text-indigo-300">
            {badge}
          </span>
        )}
      </div>
      <div className="max-h-[620px] min-h-[300px] overflow-y-auto bg-slate-100 p-4 text-slate-900 dark:bg-slate-200">
        {children}
      </div>
    </div>
  );
}
