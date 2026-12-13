'use client';

import { ArrowUp, ArrowDown, Trash2, X } from 'lucide-react';
import { formatBytes } from '@/lib/file-sniffer';

export interface StagedFileItem {
  id: string;
  file: File;
  previewUrl?: string;
  meta?: string;
}

interface FileQueueListProps {
  items: StagedFileItem[];
  disabled?: boolean;
  onMove: (index: number, direction: -1 | 1) => void;
  onRemove: (id: string) => void;
  onClear: () => void;
}

export function FileQueueList({ items, disabled, onMove, onRemove, onClear }: FileQueueListProps) {
  if (items.length === 0) return null;

  return (
    <div className="space-y-2 rounded-xl border border-slate-200 bg-slate-50/80 p-3 dark:border-zinc-800 dark:bg-zinc-950/60">
      <div className="flex items-center justify-between">
        <span className="text-xs font-semibold text-slate-600 dark:text-zinc-400">
          Staged Queue ({items.length} {items.length === 1 ? 'file' : 'files'})
        </span>
        <button
          type="button"
          disabled={disabled}
          onClick={onClear}
          className="inline-flex items-center gap-1 text-xs font-medium text-rose-600 hover:text-rose-700 disabled:opacity-40 dark:text-rose-400"
        >
          <Trash2 className="h-3.5 w-3.5" />
          Clear All
        </button>
      </div>

      <ul className="max-h-56 space-y-1.5 overflow-y-auto pr-1">
        {items.map((item, idx) => (
          <li
            key={item.id}
            className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-zinc-800 dark:bg-zinc-900"
          >
            <div className="flex min-w-0 items-center gap-2">
              <span className="w-5 shrink-0 font-mono text-[11px] text-slate-400">{idx + 1}.</span>
              {item.previewUrl && (
                <img src={item.previewUrl} alt="" className="h-8 w-8 shrink-0 rounded border border-slate-200 object-cover dark:border-zinc-700" />
              )}
              <div className="min-w-0">
                <div className="truncate font-medium text-slate-800 dark:text-zinc-200">{item.file.name}</div>
                <div className="text-[11px] text-slate-500 dark:text-zinc-400">
                  {formatBytes(item.file.size)}{item.meta ? ` • ${item.meta}` : ''}
                </div>
              </div>
            </div>

            <div className="flex shrink-0 items-center gap-1">
              {items.length > 1 && (
                <>
                  <button type="button" disabled={disabled || idx === 0} onClick={() => onMove(idx, -1)} aria-label="Move up" className="rounded p-1 text-slate-500 hover:bg-slate-100 disabled:opacity-30 dark:text-zinc-400 dark:hover:bg-zinc-800">
                    <ArrowUp className="h-3.5 w-3.5" />
                  </button>
                  <button type="button" disabled={disabled || idx === items.length - 1} onClick={() => onMove(idx, 1)} aria-label="Move down" className="rounded p-1 text-slate-500 hover:bg-slate-100 disabled:opacity-30 dark:text-zinc-400 dark:hover:bg-zinc-800">
                    <ArrowDown className="h-3.5 w-3.5" />
                  </button>
                </>
              )}
              <button type="button" disabled={disabled} onClick={() => onRemove(item.id)} aria-label="Remove file" className="rounded p-1 text-slate-500 hover:bg-rose-50 hover:text-rose-600 disabled:opacity-30 dark:text-zinc-400 dark:hover:bg-rose-950/50">
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          </li>
        ))}
      </ul>
    </div>
  );
}
