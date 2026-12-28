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
    <div className="space-y-2 rounded-xl border border-slate-200 bg-slate-50/90 p-3 dark:border-zinc-800 dark:bg-zinc-950/70">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <span className="text-xs font-semibold text-slate-700 dark:text-zinc-300">
          Staged Queue ({items.length} {items.length === 1 ? 'file' : 'files'})
        </span>
        <button
          type="button"
          disabled={disabled}
          onClick={onClear}
          className="inline-flex min-h-7 items-center gap-1 rounded-md px-2 py-1 text-xs font-medium text-rose-700 hover:bg-rose-50 hover:text-rose-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-40 dark:text-rose-300 dark:hover:bg-rose-950/60"
        >
          <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
          Clear All
        </button>
      </div>

      <ul aria-label="Staged images in merge order" className="max-h-60 space-y-1.5 overflow-y-auto pr-1">
        {items.map((item, idx) => (
          <li
            key={item.id}
            className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-zinc-800 dark:bg-zinc-900"
          >
            <div className="flex min-w-0 items-center gap-2">
              <span className="w-5 shrink-0 font-mono text-[11px] font-medium text-slate-600 dark:text-zinc-400">
                {idx + 1}.
              </span>
              {item.previewUrl && (
                <img
                  src={item.previewUrl}
                  alt=""
                  className="h-8 w-8 shrink-0 rounded border border-slate-200 object-cover dark:border-zinc-700"
                />
              )}
              <div className="min-w-0">
                <div className="truncate font-medium text-slate-900 dark:text-zinc-100">
                  {item.file.name}
                </div>
                <div className="text-[11px] text-slate-600 dark:text-zinc-400">
                  {formatBytes(item.file.size)}
                  {item.meta ? ` \u00b7 ${item.meta}` : ''}
                </div>
              </div>
            </div>

            <div className="flex shrink-0 items-center gap-1">
              {items.length > 1 && (
                <>
                  <button
                    type="button"
                    disabled={disabled || idx === 0}
                    onClick={() => onMove(idx, -1)}
                    aria-label={`Move ${item.file.name} up (position ${idx + 1} of ${items.length})`}
                    title="Move up"
                    className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-transparent text-slate-700 hover:border-slate-200 hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-35 dark:text-zinc-300 dark:hover:border-zinc-700 dark:hover:bg-zinc-800"
                  >
                    <ArrowUp className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                  <button
                    type="button"
                    disabled={disabled || idx === items.length - 1}
                    onClick={() => onMove(idx, 1)}
                    aria-label={`Move ${item.file.name} down (position ${idx + 1} of ${items.length})`}
                    title="Move down"
                    className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-transparent text-slate-700 hover:border-slate-200 hover:bg-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-35 dark:text-zinc-300 dark:hover:border-zinc-700 dark:hover:bg-zinc-800"
                  >
                    <ArrowDown className="h-3.5 w-3.5" aria-hidden="true" />
                  </button>
                </>
              )}
              <button
                type="button"
                disabled={disabled}
                onClick={() => onRemove(item.id)}
                aria-label={`Remove ${item.file.name} from queue`}
                title="Remove file"
                className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-transparent text-slate-700 hover:border-rose-200 hover:bg-rose-50 hover:text-rose-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-35 dark:text-zinc-300 dark:hover:border-rose-800 dark:hover:bg-rose-950/60 dark:hover:text-rose-300"
              >
                <X className="h-3.5 w-3.5" aria-hidden="true" />
              </button>
            </div>
          </li>
        ))}
      </ul>
    </div>
  );
}