'use client';

import { useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import { AlertCircle, ArrowRight, FileUp } from 'lucide-react';
import { useQuickDrop } from './QuickDropContext';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const IMAGE_MIMES = new Set(['image/png', 'image/jpeg', 'image/webp', 'image/gif']);

function isDocxFile(file: File): boolean {
  return file.type === DOCX_MIME || /\.docx$/i.test(file.name);
}

function isSupportedImage(file: File): boolean {
  return IMAGE_MIMES.has(file.type) || /\.(png|jpe?g|webp|gif)$/i.test(file.name);
}

export function QuickDropBar() {
  const router = useRouter();
  const { stageFiles } = useQuickDrop();
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [dragOver, setDragOver] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const routeFiles = (fileList: FileList | null) => {
    if (!fileList || fileList.length === 0) return;
    setError(null);
    const files = Array.from(fileList);

    const docxFile = files.find(isDocxFile);
    if (docxFile) {
      stageFiles('/tools/word-to-pdf/', [docxFile]);
      router.push('/tools/word-to-pdf/');
      return;
    }

    const imageFiles = files.filter(isSupportedImage);
    if (imageFiles.length === 1) {
      stageFiles('/tools/image-resizer/', imageFiles);
      router.push('/tools/image-resizer/');
      return;
    }

    if (imageFiles.length >= 2) {
      stageFiles('/tools/image-merge/', imageFiles);
      router.push('/tools/image-merge/');
      return;
    }

    setError('Unsupported file type. Drop a .docx document or PNG, JPG, WebP, or GIF image(s).');
  };

  return (
    <div className="mx-auto max-w-2xl">
      <div
        role="button"
        tabIndex={0}
        aria-label="Quick drop files to automatically open the matching tool"
        onClick={() => inputRef.current?.click()}
        onKeyDown={(e) => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            inputRef.current?.click();
          }
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setDragOver(true);
        }}
        onDragLeave={() => setDragOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragOver(false);
          routeFiles(e.dataTransfer.files);
        }}
        className={`group flex min-h-14 cursor-pointer items-center justify-between gap-3 rounded-2xl border border-dashed px-4 py-3 text-left transition-all duration-200 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 focus-visible:ring-offset-slate-50 dark:focus-visible:ring-indigo-400 dark:focus-visible:ring-offset-zinc-950 ${
          dragOver
            ? 'border-indigo-500 bg-indigo-50/80 shadow-sm dark:border-indigo-400 dark:bg-indigo-950/50'
            : 'border-slate-300 bg-white/95 shadow-xs hover:border-indigo-400 hover:bg-white dark:border-zinc-700 dark:bg-zinc-900/95 dark:hover:border-indigo-500 dark:hover:bg-zinc-900'
        }`}
      >
        <div className="flex min-w-0 items-center gap-3">
          <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-indigo-50 text-indigo-700 ring-1 ring-inset ring-indigo-200/80 transition-colors group-hover:bg-indigo-600 group-hover:text-white dark:bg-indigo-950/70 dark:text-indigo-300 dark:ring-indigo-800/70 dark:group-hover:bg-indigo-500 dark:group-hover:text-white">
            <FileUp className="h-4 w-4" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <p className="truncate text-sm font-medium text-slate-900 dark:text-zinc-100">
              {dragOver ? 'Release to open the matching tool' : 'Drop a .docx or image(s) here to jump straight in'}
            </p>
            <p className="truncate text-xs text-slate-600 dark:text-zinc-400">
              Auto-routes: <span className="font-mono text-[11px]">.docx</span> &rarr; PDF &middot; 1 image &rarr; Resizer &middot; 2+ images &rarr; Merger
            </p>
          </div>
        </div>

        <span className="hidden shrink-0 items-center gap-1 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-700 transition-colors group-hover:border-indigo-200 group-hover:bg-indigo-50 group-hover:text-indigo-800 sm:inline-flex dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-200 dark:group-hover:border-indigo-700 dark:group-hover:bg-indigo-950/70 dark:group-hover:text-indigo-200">
          Browse
          <ArrowRight className="h-3.5 w-3.5 transition-transform group-hover:translate-x-0.5" aria-hidden="true" />
        </span>

        <input
          ref={inputRef}
          type="file"
          multiple
          tabIndex={-1}
          aria-hidden="true"
          accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document,image/png,image/jpeg,image/webp,image/gif"
          onChange={(e) => {
            routeFiles(e.target.files);
            e.target.value = '';
          }}
          className="hidden"
        />
      </div>

      {error && (
        <p
          role="alert"
          aria-live="assertive"
          className="mt-2 flex items-center justify-center gap-1.5 text-xs font-medium text-rose-700 dark:text-rose-300"
        >
          <AlertCircle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
          <span>{error}</span>
        </p>
      )}
    </div>
  );
}