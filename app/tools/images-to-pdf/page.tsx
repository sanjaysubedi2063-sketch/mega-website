'use client';

import { useEffect, useMemo, useState } from 'react';
import { Download, FilePlus2 } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { FileQueueList, StagedFileItem } from '@/components/FileQueueList';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { imagesToPdfEngine, probeImageDimensions } from '@/lib/engines/image-tools';

export default function ImagesToPdfPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);
  const [items, setItems] = useState<StagedFileItem[]>([]);
  const [pageMode, setPageMode] = useState<'auto' | 'a4-portrait' | 'a4-landscape' | 'fit-image'>('auto');
  const [marginMm, setMarginMm] = useState(10);
  const [maxEdgePx, setMaxEdgePx] = useState(2000);
  const [quality, setQuality] = useState(0.9);
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Stage images to compile into PDF.']);
  const [result, setResult] = useState<{ blob: Blob; url: string; info: string } | null>(null);
  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);
  const clearResult = () => setResult((p) => { if (p) pool.revoke(p.url); return null; });

  const handleFiles = async (files: File[]) => {
    setBanner(null);
    clearResult();
    const added: StagedFileItem[] = [];
    for (const file of files) {
      const check = await validateUploadedFile(file, 'image');
      if (!check.ok) {
        setBanner({ type: 'error', message: check.error || 'Invalid image.' });
        continue;
      }
      const dims = await probeImageDimensions(file);
      added.push({
        id: `${file.name}-${Date.now()}-${Math.random()}`,
        file,
        previewUrl: pool.create(file),
        meta: `${dims.width}x${dims.height}px`,
      });
    }
    if (added.length) {
      setItems((p) => [...p, ...added]);
      log(`Staged ${added.length} image(s).`);
    }
  };

  const handleCompile = async () => {
    if (!items.length || busy) return;
    setBusy(true);
    setBanner(null);
    clearResult();
    try {
      const out = await imagesToPdfEngine(items.map((i) => i.file), {
        pageMode,
        marginMm,
        maxEdgePx,
        quality,
        onLog: log,
      });
      const info = `${out.pageCount} page(s) ? ${formatBytes(out.blob.size)}`;
      setResult({ blob: out.blob, url: pool.create(out.blob), info });
      setBanner({ type: 'success', message: `Compiled PDF (${info}).` });
    } catch (e) {
      setBanner({ type: 'error', message: e instanceof Error ? e.message : 'Compile failed.' });
    } finally {
      setBusy(false);
    }
  };

  return (
    <ConverterShell
      title="Images to PDF Compiler"
      subtitle="Compile ordered photos and scans into a multi-page PDF."
      accept="image/*"
      multiple
      busy={busy}
      dropLabel="Drop images to append to PDF pages"
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3 text-xs">
          <FileQueueList
            items={items}
            disabled={busy}
            onMove={(i, d) =>
              setItems((p) => {
                const n = [...p];
                const [x] = n.splice(i, 1);
                n.splice(i + d, 0, x);
                return n;
              })
            }
            onRemove={(id) =>
              setItems((p) => {
                pool.revoke(p.find((x) => x.id === id)?.previewUrl);
                return p.filter((x) => x.id !== id);
              })
            }
            onClear={() => {
              items.forEach((x) => pool.revoke(x.previewUrl));
              setItems([]);
              clearResult();
            }}
          />
          <div className="grid grid-cols-2 gap-2">
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Page Layout</span>
              <select
                value={pageMode}
                onChange={(e) => setPageMode(e.target.value as 'auto' | 'a4-portrait' | 'a4-landscape' | 'fit-image')}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value="auto">A4 Auto Orientation</option>
                <option value="fit-image">Exact Image Size (No Margin)</option>
                <option value="a4-portrait">A4 Portrait</option>
                <option value="a4-landscape">A4 Landscape</option>
              </select>
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Resolution</span>
              <select
                value={maxEdgePx}
                onChange={(e) => setMaxEdgePx(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value={1400}>150 DPI (Compact)</option>
                <option value={2000}>200 DPI (Balanced)</option>
                <option value={2480}>300 DPI (Print Quality)</option>
              </select>
            </label>
          </div>
          {pageMode !== 'fit-image' && (
            <label className="block">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Page Margin: {marginMm} mm</span>
              <input
                type="range"
                min={0}
                max={25}
                value={marginMm}
                onChange={(e) => setMarginMm(Number(e.target.value))}
                className="w-full"
              />
            </label>
          )}
          <label className="block">
            <span className="font-medium text-slate-600 dark:text-zinc-400">
              JPEG Quality: {Math.round(quality * 100)}%
            </span>
            <input
              type="range"
              min={0.6}
              max={1}
              step={0.02}
              value={quality}
              onChange={(e) => setQuality(Number(e.target.value))}
              className="w-full"
            />
          </label>
          <button
            type="button"
            disabled={busy || !items.length}
            onClick={handleCompile}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <FilePlus2 className="h-4 w-4" /> {busy ? 'Compiling...' : `Compile ${items.length} Page(s)`}
          </button>
          {result && (
            <button
              type="button"
              onClick={() => triggerBlobDownload(result.blob, `${sanitizeFileName(items[0]?.file.name, 'Compiled')}.pdf`)}
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700"
            >
              <Download className="h-4 w-4" /> Download Compiled PDF
            </button>
          )}
        </div>
      }
      preview={
        result ? (
          <iframe src={result.url} title="PDF" className="h-[540px] w-full rounded bg-white" />
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">Compiled PDF preview appears here.</p>
        )
      }
    />
  );
}
