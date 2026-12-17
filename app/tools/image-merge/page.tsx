'use client';

import { useEffect, useMemo, useState } from 'react';
import { Download, Layers } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { FileQueueList, StagedFileItem } from '@/components/FileQueueList';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { mergeImagesEngine, probeImageDimensions, ImageOutputFormat } from '@/lib/engines/image-tools';

export default function ImageMergePage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);
  const [items, setItems] = useState<StagedFileItem[]>([]);
  const [direction, setDirection] = useState<'vertical' | 'horizontal'>('vertical');
  const [normalizeSize, setNormalizeSize] = useState(true);
  const [gap, setGap] = useState(0);
  const [bgColor, setBgColor] = useState('#ffffff');
  const [format, setFormat] = useState<ImageOutputFormat>('image/png');
  const [quality, setQuality] = useState(0.92);
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Stage 2 or more images to merge.']);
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
      log(`Added ${added.length} image(s).`);
    }
  };

  const handleMerge = async () => {
    if (items.length < 2 || busy) return;
    setBusy(true);
    setBanner(null);
    clearResult();
    try {
      const out = await mergeImagesEngine(items.map((i) => i.file), {
        direction,
        normalizeSize,
        gap,
        bgColor,
        format,
        quality,
        onLog: log,
      });
      const info = `${out.width}x${out.height}px ? ${formatBytes(out.blob.size)}`;
      setResult({ blob: out.blob, url: pool.create(out.blob), info });
      setBanner({ type: 'success', message: `Merged ${items.length} images (${info}).` });
    } catch (e) {
      setBanner({ type: 'error', message: e instanceof Error ? e.message : 'Merge failed.' });
    } finally {
      setBusy(false);
    }
  };

  const ext = format === 'image/jpeg' ? 'jpg' : format === 'image/webp' ? 'webp' : 'png';

  return (
    <ConverterShell
      title="Image Attach & Merger"
      subtitle="Stack or stitch multiple images with automatic width/height alignment."
      accept="image/*"
      multiple
      busy={busy}
      dropLabel="Drop images to append to queue"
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
          <label className="flex items-center gap-2 rounded-lg border border-slate-200 p-2.5 dark:border-zinc-800">
            <input
              type="checkbox"
              checked={normalizeSize}
              onChange={(e) => setNormalizeSize(e.target.checked)}
            />
            <span className="text-slate-700 dark:text-zinc-300">
              Match {direction === 'vertical' ? 'widths' : 'heights'} automatically (no uneven sidebars)
            </span>
          </label>
          <div className="grid grid-cols-2 gap-2">
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Direction</span>
              <select
                value={direction}
                onChange={(e) => setDirection(e.target.value as 'vertical' | 'horizontal')}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value="vertical">Vertical Stack</option>
                <option value="horizontal">Horizontal Strip</option>
              </select>
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Gap (px)</span>
              <input
                type="number"
                min={0}
                max={200}
                value={gap}
                onChange={(e) => setGap(Number(e.target.value) || 0)}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              />
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Format</span>
              <select
                value={format}
                onChange={(e) => setFormat(e.target.value as ImageOutputFormat)}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value="image/png">PNG</option>
                <option value="image/jpeg">JPEG</option>
                <option value="image/webp">WebP</option>
              </select>
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Background</span>
              <input
                type="color"
                value={bgColor}
                onChange={(e) => setBgColor(e.target.value)}
                className="h-[34px] w-full rounded-lg border border-slate-300 bg-white p-1 dark:border-zinc-700 dark:bg-zinc-950"
              />
            </label>
          </div>
          {format !== 'image/png' && (
            <label className="block">
              <span className="font-medium text-slate-600 dark:text-zinc-400">
                Quality: {Math.round(quality * 100)}%
              </span>
              <input
                type="range"
                min={0.4}
                max={1}
                step={0.02}
                value={quality}
                onChange={(e) => setQuality(Number(e.target.value))}
                className="w-full"
              />
            </label>
          )}
          <button
            type="button"
            disabled={busy || items.length < 2}
            onClick={handleMerge}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <Layers className="h-4 w-4" /> {busy ? 'Merging...' : `Merge ${items.length} Images`}
          </button>
          {result && (
            <button
              type="button"
              onClick={() =>
                triggerBlobDownload(result.blob, `${sanitizeFileName(items[0]?.file.name, 'Merged')}_merged.${ext}`)
              }
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700"
            >
              <Download className="h-4 w-4" /> Download Merged Image
            </button>
          )}
        </div>
      }
      preview={
        result ? (
          <img src={result.url} alt="Merged" className="mx-auto max-h-[560px] rounded shadow" />
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">Merged preview appears here.</p>
        )
      }
    />
  );
}
