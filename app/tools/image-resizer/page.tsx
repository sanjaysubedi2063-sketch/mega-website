'use client';

import { useEffect, useMemo, useState } from 'react';
import { Download, Maximize2 } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { resizeImageEngine, probeImageDimensions, ImageOutputFormat } from '@/lib/engines/image-tools';

export default function ImageResizerPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const [source, setSource] = useState<{ file: File; origW: number; origH: number } | null>(null);
  const [width, setWidth] = useState(1280);
  const [height, setHeight] = useState(720);
  const [lockRatio, setLockRatio] = useState(true);
  const [fit, setFit] = useState<'contain' | 'cover' | 'fill'>('contain');
  const [bgColor, setBgColor] = useState('#ffffff');
  const [format, setFormat] = useState<ImageOutputFormat>('image/jpeg');
  const [quality, setQuality] = useState(0.9);
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Upload an image to inspect and resize.']);
  const [result, setResult] = useState<{ blob: Blob; url: string; info: string } | null>(null);

  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);
  const clearResult = () => setResult((p) => { if (p) pool.revoke(p.url); return null; });

  const handleFiles = async (files: File[]) => {
    const file = files[0];
    setBanner(null);
    clearResult();
    const check = await validateUploadedFile(file, 'image');
    if (!check.ok) {
      setSource(null);
      setBanner({ type: 'error', message: check.error || 'Invalid image.' });
      return;
    }
    const dims = await probeImageDimensions(file);
    setSource({ file, origW: dims.width, origH: dims.height });
    setWidth(dims.width);
    setHeight(dims.height);
    log(`Loaded ${file.name} (${dims.width}x${dims.height}px, ${formatBytes(file.size)})`);
  };

  const updateW = (nextW: number) => {
    const w = Math.max(1, nextW || 1);
    setWidth(w);
    if (lockRatio && source) setHeight(Math.max(1, Math.round((w / source.origW) * source.origH)));
  };

  const updateH = (nextH: number) => {
    const h = Math.max(1, nextH || 1);
    setHeight(h);
    if (lockRatio && source) setWidth(Math.max(1, Math.round((h / source.origH) * source.origW)));
  };

  const handleResize = async () => {
    if (!source || busy) return;
    setBusy(true);
    setBanner(null);
    clearResult();
    try {
      const out = await resizeImageEngine(source.file, { width, height, fit, bgColor, format, quality });
      const info = `${out.width}x${out.height}px ? ${formatBytes(out.blob.size)}`;
      setResult({ blob: out.blob, url: pool.create(out.blob), info });
      log(`Resized to ${info} (${fit})`);
      setBanner({
        type: 'success',
        message: `Resized (${formatBytes(source.file.size)} -> ${formatBytes(out.blob.size)}).`,
      });
    } catch (e) {
      setBanner({ type: 'error', message: e instanceof Error ? e.message : 'Resize failed.' });
    } finally {
      setBusy(false);
    }
  };

  const ext = format === 'image/jpeg' ? 'jpg' : format === 'image/webp' ? 'webp' : 'png';

  return (
    <ConverterShell
      title="Image Canvas Resizer"
      subtitle="Stepped high-quality downscaling with aspect-ratio lock, fit modes, and format compression."
      accept="image/*"
      busy={busy}
      dropLabel={source ? source.file.name : 'Drop an image to resize'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3 text-xs">
          {source && (
            <div className="flex flex-wrap items-center gap-1.5">
              {[0.5, 0.75, 1].map((s) => (
                <button
                  key={s}
                  type="button"
                  onClick={() => {
                    setWidth(Math.round(source.origW * s));
                    setHeight(Math.round(source.origH * s));
                  }}
                  className="rounded-lg border border-slate-200 px-2.5 py-1 font-medium hover:bg-slate-50 dark:border-zinc-700 dark:hover:bg-zinc-800"
                >
                  {Math.round(s * 100)}%
                </button>
              ))}
              <label className="ml-auto inline-flex items-center gap-1.5 font-medium">
                <input type="checkbox" checked={lockRatio} onChange={(e) => setLockRatio(e.target.checked)} />
                Lock Ratio
              </label>
            </div>
          )}
          <div className="grid grid-cols-2 gap-2">
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Width (px)</span>
              <input
                type="number"
                min={1}
                max={8192}
                value={width}
                onChange={(e) => updateW(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              />
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Height (px)</span>
              <input
                type="number"
                min={1}
                max={8192}
                value={height}
                onChange={(e) => updateH(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              />
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Fit Mode</span>
              <select
                value={fit}
                onChange={(e) => setFit(e.target.value as 'contain' | 'cover' | 'fill')}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value="contain">Contain (No Stretch / Pad)</option>
                <option value="cover">Cover (Fill &amp; Crop Center)</option>
                <option value="fill">Stretch (Exact Dimensions)</option>
              </select>
            </label>
            <label className="space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Pad Color</span>
              <input
                type="color"
                value={bgColor}
                onChange={(e) => setBgColor(e.target.value)}
                className="h-[34px] w-full rounded-lg border border-slate-300 bg-white p-1 dark:border-zinc-700 dark:bg-zinc-950"
              />
            </label>
            <label className="col-span-2 space-y-1">
              <span className="font-medium text-slate-600 dark:text-zinc-400">Format</span>
              <select
                value={format}
                onChange={(e) => setFormat(e.target.value as ImageOutputFormat)}
                className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
              >
                <option value="image/jpeg">JPEG (Best for photos)</option>
                <option value="image/webp">WebP (Smallest modern file)</option>
                <option value="image/png">PNG (Lossless / transparency)</option>
              </select>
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
            disabled={busy || !source}
            onClick={handleResize}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <Maximize2 className="h-4 w-4" />
            {busy ? 'Resizing...' : 'Resize Image'}
          </button>
          {result && (
            <button
              type="button"
              onClick={() =>
                triggerBlobDownload(
                  result.blob,
                  `${sanitizeFileName(source?.file.name || 'Resized')}_${width}x${height}.${ext}`
                )
              }
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700"
            >
              <Download className="h-4 w-4" />
              Download Resized Image
            </button>
          )}
        </div>
      }
      preview={
        result ? (
          <img src={result.url} alt="Resized preview" className="mx-auto max-h-[560px] rounded shadow" />
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">Resized image preview will appear here.</p>
        )
      }
    />
  );
}
