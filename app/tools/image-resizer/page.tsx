'use client';

import { useEffect, useMemo, useState } from 'react';
import { AlertCircle, Loader2, Maximize2 } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { resizeImageEngine, probeImageDimensions, matchingFormat, extensionFor, resultNotes, type ImageOutputFormat, type ImageResult } from '@/lib/engines/image-tools';
import { NumberField } from '@/components/NumberField';
import { SmallDownloadButton, ToolActions } from '@/components/ToolActions';
import { readPreferences } from '@/lib/preferences';

const MAX_SIDE = 16383;

export default function ImageResizerPage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const [source, setSource] = useState<{ file: File; origW: number; origH: number } | null>(null);
  const [width, setWidth] = useState(1280);
  const [height, setHeight] = useState(720);
  const [lockRatio, setLockRatio] = useState(true);
  const [fit, setFit] = useState<'contain' | 'cover' | 'fill'>('contain');
  const [bgColor, setBgColor] = useState('#ffffff');
  const [transparent, setTransparent] = useState(true);
  const [format, setFormat] = useState<ImageOutputFormat>('image/jpeg');
  const [quality, setQuality] = useState(0.9);
  const [resizing, setBusy] = useState(false);
  const [loading, setLoading] = useState(false);
  const busy = resizing || loading;
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Upload an image to inspect and resize.']);
  const [result, setResult] = useState<(ImageResult & { url: string; info: string }) | null>(null);
  // Until a format is chosen here or in Preferences, the result keeps the format of the original
  const [autoFormat, setAutoFormat] = useState(true);

  useEffect(() => {
    const saved = readPreferences().defaultImageFormat;
    if (saved === 'auto') return;
    setFormat(saved);
    setAutoFormat(false);
  }, []);

  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);
  const clearResult = () =>
    setResult((p) => {
      if (p) pool.revoke(p.url);
      return null;
    });
  /** A finished picture no longer matches changed options, so the main button is offered again. */
  const change = (apply: () => void) => {
    clearResult();
    setBanner(null);
    apply();
  };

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
    setLoading(true);
    try {
      const dims = await probeImageDimensions(file);
      setSource({ file, origW: dims.width, origH: dims.height });
      setWidth(dims.width);
      setHeight(dims.height);
      if (autoFormat) setFormat(matchingFormat([check.kind]));
      log(`Loaded ${file.name} (${dims.width}x${dims.height}px, ${formatBytes(file.size)})`);
    } catch (e) {
      setSource(null);
      setBanner({ type: 'error', message: e instanceof Error ? e.message : `"${file.name}" could not be opened.` });
    } finally {
      setLoading(false);
    }
  };

  const clearAll = () => change(() => setSource(null));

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
      const out = await resizeImageEngine(source.file, {
        width,
        height,
        fit,
        bgColor: transparent ? 'transparent' : bgColor,
        format,
        quality,
      });
      const info = `${out.width}x${out.height}px \u00b7 ${formatBytes(out.blob.size)}`;
      setResult({ ...out, url: pool.create(out.blob), info });
      const notes = resultNotes(out, format);
      log(`Resized to ${info} (${fit})`);
      setBanner({
        type: 'success',
        message: `Resized to ${out.width}x${out.height}px (file size ${formatBytes(source.file.size)} -> ${formatBytes(out.blob.size)}). ${notes}`.trim(),
      });
    } catch (e) {
      setBanner({ type: 'error', message: e instanceof Error ? e.message : 'Resize failed.' });
    } finally {
      setBusy(false);
    }
  };

  const download = () => {
    if (result && source) {
      triggerBlobDownload(result.blob, `${sanitizeFileName(source.file.name)}_${result.width}x${result.height}.${extensionFor(result.blob)}`);
    }
  };

  return (
    <ConverterShell
      title="Image Resizer"
      subtitle="Resize photos to exact dimensions with aspect-ratio lock and format/quality controls."
      accept="image/*"
      busy={busy}
      hasInput={Boolean(source)}
      hasOutput={Boolean(result)}
      dropLabel="Choose a picture"
      selectedFile={
        source
          ? { name: source.file.name, detail: `${source.origW}x${source.origH}px \u00b7 ${formatBytes(source.file.size)}`, onRemove: clearAll }
          : null
      }
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      actionStepLabel="Resize"
      primaryAction={
        <ToolActions
          downloadLabel={result ? `Download image (${formatBytes(result.blob.size)})` : null}
          runLabel="Resize image"
          busyLabel={loading ? 'Opening picture...' : 'Resizing...'}
          againLabel="Resize another picture"
          icon={<Maximize2 className="h-5 w-5" aria-hidden="true" />}
          busy={busy}
          disabled={!source}
          onRun={handleResize}
          onDownload={download}
          onAgain={clearAll}
        />
      }
      previewTitle="Preview"
      previewAction={result && <SmallDownloadButton onClick={download} />}
      controls={
        <div className="space-y-3 text-xs">
          <fieldset disabled={busy} className="space-y-3">
            <legend className="font-semibold text-slate-700 dark:text-zinc-300">Resize Options</legend>

            {source && (
              <div className="flex flex-wrap items-center gap-1.5">
                {[0.5, 0.75, 1].map((s) => (
                  <button
                    key={s}
                    type="button"
                    onClick={() =>
                      change(() => {
                        setWidth(Math.max(1, Math.round(source.origW * s)));
                        setHeight(Math.max(1, Math.round(source.origH * s)));
                      })
                    }
                    className="min-h-8 rounded-lg border border-slate-300 bg-white px-2.5 py-1 font-medium text-slate-800 hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-200 dark:hover:bg-zinc-800"
                  >
                    {Math.round(s * 100)}%
                  </button>
                ))}
                <label className="ml-auto inline-flex min-h-8 cursor-pointer items-center gap-1.5 font-medium text-slate-700 dark:text-zinc-300">
                  <input
                    type="checkbox"
                    checked={lockRatio}
                    onChange={(e) =>
                      change(() => {
                        setLockRatio(e.target.checked);
                        if (e.target.checked) setHeight(Math.max(1, Math.round((width / source.origW) * source.origH)));
                      })
                    }
                    className="h-4 w-4 rounded accent-indigo-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500"
                  />
                  Lock Ratio
                </label>
              </div>
            )}

            <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
              <NumberField label="Width (px)" value={width} min={1} max={MAX_SIDE} onChange={(n) => change(() => updateW(n))} />
              <NumberField label="Height (px)" value={height} min={1} max={MAX_SIDE} onChange={(n) => change(() => updateH(n))} />
              <label className="space-y-1">
                <span className="font-medium text-slate-700 dark:text-zinc-300">Fit Mode</span>
                <select
                  value={fit}
                  onChange={(e) => change(() => setFit(e.target.value as 'contain' | 'cover' | 'fill'))}
                  className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
                >
                  <option value="contain">Contain (No Stretch / Pad)</option>
                  <option value="cover">Cover (Fill &amp; Crop Center)</option>
                  <option value="fill">Stretch (Exact Dimensions)</option>
                </select>
              </label>
              <label className="space-y-1">
                <span className="font-medium text-slate-700 dark:text-zinc-300">Pad Color</span>
                <input
                  type="color"
                  value={bgColor}
                  disabled={transparent && format !== 'image/jpeg'}
                  onChange={(e) => change(() => setBgColor(e.target.value))}
                  className="h-10 w-full cursor-pointer rounded-lg border border-slate-300 bg-white p-1 disabled:cursor-not-allowed disabled:opacity-40 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950"
                />
              </label>
              <label className="space-y-1 sm:col-span-2">
                <span className="font-medium text-slate-700 dark:text-zinc-300">Format</span>
                <select
                  value={format}
                  onChange={(e) =>
                    change(() => {
                      setFormat(e.target.value as ImageOutputFormat);
                      setAutoFormat(false);
                    })
                  }
                  className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
                >
                  <option value="image/jpeg">JPEG (Best for photos)</option>
                  <option value="image/webp">WebP (Smallest modern file)</option>
                  <option value="image/png">PNG (Lossless / transparency)</option>
                </select>
              </label>
            </div>

            {format !== 'image/jpeg' && (
              <label className="flex min-h-10 cursor-pointer items-center gap-2.5 rounded-lg border border-slate-200 p-2.5 dark:border-zinc-800">
                <input
                  type="checkbox"
                  checked={transparent}
                  onChange={(e) => change(() => setTransparent(e.target.checked))}
                  className="h-4 w-4 rounded accent-indigo-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500"
                />
                <span className="text-slate-700 dark:text-zinc-300">Transparent background</span>
              </label>
            )}

            {format !== 'image/png' && (
              <label className="block space-y-1">
                <span className="font-medium text-slate-700 dark:text-zinc-300">
                  Quality: {Math.round(quality * 100)}%
                </span>
                <input
                  type="range"
                  min={0.4}
                  max={1}
                  step={0.02}
                  value={quality}
                  onChange={(e) => change(() => setQuality(Number(e.target.value)))}
                  className="h-6 w-full accent-indigo-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500"
                />
              </label>
            )}
          </fieldset>
        </div>
      }
      preview={
        busy ? (
          <div
            role="status"
            aria-live="polite"
            className="flex min-h-[240px] flex-col items-center justify-center gap-2 px-4 py-12 text-center"
          >
            <Loader2 className="h-6 w-6 animate-spin text-indigo-600" aria-hidden="true" />
            <p className="text-sm font-medium text-slate-800">{loading ? 'Opening picture...' : 'Resizing picture...'}</p>
          </div>
        ) : result ? (
          <div className="flex items-center justify-center">
            <img
              src={result.url}
              alt={`Resized image preview (${result.info})`}
              className="mx-auto max-h-[560px] max-w-full rounded-lg border border-slate-300 bg-white object-contain shadow-xs"
            />
          </div>
        ) : banner?.type === 'error' ? (
          <div className="flex min-h-[240px] flex-col items-center justify-center gap-2 rounded-xl border border-rose-200 bg-white p-6 text-center">
            <AlertCircle className="h-6 w-6 text-rose-700" aria-hidden="true" />
            <p className="text-sm font-semibold text-slate-900">There is a problem with this picture</p>
            <p className="max-w-md break-words text-xs text-slate-600">{banner.message}</p>
          </div>
        ) : (
          <p className="py-16 text-center text-sm text-slate-600">
            Resized image preview will appear here.
          </p>
        )
      }
    />
  );
}