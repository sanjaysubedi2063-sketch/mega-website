'use client';

import { useEffect, useMemo, useState } from 'react';
import { AlertCircle, Layers, Loader2 } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { FileQueueList, type StagedFileItem } from '@/components/FileQueueList';
import { validateUploadedFile, formatBytes, sanitizeFileName, type DetectedFileKind } from '@/lib/file-sniffer';
import { UrlPool, triggerBlobDownload } from '@/lib/url-pool';
import { mergeImagesEngine, probeImageDimensions, matchingFormat, extensionFor, resultNotes, type ImageOutputFormat, type ImageResult } from '@/lib/engines/image-tools';
import { NumberField } from '@/components/NumberField';
import { SmallDownloadButton, ToolActions } from '@/components/ToolActions';
import { readPreferences } from '@/lib/preferences';

interface QueuedImage extends StagedFileItem {
  kind: DetectedFileKind;
}

export default function ImageMergePage() {
  const pool = useMemo(() => new UrlPool(), []);
  useEffect(() => () => pool.revokeAll(), [pool]);

  const [items, setItems] = useState<QueuedImage[]>([]);
  const [direction, setDirection] = useState<'vertical' | 'horizontal'>('vertical');
  const [normalizeSize, setNormalizeSize] = useState(true);
  const [gap, setGap] = useState(0);
  const [bgColor, setBgColor] = useState('#ffffff');
  const [transparent, setTransparent] = useState(false);
  const [format, setFormat] = useState<ImageOutputFormat>('image/png');
  const [quality, setQuality] = useState(0.92);
  const [merging, setBusy] = useState(false);
  const [loading, setLoading] = useState(false);
  const busy = merging || loading;
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Stage 2 or more images to merge.']);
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
    setBanner(null);
    clearResult();
    setLoading(true);
    const added: QueuedImage[] = [];
    const problems: string[] = [];
    try {
      for (const file of files) {
        const check = await validateUploadedFile(file, 'image');
        if (!check.ok) {
          problems.push(check.error || `"${file.name}" is not a picture.`);
          continue;
        }
        try {
          const dims = await probeImageDimensions(file);
          added.push({
            id: `${file.name}-${Date.now()}-${Math.random()}`,
            file,
            kind: check.kind,
            previewUrl: pool.create(file),
            meta: `${dims.width}x${dims.height}px`,
          });
        } catch (e) {
          problems.push(e instanceof Error ? e.message : `"${file.name}" could not be opened.`);
        }
      }
    } finally {
      setLoading(false);
    }
    if (added.length) {
      setItems((p) => [...p, ...added]);
      log(`Added ${added.length} image(s).`);
    }
    if (problems.length) setBanner({ type: 'error', message: problems.join(' ') });
  };

  // Follows the pictures in the list until a format is chosen
  useEffect(() => {
    if (autoFormat && items.length) setFormat(matchingFormat(items.map((i) => i.kind)));
  }, [autoFormat, items]);

  const clearAll = () => {
    items.forEach((x) => pool.revoke(x.previewUrl));
    change(() => setItems([]));
  };

  const handleMerge = async () => {
    if (items.length < 2 || busy) return;
    setBusy(true);
    setBanner(null);
    clearResult();
    try {
      const out = await mergeImagesEngine(
        items.map((i) => i.file),
        {
          direction,
          normalizeSize,
          gap,
          bgColor: transparent ? 'transparent' : bgColor,
          format,
          quality,
          onLog: log,
        },
      );
      const info = `${out.width}x${out.height}px \u00b7 ${formatBytes(out.blob.size)}`;
      setResult({ ...out, url: pool.create(out.blob), info });
      const notes = resultNotes(out, format);
      setBanner({ type: 'success', message: `Merged ${items.length} images (${info}). ${notes}`.trim() });
    } catch (e) {
      setBanner({ type: 'error', message: e instanceof Error ? e.message : 'Merge failed.' });
    } finally {
      setBusy(false);
    }
  };

  const download = () => {
    if (result) triggerBlobDownload(result.blob, `${sanitizeFileName(items[0]?.file.name || 'Images')}_merged.${extensionFor(result.blob)}`);
  };

  return (
    <ConverterShell
      title="Image Merger"
      subtitle="Combine multiple photos vertically or horizontally into one sharp image."
      accept="image/*"
      multiple
      busy={busy}
      hasInput={items.length > 0}
      hasOutput={Boolean(result)}
      dropLabel={items.length ? 'Add more pictures' : 'Choose 2 or more pictures'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      actionStepLabel="Merge"
      primaryAction={
        <ToolActions
          downloadLabel={result ? `Download image (${formatBytes(result.blob.size)})` : null}
          runLabel={items.length < 2 ? 'Add 2 or more pictures' : `Merge ${items.length} images`}
          busyLabel={loading ? 'Opening pictures...' : 'Merging...'}
          againLabel="Merge other pictures"
          icon={<Layers className="h-5 w-5" aria-hidden="true" />}
          busy={busy}
          disabled={items.length < 2}
          onRun={handleMerge}
          onDownload={download}
          onAgain={clearAll}
        />
      }
      previewTitle="Preview"
      previewAction={result && <SmallDownloadButton onClick={download} />}
      controls={
        <div className="space-y-3 text-xs">
          <FileQueueList
            items={items}
            disabled={busy}
            onMove={(i, d) =>
              change(() =>
                setItems((p) => {
                  const n = [...p];
                  const [x] = n.splice(i, 1);
                  n.splice(i + d, 0, x);
                  return n;
                }),
              )
            }
            onRemove={(id) => {
              pool.revoke(items.find((x) => x.id === id)?.previewUrl);
              change(() => setItems((p) => p.filter((x) => x.id !== id)));
            }}
            onClear={clearAll}
          />

          <fieldset disabled={busy} className="space-y-3">
            <legend className="font-semibold text-slate-700 dark:text-zinc-300">Merge Options</legend>

            <label className="flex min-h-10 cursor-pointer items-center gap-2.5 rounded-lg border border-slate-200 p-2.5 dark:border-zinc-800">
              <input
                type="checkbox"
                checked={normalizeSize}
                onChange={(e) => change(() => setNormalizeSize(e.target.checked))}
                className="h-4 w-4 rounded accent-indigo-600 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500"
              />
              <span className="text-slate-700 dark:text-zinc-300">
                Match {direction === 'vertical' ? 'widths' : 'heights'} automatically (no uneven sidebars)
              </span>
            </label>

            <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
              <label className="space-y-1">
                <span className="font-medium text-slate-700 dark:text-zinc-300">Direction</span>
                <select
                  value={direction}
                  onChange={(e) => change(() => setDirection(e.target.value as 'vertical' | 'horizontal'))}
                  className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
                >
                  <option value="vertical">Vertical Stack</option>
                  <option value="horizontal">Horizontal Strip</option>
                </select>
              </label>
              <NumberField label="Gap (px)" value={gap} min={0} max={200} onChange={(n) => change(() => setGap(n))} />
              <label className="space-y-1">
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
                  <option value="image/png">PNG</option>
                  <option value="image/jpeg">JPEG</option>
                  <option value="image/webp">WebP</option>
                </select>
              </label>
              <label className="space-y-1">
                <span className="font-medium text-slate-700 dark:text-zinc-300">Background</span>
                <input
                  type="color"
                  value={bgColor}
                  disabled={transparent && format !== 'image/jpeg'}
                  onChange={(e) => change(() => setBgColor(e.target.value))}
                  className="h-10 w-full cursor-pointer rounded-lg border border-slate-300 bg-white p-1 disabled:cursor-not-allowed disabled:opacity-40 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950"
                />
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
            <p className="text-sm font-medium text-slate-800">{loading ? 'Opening pictures...' : 'Merging pictures...'}</p>
          </div>
        ) : result ? (
          <div className="flex items-center justify-center">
            <img
              src={result.url}
              alt={`Merged image output (${result.info})`}
              className="mx-auto max-h-[560px] max-w-full rounded-lg border border-slate-300 bg-white object-contain shadow-xs"
            />
          </div>
        ) : banner?.type === 'error' ? (
          <div className="flex min-h-[240px] flex-col items-center justify-center gap-2 rounded-xl border border-rose-200 bg-white p-6 text-center">
            <AlertCircle className="h-6 w-6 text-rose-700" aria-hidden="true" />
            <p className="text-sm font-semibold text-slate-900">There is a problem with a picture</p>
            <p className="max-w-md break-words text-xs text-slate-600">{banner.message}</p>
          </div>
        ) : (
          <p className="py-16 text-center text-sm text-slate-600">
            Merged preview appears here after stitching 2 or more images.
          </p>
        )
      }
    />
  );
}