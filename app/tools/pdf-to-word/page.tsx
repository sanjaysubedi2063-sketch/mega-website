'use client';

import { useState } from 'react';
import { Download, FileType2 } from 'lucide-react';
import { ConverterShell, StatusBanner } from '@/components/ConverterShell';
import { validateUploadedFile, formatBytes, sanitizeFileName } from '@/lib/file-sniffer';
import { triggerBlobDownload } from '@/lib/url-pool';
import { probePdfDocument } from '@/lib/engines/pdf-export';
import { pdfToWordEngine } from '@/lib/engines/office-tools';

export default function PdfToWordPage() {
  const [source, setSource] = useState<{ file: File; pageCount: number } | null>(null);
  const [pageRange, setPageRange] = useState('');
  const [mode, setMode] = useState<'flow' | 'exact'>('flow');
  const [includePageSnapshots, setIncludePageSnapshots] = useState(false);
  const [aiMode, setAiMode] = useState(false);
  const [busy, setBusy] = useState(false);
  const [banner, setBanner] = useState<StatusBanner | null>(null);
  const [logs, setLogs] = useState<string[]>(['Ready. Upload a PDF to extract editable text into a .docx file.']);
  const [result, setResult] = useState<{ blob: Blob; info: string; previewLines: string[] } | null>(null);

  const log = (m: string) => setLogs((p) => [...p.slice(-30), m]);

  const handleFiles = async (files: File[]) => {
    const file = files[0];
    setBanner(null);
    setResult(null);
    const check = await validateUploadedFile(file, 'pdf');
    if (!check.ok) {
      setSource(null);
      setBanner({ type: 'error', message: check.error || 'Invalid PDF file.' });
      return;
    }
    try {
      const meta = await probePdfDocument(file);
      setSource({ file, pageCount: meta.pageCount });
      setPageRange('');
      log(`Loaded "${file.name}" (${meta.pageCount} page(s), ${formatBytes(file.size)})`);
    } catch (err) {
      setSource(null);
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'Unable to read PDF.' });
    }
  };

  const handleConvert = async () => {
    if (!source || busy) return;
    setBusy(true);
    setBanner(null);
    setResult(null);
    try {
      const out = await pdfToWordEngine(source.file, { pageRange, mode, includePageSnapshots, aiMode, onLog: log });
      const info = `${out.pageCount} page(s) | ${out.paragraphCount} lines | ${formatBytes(out.blob.size)}`;
      setResult({ blob: out.blob, info, previewLines: out.previewLines });
      setBanner({ type: 'success', message: `Generated Word document (${info}).` });
    } catch (err) {
      setBanner({ type: 'error', message: err instanceof Error ? err.message : 'PDF to Word failed.' });
    } finally {
      setBusy(false);
    }
  };
  return (
    <ConverterShell
      title="PDF to Word (.docx)"
      subtitle="Extracts structured PDF text and headings into an editable Microsoft Word document."
      accept=".pdf,application/pdf"
      busy={busy}
      dropLabel={source ? `${source.file.name} (${source.pageCount} pages)` : 'Drop a PDF file to convert to DOCX'}
      statusBanner={banner}
      logs={logs}
      previewBadge={result?.info}
      onFilesSelected={handleFiles}
      controls={
        <div className="space-y-3 text-xs">
          <label className="block space-y-1">
            <span className="font-medium text-slate-600 dark:text-zinc-400">
              Page Range (optional -- blank for all {source ? source.pageCount : ''} pages)
            </span>
            <input
              type="text"
              placeholder="e.g. 1-5"
              value={pageRange}
              onChange={(e) => setPageRange(e.target.value)}
              className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
            />
          </label>

          <label className="block space-y-1">
            <span className="font-medium text-slate-600 dark:text-zinc-400">Layout Mode</span>
            <select
              value={mode}
              onChange={(e) => setMode(e.target.value as 'flow' | 'exact')}
              className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 dark:border-zinc-700 dark:bg-zinc-950"
            >
              <option value="flow">Editable Flow (Reflowable Paragraphs, Tables &amp; Figures)</option>
              <option value="exact">Exact Coordinate Layout (Fixed Positioning)</option>
            </select>
          </label>

          <label className="flex items-center gap-2 rounded-lg border border-slate-200 p-2.5 dark:border-zinc-800">
            <input
              type="checkbox"
              checked={includePageSnapshots}
              onChange={(e) => setIncludePageSnapshots(e.target.checked)}
            />
            <span className="text-slate-700 dark:text-zinc-300">
              Also embed visual page snapshots (useful for scanned PDFs)
            </span>
          </label>

          <label className="flex items-start gap-2 rounded-lg border border-slate-200 p-2.5 dark:border-zinc-800">
            <input
              type="checkbox"
              checked={aiMode}
              onChange={(e) => setAiMode(e.target.checked)}
              className="mt-0.5"
            />
            <span className="text-slate-700 dark:text-zinc-300">
              <strong className="font-semibold">AI Vision Mode</strong> (uses Gemini/Groq for camera-scanned PDFs; leave unchecked for ~1s native speed)
            </span>
          </label>

          <button
            type="button"
            disabled={busy || !source}
            onClick={handleConvert}
            className="flex w-full items-center justify-center gap-2 rounded-xl bg-indigo-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-indigo-700 disabled:opacity-40"
          >
            <FileType2 className="h-4 w-4" />
            {busy ? 'Extracting DOCX...' : 'Convert PDF to Word'}
          </button>

          {result && (
            <button
              type="button"
              onClick={() =>
                triggerBlobDownload(result.blob, `${sanitizeFileName(source?.file.name || 'Document')}.docx`)
              }
              className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white hover:bg-emerald-700"
            >
              <Download className="h-4 w-4" />
              Download Word (.docx)
            </button>
          )}
        </div>
      }
      preview={
        result ? (
          <div className="space-y-1.5 rounded-lg border border-slate-200 bg-white p-4 text-xs text-slate-800">
            <div className="mb-2 font-semibold text-slate-500">Extracted Text Preview (first 40 lines):</div>
            {result.previewLines.length > 0 ? (
              result.previewLines.map((line, idx) => (
                <p key={idx} className="leading-relaxed">
                  {line}
                </p>
              ))
            ) : (
              <p className="italic text-slate-500">
                No selectable text layer found. Enable &quot;Also embed visual page snapshots&quot; above for scanned PDFs.
              </p>
            )}
          </div>
        ) : (
          <p className="py-16 text-center text-sm text-slate-500">Extracted Word document preview will appear here.</p>
        )
      }
    />
  );
}