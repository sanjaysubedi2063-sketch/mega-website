'use client';

import { useEffect, useState } from 'react';
import {
  Activity,
  AlertCircle,
  CheckCircle2,
  Monitor,
  Moon,
  RotateCcw,
  Server,
  Sun,
} from 'lucide-react';
import {
  getConfiguredConverterApiUrl,
  type OfficePageSize,
} from '@/lib/engines/office-server-client';
import {
  DEFAULT_PREFERENCES,
  PREFS_CHANGE_EVENT,
  readPreferences,
  resetAllPreferences,
  resolveEffectiveConverterApiUrl,
  saveConverterApiUrlOverride,
  saveImageFormatPref,
  saveThemeMode,
  saveWordPageSizePref,
  THEME_CHANGE_EVENT,
  type ImageFormatPref,
  type ThemeMode,
} from '@/lib/preferences';

const THEME_OPTIONS: Array<{ id: ThemeMode; label: string; icon: typeof Monitor }> = [
  { id: 'system', label: 'System Default', icon: Monitor },
  { id: 'light', label: 'Light', icon: Sun },
  { id: 'dark', label: 'Dark', icon: Moon },
];

type HealthState =
  | { status: 'idle' }
  | { status: 'testing' }
  | { status: 'ok'; message: string }
  | { status: 'error'; message: string };

export default function SettingsPage() {
  const [theme, setTheme] = useState<ThemeMode>(DEFAULT_PREFERENCES.theme);
  const [wordPageSize, setWordPageSize] = useState<OfficePageSize>(
    DEFAULT_PREFERENCES.defaultWordPageSize,
  );
  const [imageFormat, setImageFormat] = useState<ImageFormatPref>(
    DEFAULT_PREFERENCES.defaultImageFormat,
  );
  const [apiUrlInput, setApiUrlInput] = useState('');
  const [envApiUrl, setEnvApiUrl] = useState<string | null>(null);
  const [health, setHealth] = useState<HealthState>({ status: 'idle' });
  const [notice, setNotice] = useState<string | null>(null);

  useEffect(() => {
    const sync = () => {
      const prefs = readPreferences();
      setTheme(prefs.theme);
      setWordPageSize(prefs.defaultWordPageSize);
      setImageFormat(prefs.defaultImageFormat);
      setApiUrlInput(prefs.converterApiUrlOverride);
      setEnvApiUrl(getConfiguredConverterApiUrl());
    };
    sync();
    window.addEventListener(THEME_CHANGE_EVENT, sync);
    window.addEventListener(PREFS_CHANGE_EVENT, sync);
    window.addEventListener('storage', sync);
    return () => {
      window.removeEventListener(THEME_CHANGE_EVENT, sync);
      window.removeEventListener(PREFS_CHANGE_EVENT, sync);
      window.removeEventListener('storage', sync);
    };
  }, []);

  const handleThemeSelect = (next: ThemeMode) => {
    setTheme(saveThemeMode(next));
    setNotice(null);
  };

  const handleThemeKeyDown = (event: React.KeyboardEvent<HTMLButtonElement>, currentIndex: number) => {
    if (event.key !== 'ArrowRight' && event.key !== 'ArrowLeft') return;
    event.preventDefault();
    const delta = event.key === 'ArrowRight' ? 1 : -1;
    const nextIndex = (currentIndex + delta + THEME_OPTIONS.length) % THEME_OPTIONS.length;
    const nextOption = THEME_OPTIONS[nextIndex];
    handleThemeSelect(nextOption.id);
    const group = event.currentTarget.parentElement;
    const buttons = group?.querySelectorAll<HTMLButtonElement>('[role="radio"]');
    buttons?.[nextIndex]?.focus();
  };

  const handleWordPageSizeChange = (next: OfficePageSize) => {
    setWordPageSize(saveWordPageSizePref(next));
    setNotice('Default Word PDF page size saved.');
  };

  const handleImageFormatChange = (next: ImageFormatPref) => {
    setImageFormat(saveImageFormatPref(next));
    setNotice('Default image export format saved.');
  };

  const handleSaveApiUrl = () => {
    const trimmed = apiUrlInput.trim();
    setHealth({ status: 'idle' });
    if (trimmed && !getConfiguredConverterApiUrl(trimmed)) {
      setNotice(null);
      setHealth({
        status: 'error',
        message:
          'Invalid or insecure URL. Use HTTPS (or http://127.0.0.1 / http://localhost for local development).',
      });
      return;
    }
    const saved = saveConverterApiUrlOverride(trimmed);
    setApiUrlInput(saved);
    setNotice(
      saved
        ? 'Backend URL override saved locally. Word to PDF still defaults to Offline Browser Draft until you select Server mode.'
        : 'Backend URL override cleared.',
    );
  };

  const handleTestHealth = async () => {
    const trimmed = apiUrlInput.trim();
    const resolved = trimmed
      ? { url: getConfiguredConverterApiUrl(trimmed), source: 'override' as const }
      : resolveEffectiveConverterApiUrl('');

    if (!resolved.url) {
      setHealth({
        status: 'error',
        message: trimmed
          ? 'Cannot test: URL must be valid HTTPS (or http://localhost / http://127.0.0.1).'
          : 'No backend URL is configured. Enter a URL above or set NEXT_PUBLIC_CONVERTER_API_URL.',
      });
      return;
    }

    setHealth({ status: 'testing' });
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), 8000);

    try {
      const res = await fetch(`${resolved.url}/health`, {
        method: 'GET',
        signal: controller.signal,
      });
      if (!res.ok) {
        setHealth({
          status: 'error',
          message: `${resolved.url}/health returned HTTP ${res.status}.`,
        });
        return;
      }
      let detail = `Reachable (${resolved.url}/health -> HTTP ${res.status})`;
      try {
        const data = (await res.json()) as { status?: string; libreoffice_available?: boolean };
        if (typeof data.libreoffice_available === 'boolean') {
          detail = data.libreoffice_available
            ? `Healthy: LibreOffice backend ready at ${resolved.url}.`
            : `Connected to ${resolved.url}, but LibreOffice (soffice) is not installed on that server.`;
        } else if (typeof data.status === 'string') {
          detail = `Healthy (${data.status}) at ${resolved.url}.`;
        }
      } catch {
        // Non-JSON 200 OK is still reachable
      }
      setHealth({ status: 'ok', message: detail });
    } catch (err) {
      const isAbort = err instanceof DOMException && err.name === 'AbortError';
      setHealth({
        status: 'error',
        message: isAbort
          ? `Timed out contacting ${resolved.url}/health after 8 seconds.`
          : `Could not reach ${resolved.url}/health (check CORS, HTTPS certificate, or that the server is running).`,
      });
    } finally {
      window.clearTimeout(timer);
    }
  };

  const handleReset = () => {
    const fresh = resetAllPreferences();
    setTheme(fresh.theme);
    setWordPageSize(fresh.defaultWordPageSize);
    setImageFormat(fresh.defaultImageFormat);
    setApiUrlInput(fresh.converterApiUrlOverride);
    setHealth({ status: 'idle' });
    setNotice('All preferences reset to defaults.');
  };

  const trimmedOverride = apiUrlInput.trim();
  const overrideInvalid = Boolean(trimmedOverride && !getConfiguredConverterApiUrl(trimmedOverride));

  return (
    <div className="mx-auto max-w-2xl space-y-6">
      <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
        <div className="space-y-1">
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
            Preferences
          </h1>
          <p className="text-sm text-slate-600 dark:text-zinc-400">
            Stored locally in your browser. Document previews stay on a light surface for accurate inspection.
          </p>
        </div>
        <button
          type="button"
          onClick={handleReset}
          className="inline-flex min-h-9 w-fit items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:bg-zinc-800"
        >
          <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
          Reset to defaults
        </button>
      </div>

      {notice && (
        <div
          role="status"
          aria-live="polite"
          className="flex items-start gap-2 rounded-xl border border-emerald-300 bg-emerald-50 px-4 py-3 text-sm text-emerald-900 dark:border-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-100"
        >
          <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
          <span>{notice}</span>
        </div>
      )}

      <section
        aria-labelledby="appearance-heading"
        className="rounded-2xl border border-slate-200/90 bg-white p-5 shadow-xs sm:p-6 dark:border-zinc-800/90 dark:bg-zinc-900"
      >
        <h2 id="appearance-heading" className="text-sm font-semibold text-slate-900 dark:text-zinc-100">
          Appearance
        </h2>
        <p className="mt-1 text-xs text-slate-600 dark:text-zinc-400">
          Follow your operating system theme or force light or dark mode across FormaKit.
        </p>
        <div
          role="radiogroup"
          aria-labelledby="appearance-heading"
          className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-3"
        >
          {THEME_OPTIONS.map(({ id, label, icon: Icon }, idx) => {
            const selected = theme === id;
            return (
              <button
                key={id}
                type="button"
                role="radio"
                aria-checked={selected}
                tabIndex={selected ? 0 : -1}
                onClick={() => handleThemeSelect(id)}
                onKeyDown={(e) => handleThemeKeyDown(e, idx)}
                className={`flex min-h-11 items-center justify-center gap-2 rounded-xl border px-4 py-3 text-sm font-medium transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 focus-visible:ring-offset-white dark:focus-visible:ring-indigo-400 dark:focus-visible:ring-offset-zinc-900 ${
                  selected
                    ? 'border-indigo-600 bg-indigo-50 text-indigo-800 dark:border-indigo-400 dark:bg-indigo-950/70 dark:text-indigo-200'
                    : 'border-slate-200 text-slate-700 hover:bg-slate-50 dark:border-zinc-700 dark:text-zinc-200 dark:hover:bg-zinc-800/70'
                }`}
              >
                <Icon className="h-4 w-4" aria-hidden="true" />
                {label}
              </button>
            );
          })}
        </div>
      </section>

      <section
        aria-labelledby="defaults-heading"
        className="space-y-4 rounded-2xl border border-slate-200/90 bg-white p-5 shadow-xs sm:p-6 dark:border-zinc-800/90 dark:bg-zinc-900"
      >
        <div>
          <h2 id="defaults-heading" className="text-sm font-semibold text-slate-900 dark:text-zinc-100">
            Tool Defaults
          </h2>
          <p className="mt-1 text-xs text-slate-600 dark:text-zinc-400">
            Pre-selected options when you open Word to PDF, Image Merger, or Image Resizer.
          </p>
        </div>

        <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
          <label className="block space-y-1.5 text-xs">
            <span className="font-medium text-slate-700 dark:text-zinc-300">
              Default Word PDF Page Size
            </span>
            <select
              value={wordPageSize}
              onChange={(e) => handleWordPageSizeChange(e.target.value as OfficePageSize)}
              className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
            >
              <option value="NATIVE">Original Word Page Size</option>
              <option value="A4">A4 (210 x 297 mm)</option>
              <option value="LETTER">US Letter (8.5 x 11 in)</option>
            </select>
          </label>

          <label className="block space-y-1.5 text-xs">
            <span className="font-medium text-slate-700 dark:text-zinc-300">
              Default Image Export Format
            </span>
            <select
              value={imageFormat}
              onChange={(e) => handleImageFormatChange(e.target.value as ImageFormatPref)}
              className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
            >
              <option value="auto">Same as the original picture</option>
              <option value="image/png">PNG (Lossless)</option>
              <option value="image/jpeg">JPEG (Photos)</option>
              <option value="image/webp">WebP (Compact)</option>
            </select>
          </label>
        </div>
      </section>

      <section
        aria-labelledby="backend-heading"
        className="space-y-4 rounded-2xl border border-slate-200/90 bg-white p-5 shadow-xs sm:p-6 dark:border-zinc-800/90 dark:bg-zinc-900"
      >
        <div className="flex items-start gap-2.5">
          <Server className="mt-0.5 h-4 w-4 shrink-0 text-indigo-600 dark:text-indigo-400" aria-hidden="true" />
          <div className="space-y-1">
            <h2 id="backend-heading" className="text-sm font-semibold text-slate-900 dark:text-zinc-100">
              Optional LibreOffice Backend URL
            </h2>
            <p className="text-xs leading-relaxed text-slate-600 dark:text-zinc-400">
              Only needed if you run your own <code className="font-mono">converter-backend</code> for high-fidelity Word to PDF. Word to PDF always defaults to Offline Browser Draft and never uploads files unless you explicitly switch to Server mode.
            </p>
          </div>
        </div>

        {envApiUrl && (
          <p className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-xs text-slate-700 dark:border-zinc-800 dark:bg-zinc-950 dark:text-zinc-300">
            Build-time default configured: <code className="font-mono break-all">{envApiUrl}</code>
          </p>
        )}

        <div className="space-y-2">
          <label htmlFor="backend-url-input" className="block text-xs font-medium text-slate-700 dark:text-zinc-300">
            Backend URL override (HTTPS, or http://127.0.0.1 / http://localhost)
          </label>
          <input
            id="backend-url-input"
            type="url"
            inputMode="url"
            placeholder="https://convert.example.com or http://127.0.0.1:8000"
            value={apiUrlInput}
            onChange={(e) => {
              setApiUrlInput(e.target.value);
              setHealth({ status: 'idle' });
            }}
            aria-invalid={overrideInvalid || undefined}
            className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-xs text-slate-900 placeholder:text-slate-500 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100 dark:placeholder:text-zinc-400"
          />
        </div>

        <div className="flex flex-wrap gap-2">
          <button
            type="button"
            onClick={handleSaveApiUrl}
            className="inline-flex min-h-9 items-center justify-center rounded-lg bg-indigo-600 px-3.5 py-2 text-xs font-semibold text-white transition-colors hover:bg-indigo-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 dark:focus-visible:ring-offset-zinc-900"
          >
            Save URL
          </button>
          <button
            type="button"
            disabled={health.status === 'testing'}
            onClick={handleTestHealth}
            className="inline-flex min-h-9 items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 transition-colors hover:bg-slate-50 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-50 dark:border-zinc-700 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:bg-zinc-800"
          >
            <Activity className="h-3.5 w-3.5" aria-hidden="true" />
            {health.status === 'testing' ? 'Testing /health...' : 'Test /health'}
          </button>
        </div>

        {health.status === 'ok' && (
          <div
            role="status"
            aria-live="polite"
            className="flex items-start gap-2 rounded-xl border border-emerald-300 bg-emerald-50 px-3.5 py-2.5 text-xs text-emerald-900 dark:border-emerald-800 dark:bg-emerald-950/60 dark:text-emerald-100"
          >
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
            <span className="break-words">{health.message}</span>
          </div>
        )}

        {health.status === 'error' && (
          <div
            role="alert"
            aria-live="assertive"
            className="flex items-start gap-2 rounded-xl border border-rose-300 bg-rose-50 px-3.5 py-2.5 text-xs text-rose-900 dark:border-rose-800 dark:bg-rose-950/60 dark:text-rose-100"
          >
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
            <span className="break-words">{health.message}</span>
          </div>
        )}
      </section>
    </div>
  );
}