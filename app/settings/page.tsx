'use client';

import { useEffect, useState } from 'react';
import { Monitor, Moon, Sun } from 'lucide-react';

type ThemeMode = 'system' | 'light' | 'dark';

export default function SettingsPage() {
  const [theme, setTheme] = useState<ThemeMode>('system');

  useEffect(() => {
    const read = () => setTheme((localStorage.getItem('cv_theme') as ThemeMode) || 'system');
    read();
    window.addEventListener('cv-theme-change', read);
    window.addEventListener('storage', read);
    return () => {
      window.removeEventListener('cv-theme-change', read);
      window.removeEventListener('storage', read);
    };
  }, []);

  const applyTheme = (next: ThemeMode) => {
    setTheme(next);
    localStorage.setItem('cv_theme', next);
    const prefersDark = window.matchMedia('(prefers-color-scheme: dark)').matches;
    const isDark = next === 'dark' || (next === 'system' && prefersDark);
    document.documentElement.classList.toggle('dark', isDark);
    window.dispatchEvent(new Event('cv-theme-change'));
  };

  const options: Array<{ id: ThemeMode; label: string; icon: typeof Monitor }> = [
    { id: 'system', label: 'System Default', icon: Monitor },
    { id: 'light', label: 'Light', icon: Sun },
    { id: 'dark', label: 'Dark', icon: Moon },
  ];

  return (
    <div className="mx-auto max-w-2xl space-y-6">
      <div className="space-y-1">
        <h1 className="text-2xl font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
          Preferences
        </h1>
        <p className="text-sm text-slate-600 dark:text-zinc-400">
          Choose how Subedi Tools looks on your device. Document previews stay on a light background for clarity.
        </p>
      </div>

      <section className="rounded-2xl border border-slate-200/90 bg-white p-6 shadow-xs dark:border-zinc-800/90 dark:bg-zinc-900">
        <h2 className="text-sm font-semibold text-slate-900 dark:text-zinc-100">Appearance</h2>
        <div className="mt-4 grid grid-cols-1 gap-3 sm:grid-cols-3">
          {options.map(({ id, label, icon: Icon }) => (
            <button
              key={id}
              type="button"
              onClick={() => applyTheme(id)}
              className={`flex items-center justify-center gap-2 rounded-xl border px-4 py-3 text-sm font-medium transition-colors ${
                theme === id
                  ? 'border-indigo-600 bg-indigo-50 text-indigo-700 dark:border-indigo-500 dark:bg-indigo-950/60 dark:text-indigo-300'
                  : 'border-slate-200 text-slate-700 hover:bg-slate-50 dark:border-zinc-800 dark:text-zinc-300 dark:hover:bg-zinc-800/60'
              }`}
            >
              <Icon className="h-4 w-4" />
              {label}
            </button>
          ))}
        </div>
      </section>
    </div>
  );
}