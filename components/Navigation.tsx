'use client';

import { useEffect, useState } from 'react';
import Link from 'next/link';
import { usePathname } from 'next/navigation';
import { FileText, Layers, Maximize2, Menu, Moon, Settings, Sun, X } from 'lucide-react';
import { BRAND, CONVERTER_TOOLS, type ConverterToolMeta } from '@/lib/tools-registry';
import { BrandMark } from './BrandMark';

const TOOL_ICONS: Record<ConverterToolMeta['iconKey'], typeof FileText> = {
  'file-text': FileText,
  layers: Layers,
  maximize: Maximize2,
};

function readIsDark(): boolean {
  if (typeof document === 'undefined') return false;
  return document.documentElement.classList.contains('dark');
}

export function Navigation() {
  const pathname = usePathname() || '/';
  const [mobileOpen, setMobileOpen] = useState(false);
  const [mounted, setMounted] = useState(false);
  const [isDark, setIsDark] = useState(false);

  useEffect(() => {
    setMounted(true);
    setIsDark(readIsDark());

    const syncTheme = () => setIsDark(readIsDark());
    window.addEventListener('cv-theme-change', syncTheme);
    window.addEventListener('storage', syncTheme);
    return () => {
      window.removeEventListener('cv-theme-change', syncTheme);
      window.removeEventListener('storage', syncTheme);
    };
  }, []);

  useEffect(() => {
    setMobileOpen(false);
  }, [pathname]);

  const toggleTheme = () => {
    const nextMode = readIsDark() ? 'light' : 'dark';
    const nextDark = nextMode === 'dark';
    localStorage.setItem('cv_theme', nextMode);
    document.documentElement.classList.toggle('dark', nextDark);
    setIsDark(nextDark);
    window.dispatchEvent(new Event('cv-theme-change'));
  };

  const isActive = (href: string) => pathname === href || (href !== '/' && pathname.startsWith(href));

  return (
    <header className="sticky top-0 z-40 border-b border-slate-200/80 bg-white/85 backdrop-blur-md dark:border-zinc-800/80 dark:bg-zinc-950/85">
      <div className="mx-auto flex h-16 max-w-5xl items-center justify-between gap-4 px-4 sm:px-6">
        <Link
          href="/"
          className="flex items-center gap-2.5 rounded-lg focus:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500"
        >
          <BrandMark className="h-8 w-8 shrink-0" />
          <span className="text-[15px] font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
            {BRAND.name}
          </span>
        </Link>

        <nav aria-label="Primary" className="hidden items-center gap-1 md:flex">
          {CONVERTER_TOOLS.map((tool) => {
            const href = `/tools/${tool.slug}`;
            const Icon = TOOL_ICONS[tool.iconKey];
            const active = isActive(href);
            return (
              <Link
                key={tool.slug}
                href={href}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-sm font-medium transition-colors ${
                  active
                    ? 'bg-slate-100 text-slate-900 dark:bg-zinc-800/90 dark:text-zinc-50'
                    : 'text-slate-600 hover:bg-slate-100/80 hover:text-slate-900 dark:text-zinc-400 dark:hover:bg-zinc-900 dark:hover:text-zinc-100'
                }`}
              >
                <Icon className="h-4 w-4 opacity-80" />
                {tool.shortTitle}
              </Link>
            );
          })}
        </nav>

        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={toggleTheme}
            aria-label={mounted && isDark ? 'Switch to light mode' : 'Switch to dark mode'}
            title={mounted && isDark ? 'Switch to light mode' : 'Switch to dark mode'}
            className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200/80 bg-white text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 focus:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-300 dark:hover:bg-zinc-800 dark:hover:text-zinc-50"
          >
            {mounted ? (
              isDark ? <Sun className="h-4 w-4" /> : <Moon className="h-4 w-4" />
            ) : (
              <span className="h-4 w-4" />
            )}
          </button>

          <button
            type="button"
            onClick={() => setMobileOpen((prev) => !prev)}
            aria-label={mobileOpen ? 'Close navigation menu' : 'Open navigation menu'}
            aria-expanded={mobileOpen}
            className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200/80 bg-white text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 focus:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-300 dark:hover:bg-zinc-800 md:hidden"
          >
            {mobileOpen ? <X className="h-4 w-4" /> : <Menu className="h-4 w-4" />}
          </button>
        </div>
      </div>

      {mobileOpen && (
        <nav
          aria-label="Mobile"
          className="border-t border-slate-200/80 bg-white px-4 py-3 dark:border-zinc-800/80 dark:bg-zinc-950 md:hidden"
        >
          <div className="space-y-1">
            {CONVERTER_TOOLS.map((tool) => {
              const href = `/tools/${tool.slug}`;
              const Icon = TOOL_ICONS[tool.iconKey];
              const active = isActive(href);
              return (
                <Link
                  key={tool.slug}
                  href={href}
                  className={`flex items-center gap-3 rounded-xl px-3 py-2.5 transition-colors ${
                    active
                      ? 'bg-slate-100 text-slate-900 dark:bg-zinc-900 dark:text-zinc-50'
                      : 'text-slate-700 hover:bg-slate-50 dark:text-zinc-300 dark:hover:bg-zinc-900/60'
                  }`}
                >
                  <span
                    className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ring-1 ring-inset ${tool.badgeClasses}`}
                  >
                    <Icon className="h-4 w-4" />
                  </span>
                  <span className="min-w-0">
                    <span className="block text-sm font-medium">{tool.title}</span>
                    <span className="block truncate text-xs text-slate-500 dark:text-zinc-400">
                      {tool.acceptedHint}
                    </span>
                  </span>
                </Link>
              );
            })}
          </div>

          <div className="mt-3 border-t border-slate-200/80 pt-2.5 dark:border-zinc-800/80">
            <Link
              href="/settings"
              className={`flex items-center gap-2.5 rounded-lg px-3 py-2 text-sm font-medium transition-colors ${
                isActive('/settings')
                  ? 'bg-slate-100 text-slate-900 dark:bg-zinc-900 dark:text-zinc-50'
                  : 'text-slate-600 hover:bg-slate-50 dark:text-zinc-400 dark:hover:bg-zinc-900/60'
              }`}
            >
              <Settings className="h-4 w-4" />
              Preferences
            </Link>
          </div>
        </nav>
      )}
    </header>
  );
}