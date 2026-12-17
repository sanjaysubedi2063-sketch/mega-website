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
  const [scrolled, setScrolled] = useState(false);

  useEffect(() => {
    setMounted(true);
    setIsDark(readIsDark());

    const syncTheme = () => setIsDark(readIsDark());
    const onScroll = () => setScrolled(window.scrollY > 8);
    onScroll();

    window.addEventListener('cv-theme-change', syncTheme);
    window.addEventListener('storage', syncTheme);
    window.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      window.removeEventListener('cv-theme-change', syncTheme);
      window.removeEventListener('storage', syncTheme);
      window.removeEventListener('scroll', onScroll);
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
    <header
      className={`sticky top-0 z-40 border-b backdrop-blur-md transition-[background-color,border-color,box-shadow] duration-200 ${
        scrolled
          ? 'border-slate-200/90 bg-white/92 shadow-xs dark:border-zinc-800/90 dark:bg-zinc-950/92 dark:shadow-black/30'
          : 'border-slate-200/70 bg-white/80 dark:border-zinc-800/70 dark:bg-zinc-950/80'
      }`}
    >
      <div className="mx-auto flex h-14 max-w-5xl items-center justify-between gap-4 px-4 sm:px-6 md:grid md:grid-cols-[1fr_auto_1fr]">
        <div className="flex items-center">
          <Link
            href="/"
            className="inline-flex items-center gap-2.5 rounded-lg py-1 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500"
          >
            <BrandMark className="h-7 w-7 shrink-0" />
            <span className="text-[15px] font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
              {BRAND.name}
            </span>
          </Link>
        </div>

        <nav aria-label="Primary" className="hidden items-center justify-center gap-1 md:flex">
          {CONVERTER_TOOLS.map((tool) => {
            const href = `/tools/${tool.slug}`;
            const Icon = TOOL_ICONS[tool.iconKey];
            const active = isActive(href);
            return (
              <Link
                key={tool.slug}
                href={href}
                aria-current={active ? 'page' : undefined}
                className={`inline-flex items-center gap-1.5 rounded-lg px-3 py-1.5 text-sm font-medium transition-colors ${
                  active
                    ? 'bg-slate-900 text-white shadow-xs dark:bg-zinc-100 dark:text-zinc-950'
                    : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900 dark:text-zinc-400 dark:hover:bg-zinc-900 dark:hover:text-zinc-100'
                }`}
              >
                <Icon className={`h-3.5 w-3.5 ${active ? 'opacity-100' : 'opacity-75'}`} />
                {tool.title}
              </Link>
            );
          })}
        </nav>

        <div className="flex items-center justify-end gap-1.5">
          <button
            type="button"
            onClick={toggleTheme}
            aria-label={mounted && isDark ? 'Switch to light mode' : 'Switch to dark mode'}
            title={mounted && isDark ? 'Switch to light mode' : 'Switch to dark mode'}
            className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200/90 bg-white text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-300 dark:hover:bg-zinc-800 dark:hover:text-zinc-50"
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
            aria-controls="mobile-nav-drawer"
            className="inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200/90 bg-white text-slate-600 transition-colors hover:bg-slate-100 hover:text-slate-900 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-300 dark:hover:bg-zinc-800 md:hidden"
          >
            {mobileOpen ? <X className="h-4 w-4" /> : <Menu className="h-4 w-4" />}
          </button>
        </div>
      </div>

      {mobileOpen && (
        <nav
          id="mobile-nav-drawer"
          aria-label="Mobile"
          className="border-t border-slate-200/80 bg-white px-4 py-3 shadow-lg dark:border-zinc-800/80 dark:bg-zinc-950 md:hidden"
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
                  aria-current={active ? 'page' : undefined}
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
                    <span className="block truncate font-mono text-[11px] text-slate-500 dark:text-zinc-400">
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
              aria-current={isActive('/settings') ? 'page' : undefined}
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