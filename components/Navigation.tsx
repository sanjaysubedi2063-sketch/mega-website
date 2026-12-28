'use client';

import { useEffect, useRef, useState } from 'react';
import Link from 'next/link';
import { usePathname } from 'next/navigation';
import { FileText, Layers, Maximize2, Menu, Moon, Settings, Sun, X } from 'lucide-react';
import { BRAND, CONVERTER_TOOLS, type ConverterToolMeta } from '@/lib/tools-registry';
import { isRouteActive } from '@/lib/route-utils';
import { saveThemeMode, THEME_CHANGE_EVENT } from '@/lib/preferences';
import { BrandMark } from './BrandMark';

const TOOL_ICONS: Record<ConverterToolMeta['iconKey'], typeof FileText> = {
  'file-text': FileText,
  layers: Layers,
  maximize: Maximize2,
};

const FOCUS_RING =
  'focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 focus-visible:ring-offset-2 focus-visible:ring-offset-white dark:focus-visible:ring-indigo-400 dark:focus-visible:ring-offset-zinc-950';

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

  const menuButtonRef = useRef<HTMLButtonElement | null>(null);
  const drawerRef = useRef<HTMLElement | null>(null);

  useEffect(() => {
    setMounted(true);
    setIsDark(readIsDark());

    const syncTheme = () => setIsDark(readIsDark());
    const onScroll = () => setScrolled(window.scrollY > 8);
    onScroll();

    window.addEventListener(THEME_CHANGE_EVENT, syncTheme);
    window.addEventListener('storage', syncTheme);
    window.addEventListener('scroll', onScroll, { passive: true });
    return () => {
      window.removeEventListener(THEME_CHANGE_EVENT, syncTheme);
      window.removeEventListener('storage', syncTheme);
      window.removeEventListener('scroll', onScroll);
    };
  }, []);

  useEffect(() => {
    setMobileOpen(false);
  }, [pathname]);

  useEffect(() => {
    if (!mobileOpen) return;

    const firstLink = drawerRef.current?.querySelector<HTMLAnchorElement>('a[href]');
    firstLink?.focus();

    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        setMobileOpen(false);
        menuButtonRef.current?.focus();
      }
    };

    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [mobileOpen]);

  const toggleTheme = () => {
    const nextMode = readIsDark() ? 'light' : 'dark';
    saveThemeMode(nextMode);
    setIsDark(nextMode === 'dark');
  };

  const settingsActive = isRouteActive(pathname, '/settings');

  return (
    <header
      className={`sticky top-0 z-40 border-b backdrop-blur-md transition-[background-color,border-color,box-shadow] duration-200 ${
        scrolled
          ? 'border-slate-200/90 bg-white/95 shadow-xs dark:border-zinc-800/90 dark:bg-zinc-950/95 dark:shadow-black/30'
          : 'border-slate-200/80 bg-white/85 dark:border-zinc-800/80 dark:bg-zinc-950/85'
      }`}
    >
      <div className="mx-auto flex h-14 max-w-5xl items-center justify-between gap-3 px-4 sm:px-6 md:grid md:grid-cols-[1fr_auto_1fr]">
        <div className="flex min-w-0 items-center">
          <Link
            href="/"
            className={`inline-flex min-h-9 items-center gap-2.5 rounded-lg px-1 py-1 ${FOCUS_RING}`}
          >
            <BrandMark className="h-7 w-7 shrink-0" />
            <span className="truncate text-[15px] font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
              {BRAND.name}
            </span>
          </Link>
        </div>

        <nav aria-label="Primary" className="hidden items-center justify-center gap-1 md:flex">
          {CONVERTER_TOOLS.map((tool) => {
            const href = `/tools/${tool.slug}/`;
            const Icon = TOOL_ICONS[tool.iconKey];
            const active = isRouteActive(pathname, href);
            return (
              <Link
                key={tool.slug}
                href={href}
                aria-current={active ? 'page' : undefined}
                className={`inline-flex min-h-9 items-center gap-1.5 rounded-lg px-3 py-1.5 text-sm font-medium transition-colors ${FOCUS_RING} ${
                  active
                    ? 'bg-slate-900 text-white shadow-xs dark:bg-zinc-100 dark:text-zinc-950'
                    : 'text-slate-700 hover:bg-slate-100 hover:text-slate-950 dark:text-zinc-300 dark:hover:bg-zinc-900 dark:hover:text-zinc-50'
                }`}
              >
                <Icon className={`h-3.5 w-3.5 ${active ? 'opacity-100' : 'opacity-80'}`} aria-hidden="true" />
                {tool.title}
              </Link>
            );
          })}
        </nav>

        <div className="flex items-center justify-end gap-1.5">
          <Link
            href="/settings/"
            aria-current={settingsActive ? 'page' : undefined}
            aria-label="Preferences"
            title="Preferences"
            className={`hidden h-9 items-center gap-1.5 rounded-lg border px-2.5 text-xs font-medium transition-colors md:inline-flex ${FOCUS_RING} ${
              settingsActive
                ? 'border-indigo-500 bg-indigo-50 text-indigo-800 dark:border-indigo-400 dark:bg-indigo-950/70 dark:text-indigo-200'
                : 'border-slate-200/90 bg-white text-slate-700 hover:bg-slate-100 hover:text-slate-950 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-300 dark:hover:bg-zinc-800 dark:hover:text-zinc-50'
            }`}
          >
            <Settings className="h-4 w-4 shrink-0" aria-hidden="true" />
            <span className="hidden lg:inline">Preferences</span>
          </Link>

          <button
            type="button"
            onClick={toggleTheme}
            aria-label={mounted && isDark ? 'Switch to light mode' : 'Switch to dark mode'}
            title={mounted && isDark ? 'Switch to light mode' : 'Switch to dark mode'}
            className={`inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200/90 bg-white text-slate-700 transition-colors hover:bg-slate-100 hover:text-slate-950 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:bg-zinc-800 dark:hover:text-zinc-50 ${FOCUS_RING}`}
          >
            {mounted ? (
              isDark ? <Sun className="h-4 w-4" aria-hidden="true" /> : <Moon className="h-4 w-4" aria-hidden="true" />
            ) : (
              <span className="h-4 w-4" aria-hidden="true" />
            )}
          </button>

          <button
            ref={menuButtonRef}
            type="button"
            onClick={() => setMobileOpen((prev) => !prev)}
            aria-label={mobileOpen ? 'Close navigation menu' : 'Open navigation menu'}
            aria-expanded={mobileOpen}
            aria-controls="mobile-nav-drawer"
            className={`inline-flex h-9 w-9 items-center justify-center rounded-lg border border-slate-200/90 bg-white text-slate-700 transition-colors hover:bg-slate-100 hover:text-slate-950 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:bg-zinc-800 dark:hover:text-zinc-50 md:hidden ${FOCUS_RING}`}
          >
            {mobileOpen ? <X className="h-4 w-4" aria-hidden="true" /> : <Menu className="h-4 w-4" aria-hidden="true" />}
          </button>
        </div>
      </div>

      {mobileOpen && (
        <nav
          ref={drawerRef}
          id="mobile-nav-drawer"
          aria-label="Mobile"
          className="border-t border-slate-200/80 bg-white px-4 py-3 shadow-lg dark:border-zinc-800/80 dark:bg-zinc-950 md:hidden"
        >
          <div className="space-y-1">
            {CONVERTER_TOOLS.map((tool) => {
              const href = `/tools/${tool.slug}/`;
              const Icon = TOOL_ICONS[tool.iconKey];
              const active = isRouteActive(pathname, href);
              return (
                <Link
                  key={tool.slug}
                  href={href}
                  aria-current={active ? 'page' : undefined}
                  className={`flex min-h-11 items-center gap-3 rounded-xl px-3 py-2.5 transition-colors ${FOCUS_RING} ${
                    active
                      ? 'bg-slate-100 text-slate-950 dark:bg-zinc-900 dark:text-zinc-50'
                      : 'text-slate-700 hover:bg-slate-50 dark:text-zinc-300 dark:hover:bg-zinc-900/60'
                  }`}
                >
                  <span
                    className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg ring-1 ring-inset ${tool.badgeClasses}`}
                  >
                    <Icon className="h-4 w-4" aria-hidden="true" />
                  </span>
                  <span className="min-w-0">
                    <span className="block text-sm font-medium">{tool.title}</span>
                    <span className="block truncate font-mono text-[11px] text-slate-600 dark:text-zinc-400">
                      {tool.acceptedHint}
                    </span>
                  </span>
                </Link>
              );
            })}
          </div>

          <div className="mt-3 border-t border-slate-200/80 pt-2.5 dark:border-zinc-800/80">
            <Link
              href="/settings/"
              aria-current={settingsActive ? 'page' : undefined}
              className={`flex min-h-10 items-center gap-2.5 rounded-lg px-3 py-2 text-sm font-medium transition-colors ${FOCUS_RING} ${
                settingsActive
                  ? 'bg-slate-100 text-slate-950 dark:bg-zinc-900 dark:text-zinc-50'
                  : 'text-slate-700 hover:bg-slate-50 dark:text-zinc-300 dark:hover:bg-zinc-900/60'
              }`}
            >
              <Settings className="h-4 w-4" aria-hidden="true" />
              Preferences
            </Link>
          </div>
        </nav>
      )}
    </header>
  );
}