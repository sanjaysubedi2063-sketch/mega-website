'use client';

import Link from 'next/link';
import { usePathname } from 'next/navigation';
import { Home, FileText, Image as ImageIcon, Presentation, Settings, ShieldCheck } from 'lucide-react';
import { CONVERTER_TOOLS } from '@/lib/tools-registry';

export function Navigation() {
  const pathname = usePathname() || '/';
  const isActive = (href: string) => (href === '/' ? pathname === '/' : pathname.startsWith(href));

  return (
    <>
      <aside className="hidden w-64 shrink-0 border-r border-slate-200 bg-white dark:border-zinc-800 dark:bg-zinc-900 md:flex md:flex-col">
        <div className="border-b border-slate-200 px-5 py-4 dark:border-zinc-800">
          <Link href="/" className="flex items-center gap-2.5">
            <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-indigo-600 font-bold text-white shadow-xs">
              SC
            </div>
            <div>
              <div className="text-sm font-bold tracking-tight">Sanjay Converter</div>
              <div className="flex items-center gap-1 text-[11px] text-emerald-600 dark:text-emerald-400">
                <ShieldCheck className="h-3 w-3" />
                100% Local Browser
              </div>
            </div>
          </Link>
        </div>

        <nav className="flex-1 space-y-1 overflow-y-auto px-3 py-4">
          <Link
            href="/"
            className={`flex items-center gap-2.5 rounded-lg px-3 py-2 text-sm font-medium transition-colors ${
              isActive('/')
                ? 'bg-indigo-50 text-indigo-700 dark:bg-indigo-950/60 dark:text-indigo-300'
                : 'text-slate-600 hover:bg-slate-100 dark:text-zinc-400 dark:hover:bg-zinc-800/70'
            }`}
          >
            <Home className="h-4 w-4" />
            All Tools Hub
          </Link>

          <div className="px-3 pt-3 pb-1 text-[11px] font-semibold uppercase tracking-wider text-slate-400 dark:text-zinc-500">
            Converters
          </div>
          {CONVERTER_TOOLS.map((tool) => {
            const href = `/tools/${tool.slug}`;
            return (
              <Link
                key={tool.slug}
                href={href}
                className={`flex items-center justify-between rounded-lg px-3 py-2 text-sm font-medium transition-colors ${
                  isActive(href)
                    ? 'bg-indigo-50 text-indigo-700 dark:bg-indigo-950/60 dark:text-indigo-300'
                    : 'text-slate-600 hover:bg-slate-100 dark:text-zinc-400 dark:hover:bg-zinc-800/70'
                }`}
              >
                <span className="truncate">{tool.shortTitle}</span>
              </Link>
            );
          })}
        </nav>

        <div className="border-t border-slate-200 p-3 dark:border-zinc-800">
          <Link
            href="/settings"
            className={`flex items-center gap-2.5 rounded-lg px-3 py-2 text-sm font-medium transition-colors ${
              isActive('/settings')
                ? 'bg-indigo-50 text-indigo-700 dark:bg-indigo-950/60 dark:text-indigo-300'
                : 'text-slate-600 hover:bg-slate-100 dark:text-zinc-400 dark:hover:bg-zinc-800/70'
            }`}
          >
            <Settings className="h-4 w-4" />
            Theme &amp; Preferences
          </Link>
        </div>
      </aside>

      <nav className="fixed inset-x-0 bottom-0 z-40 flex items-center justify-around border-t border-slate-200 bg-white/95 px-2 py-2 backdrop-blur dark:border-zinc-800 dark:bg-zinc-900/95 md:hidden">
        <Link href="/" className={`flex flex-col items-center gap-0.5 rounded-lg px-3 py-1 text-[11px] font-medium ${isActive('/') ? 'text-indigo-600 dark:text-indigo-400' : 'text-slate-500 dark:text-zinc-400'}`}>
          <Home className="h-5 w-5" />Hub
        </Link>
        <Link href="/tools/pdf-to-word" className={`flex flex-col items-center gap-0.5 rounded-lg px-3 py-1 text-[11px] font-medium ${pathname.includes('word') || pathname.includes('pdf-to-images') ? 'text-indigo-600 dark:text-indigo-400' : 'text-slate-500 dark:text-zinc-400'}`}>
          <FileText className="h-5 w-5" />Docs
        </Link>
        <Link href="/tools/powerpoint-to-pdf" className={`flex flex-col items-center gap-0.5 rounded-lg px-3 py-1 text-[11px] font-medium ${pathname.includes('powerpoint') ? 'text-indigo-600 dark:text-indigo-400' : 'text-slate-500 dark:text-zinc-400'}`}>
          <Presentation className="h-5 w-5" />Slides
        </Link>
        <Link href="/tools/images-to-pdf" className={`flex flex-col items-center gap-0.5 rounded-lg px-3 py-1 text-[11px] font-medium ${pathname.includes('image') ? 'text-indigo-600 dark:text-indigo-400' : 'text-slate-500 dark:text-zinc-400'}`}>
          <ImageIcon className="h-5 w-5" />Images
        </Link>
        <Link href="/settings" className={`flex flex-col items-center gap-0.5 rounded-lg px-3 py-1 text-[11px] font-medium ${isActive('/settings') ? 'text-indigo-600 dark:text-indigo-400' : 'text-slate-500 dark:text-zinc-400'}`}>
          <Settings className="h-5 w-5" />Settings
        </Link>
      </nav>
    </>
  );
}
