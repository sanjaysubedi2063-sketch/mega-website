import type { Metadata, Viewport } from 'next';
import Link from 'next/link';
import './globals.css';
import { Navigation } from '@/components/Navigation';
import { BrandMark } from '@/components/BrandMark';
import { BRAND, CONVERTER_TOOLS } from '@/lib/tools-registry';

export const metadata: Metadata = {
  title: {
    default: `${BRAND.name} \u2014 Word to PDF, Image Merger & Resizer`,
    template: `%s \u00b7 ${BRAND.name}`,
  },
  description:
    'Convert Word documents to PDF, merge photos, and resize images cleanly right from your browser. Private by design with no sign-up required.',
};

export const viewport: Viewport = {
  width: 'device-width',
  initialScale: 1,
  themeColor: [
    { media: '(prefers-color-scheme: light)', color: '#f8fafc' },
    { media: '(prefers-color-scheme: dark)', color: '#09090b' },
  ],
};

const themeInitScript = `
(function () {
  try {
    var saved = localStorage.getItem('cv_theme') || 'system';
    var prefersDark = window.matchMedia('(prefers-color-scheme: dark)').matches;
    var isDark = saved === 'dark' || (saved === 'system' && prefersDark);
    document.documentElement.classList.toggle('dark', isDark);
  } catch (e) {}
})();
`;

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en" suppressHydrationWarning>
      <head>
        <script dangerouslySetInnerHTML={{ __html: themeInitScript }} />
      </head>
      <body className="flex min-h-screen flex-col bg-slate-50/70 text-slate-900 antialiased dark:bg-zinc-950 dark:text-zinc-100">
        <Navigation />
        <main className="mx-auto w-full max-w-5xl flex-1 px-4 py-8 sm:px-6 sm:py-12">
          {children}
        </main>
        <footer className="border-t border-slate-200/80 bg-white/60 dark:border-zinc-800/80 dark:bg-zinc-950/60">
          <div className="mx-auto flex max-w-5xl flex-col gap-4 px-4 py-8 sm:flex-row sm:items-center sm:justify-between sm:px-6">
            <div className="space-y-1.5">
              <div className="flex items-center gap-2">
                <BrandMark className="h-5 w-5" />
                <span className="text-sm font-semibold text-slate-900 dark:text-zinc-100">
                  {BRAND.name}
                </span>
              </div>
              <p className="text-xs text-slate-500 dark:text-zinc-400">
                {BRAND.tagline} &middot; Built by {BRAND.author}
              </p>
            </div>

            <div className="flex flex-col gap-2 sm:items-end">
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs font-medium text-slate-600 dark:text-zinc-400">
                {CONVERTER_TOOLS.map((tool) => (
                  <Link
                    key={tool.slug}
                    href={`/tools/${tool.slug}`}
                    className="transition-colors hover:text-slate-900 dark:hover:text-zinc-100"
                  >
                    {tool.title}
                  </Link>
                ))}
                <Link
                  href="/settings"
                  className="transition-colors hover:text-slate-900 dark:hover:text-zinc-100"
                >
                  Preferences
                </Link>
              </div>
              <p className="text-[11px] text-slate-400 dark:text-zinc-500">
                Supported formats: {BRAND.formatsNote}
              </p>
            </div>
          </div>
        </footer>
      </body>
    </html>
  );
}