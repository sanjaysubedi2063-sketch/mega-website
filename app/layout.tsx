import type { Metadata, Viewport } from 'next';
import Link from 'next/link';
import './globals.css';
import { Navigation } from '@/components/Navigation';
import { BrandMark } from '@/components/BrandMark';
import { QuickDropProvider } from '@/components/QuickDropContext';
import { BRAND, CONVERTER_TOOLS } from '@/lib/tools-registry';

const TS = '/';

export const metadata: Metadata = {
  metadataBase: new URL(BRAND.domain),
  applicationName: BRAND.name,
  authors: [{ name: BRAND.author, url: BRAND.domain }],
  creator: BRAND.author,
  publisher: BRAND.name,
  keywords: [
    'FormaKit',
    'Word to PDF',
    'DOCX to PDF online free',
    'Image Merger',
    'Combine images online',
    'Image Resizer',
    'Resize photo to exact pixels',
    'browser file converter',
  ],
  title: {
    default: `${BRAND.name} \u2014 Free Word to PDF, Image Merger & Image Resizer`,
    template: `%s | ${BRAND.name}`,
  },
  description:
    'FormaKit provides local-first browser utilities to merge and resize images offline and convert Word (.docx) files to PDF via Offline Browser Draft or an optional LibreOffice backend.',
  alternates: {
    canonical: '/',
  },
  robots: {
    index: true,
    follow: true,
    googleBot: {
      index: true,
      follow: true,
      'max-image-preview': 'large',
      'max-snippet': -1,
    },
  },
  openGraph: {
    type: 'website',
    locale: 'en_US',
    url: `${BRAND.domain}/`,
    siteName: BRAND.name,
    title: `${BRAND.name} \u2014 Free Word to PDF, Image Merger & Image Resizer`,
    description:
      'Convert Word documents to PDF, stitch photos together, and resize images cleanly right in your browser. Private by design, no sign-up.',
    images: [
      {
        url: '/og-image.png',
        width: 1200,
        height: 630,
        alt: `${BRAND.name} \u2014 Word to PDF, Image Merger & Image Resizer`,
      },
    ],
  },
  twitter: {
    card: 'summary_large_image',
    title: `${BRAND.name} \u2014 Free Word to PDF, Image Merger & Image Resizer`,
    description:
      'Convert Word documents to PDF, stitch photos together, and resize images cleanly right in your browser.',
    images: ['/og-image.png'],
  },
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

const siteGraphJsonLd = {
  '@context': 'https://schema.org',
  '@graph': [
    {
      '@type': 'WebSite',
      '@id': `${BRAND.domain}/#website`,
      name: BRAND.name,
      alternateName: ['FormaKit Tools', 'FormaKit by Sanjay Subedi'],
      url: `${BRAND.domain}/`,
      description:
        'Free browser-based utilities to convert Word (.docx) to PDF, merge images, and resize photos.',
    },
    {
      '@type': 'WebApplication',
      '@id': `${BRAND.domain}/#app`,
      name: BRAND.name,
      url: `${BRAND.domain}/`,
      applicationCategory: 'UtilitiesApplication',
      operatingSystem: 'Any',
      offers: {
        '@type': 'Offer',
        price: '0',
        priceCurrency: 'USD',
      },
      author: {
        '@type': 'Person',
        name: BRAND.author,
        url: `${BRAND.domain}/`,
      },
      featureList: ['Word to PDF (.docx)', 'Image Merger', 'Image Resizer'],
    },
    {
      '@type': 'ItemList',
      name: `${BRAND.name} Tools`,
      itemListElement: CONVERTER_TOOLS.map((tool, index) => ({
        '@type': 'SiteNavigationElement',
        position: index + 1,
        name: tool.title,
        description: tool.description,
        url: `${BRAND.domain}/tools/${tool.slug}${TS}`,
      })),
    },
  ],
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en" suppressHydrationWarning>
      <head>
        <link rel="preconnect" href="https://fonts.googleapis.com" />
        <link rel="preconnect" href="https://fonts.gstatic.com" crossOrigin="anonymous" />
        <link
          href="https://fonts.googleapis.com/css2?family=JetBrains+Mono:wght@400;500;600&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap"
          rel="stylesheet"
        />
        <script dangerouslySetInnerHTML={{ __html: themeInitScript }} />
        <script
          type="application/ld+json"
          dangerouslySetInnerHTML={{ __html: JSON.stringify(siteGraphJsonLd) }}
        />
      </head>
      <body className="flex min-h-screen flex-col font-sans text-slate-900 antialiased dark:text-zinc-100">
        <a
          href="#main-content"
          className="sr-only focus:not-sr-only focus:fixed focus:left-4 focus:top-4 focus:z-50 focus:rounded-lg focus:bg-slate-900 focus:px-4 focus:py-2 focus:text-sm focus:font-medium focus:text-white focus:shadow-lg dark:focus:bg-zinc-100 dark:focus:text-zinc-950"
        >
          Skip to content
        </a>

        <QuickDropProvider>
          <Navigation />
          <main
            id="main-content"
            tabIndex={-1}
            className="mx-auto w-full max-w-5xl flex-1 px-4 py-6 focus:outline-none sm:px-6 sm:py-8"
          >
            {children}
          </main>
        </QuickDropProvider>

        <footer className="mt-10 border-t border-slate-200/80 bg-white/70 dark:border-zinc-800/80 dark:bg-zinc-950/70">
          <div className="mx-auto max-w-5xl px-4 py-9 sm:px-6">
            <div className="grid grid-cols-1 gap-8 sm:grid-cols-12">
              <div className="space-y-2.5 sm:col-span-5">
                <div className="flex items-center gap-2">
                  <BrandMark className="h-6 w-6" />
                  <span className="text-sm font-semibold tracking-tight text-slate-900 dark:text-zinc-100">
                    {BRAND.name}
                  </span>
                </div>
                <p className="max-w-xs text-xs leading-relaxed text-slate-500 dark:text-zinc-400">
                  {BRAND.tagline}. Built by {BRAND.author} for fast, clean everyday file tasks.
                </p>
              </div>

              <div className="space-y-2.5 sm:col-span-4">
                <h2 className="text-xs font-semibold uppercase tracking-wider text-slate-900 dark:text-zinc-200">
                  Tools
                </h2>
                <ul className="space-y-1.5 text-xs text-slate-600 dark:text-zinc-400">
                  {CONVERTER_TOOLS.map((tool) => (
                    <li key={tool.slug}>
                      <Link
                        href={`/tools/${tool.slug}`}
                        className="transition-colors hover:text-slate-900 dark:hover:text-zinc-100"
                      >
                        {tool.title}
                      </Link>
                    </li>
                  ))}
                </ul>
              </div>

              <div className="space-y-2.5 sm:col-span-3">
                <h2 className="text-xs font-semibold uppercase tracking-wider text-slate-900 dark:text-zinc-200">
                  Info
                </h2>
                <ul className="space-y-1.5 text-xs text-slate-600 dark:text-zinc-400">
                  <li>
                    <Link
                      href="/settings"
                      className="transition-colors hover:text-slate-900 dark:hover:text-zinc-100"
                    >
                      Preferences
                    </Link>
                  </li>
                  <li>
                    <Link
                      href="/#faq"
                      className="transition-colors hover:text-slate-900 dark:hover:text-zinc-100"
                    >
                      Common questions
                    </Link>
                  </li>
                  <li className="pt-1 font-mono text-[11px] text-slate-400 dark:text-zinc-500">
                    {BRAND.formatsNote}
                  </li>
                </ul>
              </div>
            </div>

            <div className="mt-8 flex flex-col gap-2 border-t border-slate-200/70 pt-5 text-xs text-slate-400 sm:flex-row sm:items-center sm:justify-between dark:border-zinc-800/70 dark:text-zinc-500">
              <p>
                &copy; {BRAND.year} {BRAND.author}. All rights reserved.
              </p>
              <p>No accounts &middot; No watermarks</p>
            </div>
          </div>
        </footer>
      </body>
    </html>
  );
}