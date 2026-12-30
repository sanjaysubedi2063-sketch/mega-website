import Link from 'next/link';
import {
  ArrowRight,
  ChevronDown,
  FileText,
  Layers,
  Lock,
  Maximize2,
  ShieldCheck,
  SlidersHorizontal,
  Zap,
} from 'lucide-react';
import { CONVERTER_TOOLS, type ConverterToolMeta } from '@/lib/tools-registry';
import { QuickDropBar } from '@/components/QuickDropBar';

const CARD_ICONS: Record<ConverterToolMeta['iconKey'], typeof FileText> = {
  'file-text': FileText,
  layers: Layers,
  maximize: Maximize2,
};

const PRINCIPLES = [
  {
    icon: Lock,
    title: 'Runs right in your browser',
    detail:
      'Image Merger and Image Resizer run 100% locally in your browser. Word to PDF defaults to Offline Browser Draft mode with zero uploads, and only sends files to an explicitly configured LibreOffice backend when you choose Server mode.',
  },
  {
    icon: SlidersHorizontal,
    title: 'Full control over output',
    detail:
      'Pick exact page sizes, vertical or horizontal stitching with custom gaps, aspect-ratio locking, and PNG, JPG, or WebP compression before saving.',
  },
  {
    icon: Zap,
    title: 'Zero friction, zero clutter',
    detail:
      'No accounts, no watermarks, and no pop-ups. Drop your file, inspect the live preview, and download the finished result in one click.',
  },
];

const FAQS = [
  {
    q: 'Which file formats does FormaKit support?',
    a: 'Word to PDF accepts standard .docx documents. Image Merger and Image Resizer accept PNG, JPG, WebP, and GIF images, and let you export in PNG, JPG, or WebP.',
  },
  {
    q: 'Are my files uploaded anywhere?',
    a: 'Image Merger, Image Resizer, and Word to PDF Offline Browser Draft mode never upload your files. If you connect and explicitly select the optional Server / Local LibreOffice mode (via Preferences or NEXT_PUBLIC_CONVERTER_API_URL), your .docx is sent only to that configured backend and cleaned up immediately after conversion.',
  },
  {
    q: 'Are there file size limits or watermarks?',
    a: 'There are no account limits or watermarks. Extremely large images are automatically scaled safely within your browser canvas limits so your tab stays fast and responsive.',
  },
  {
    q: 'How do I get the cleanest Word to PDF formatting?',
    a: 'Use Offline Browser Draft mode for most documents, including tables, pictures, charts, equations, text boxes, and Nepali text. If a layout looks different from Word, you can also run the optional LibreOffice Server backend and compare the result.',
  },
  {
    q: 'Can I use these tools on a phone or tablet?',
    a: 'Yes. All three utilities are responsive and work directly inside modern mobile browsers on iOS and Android with no app installation.',
  },
];

export default function HomePage() {
  const homeFaqJsonLd = {
    '@context': 'https://schema.org',
    '@type': 'FAQPage',
    mainEntity: FAQS.map((item) => ({
      '@type': 'Question',
      name: item.q,
      acceptedAnswer: {
        '@type': 'Answer',
        text: item.a,
      },
    })),
  };

  return (
    <div className="space-y-14 sm:space-y-16">
      <script
        type="application/ld+json"
        dangerouslySetInnerHTML={{ __html: JSON.stringify(homeFaqJsonLd) }}
      />
      <div className="space-y-6">
        <section className="relative overflow-hidden rounded-3xl px-4 py-6 text-center sm:px-8 sm:py-8">
          <div aria-hidden="true" className="bg-hero-ambient pointer-events-none absolute inset-0" />
          <div
            aria-hidden="true"
            className="bg-dot-grid pointer-events-none absolute inset-0 [mask-image:radial-gradient(ellipse_at_center,black_28%,transparent_76%)]"
          />

          <div className="relative mx-auto max-w-2xl">
            <h1 className="text-balance text-3xl font-bold tracking-tight text-slate-900 sm:text-4xl lg:text-[2.75rem] lg:leading-[1.12] dark:text-zinc-50">
              Simple tools for everyday files.
            </h1>
            <p className="mx-auto mt-3 max-w-xl text-pretty text-sm leading-relaxed text-slate-600 sm:text-base dark:text-zinc-400">
              Convert Word documents to PDF, stitch photos together, or resize images cleanly &mdash; right from your browser.
            </p>
            <div className="mt-4 inline-flex items-center gap-2 rounded-full border border-slate-200/90 bg-white/90 px-3.5 py-1 text-xs font-medium text-slate-700 shadow-xs backdrop-blur-sm dark:border-zinc-800 dark:bg-zinc-900/90 dark:text-zinc-200">
              <ShieldCheck className="h-3.5 w-3.5 shrink-0 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
              <span>Private by design &middot; No sign-up &middot; Instant downloads</span>
            </div>

            <div className="mt-5">
              <QuickDropBar />
            </div>
          </div>
        </section>

        <section aria-label="Tools" className="grid grid-cols-1 gap-4 md:grid-cols-3">
          {CONVERTER_TOOLS.map((tool) => {
            const Icon = CARD_ICONS[tool.iconKey];
            return (
              <Link
                key={tool.slug}
                href={`/tools/${tool.slug}/`}
                className="group relative flex h-full flex-col justify-between overflow-hidden rounded-2xl border border-slate-200/90 bg-white p-5 shadow-[0_1px_2px_rgba(15,23,42,0.04)] ring-1 ring-inset ring-white/80 transition-all duration-200 hover:-translate-y-0.5 hover:border-slate-300/90 hover:shadow-lg hover:shadow-slate-900/[0.06] focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-800/90 dark:bg-zinc-900/95 dark:ring-white/[0.03] dark:hover:border-zinc-700 dark:hover:shadow-black/40"
              >
                <span
                  aria-hidden="true"
                  className={`pointer-events-none absolute inset-x-0 top-0 h-px bg-gradient-to-r opacity-0 transition-opacity duration-200 group-hover:opacity-100 ${tool.glowClasses}`}
                />

                <div>
                  <div className="flex items-start justify-between gap-3">
                    <div
                      className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-xl ring-1 ring-inset ${tool.badgeClasses}`}
                    >
                      <Icon className="h-5 w-5" aria-hidden="true" />
                    </div>
                    <span className="rounded-md border border-slate-200/80 bg-slate-50 px-2 py-0.5 font-mono text-[11px] font-medium text-slate-700 dark:border-zinc-800 dark:bg-zinc-950 dark:text-zinc-300">
                      {tool.acceptedHint}
                    </span>
                  </div>

                  <h2 className="mt-4 text-base font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
                    {tool.title}
                  </h2>
                  <p className="mt-1.5 text-pretty text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
                    {tool.description}
                  </p>
                </div>

                <div className="mt-5 flex items-center justify-between border-t border-slate-100 pt-3.5 text-sm font-medium text-slate-700 transition-colors group-hover:text-indigo-700 dark:border-zinc-800/80 dark:text-zinc-200 dark:group-hover:text-indigo-300">
                  <span>Open tool</span>
                  <span className="flex h-7 w-7 items-center justify-center rounded-full bg-slate-100 text-slate-700 transition-all duration-200 group-hover:translate-x-0.5 group-hover:bg-indigo-600 group-hover:text-white dark:bg-zinc-800 dark:text-zinc-200 dark:group-hover:bg-indigo-500 dark:group-hover:text-white">
                    <ArrowRight className="h-3.5 w-3.5" aria-hidden="true" />
                  </span>
                </div>
              </Link>
            );
          })}
        </section>
      </div>

      <section
        aria-labelledby="how-it-works-heading"
        className="space-y-6 border-t border-slate-200/80 pt-10 dark:border-zinc-800/80"
      >
        <div className="max-w-xl space-y-1">
          <h2
            id="how-it-works-heading"
            className="text-xl font-semibold tracking-tight text-slate-900 dark:text-zinc-50"
          >
            Honest privacy, built for speed
          </h2>
          <p className="text-sm text-slate-600 dark:text-zinc-400">
            What actually happens when you drop a file into FormaKit.
          </p>
        </div>

        <div className="grid grid-cols-1 gap-5 sm:grid-cols-3">
          {PRINCIPLES.map(({ icon: Icon, title, detail }) => (
            <div
              key={title}
              className="rounded-2xl border border-slate-200/80 bg-white/90 p-5 dark:border-zinc-800/80 dark:bg-zinc-900/70"
            >
              <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-slate-100 text-slate-700 dark:bg-zinc-800 dark:text-zinc-200">
                <Icon className="h-4 w-4" aria-hidden="true" />
              </div>
              <h3 className="mt-3.5 text-sm font-semibold text-slate-900 dark:text-zinc-100">
                {title}
              </h3>
              <p className="mt-1.5 text-pretty text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
                {detail}
              </p>
            </div>
          ))}
        </div>
      </section>

      <section
        id="faq"
        aria-labelledby="faq-heading"
        className="grid grid-cols-1 gap-8 border-t border-slate-200/80 pt-10 lg:grid-cols-12 dark:border-zinc-800/80"
      >
        <div className="space-y-1.5 lg:col-span-4">
          <h2
            id="faq-heading"
            className="text-xl font-semibold tracking-tight text-slate-900 dark:text-zinc-50"
          >
            Common questions
          </h2>
          <p className="text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
            Quick answers on formats, privacy, quality, and device support.
          </p>
        </div>

        <div className="divide-y divide-slate-200/80 rounded-2xl border border-slate-200/80 bg-white dark:divide-zinc-800/80 dark:border-zinc-800/80 dark:bg-zinc-900/80 lg:col-span-8">
          {FAQS.map((item) => (
            <details key={item.q} className="group">
              <summary className="flex min-h-12 cursor-pointer list-none items-center justify-between gap-4 rounded-xl px-5 py-4 text-sm font-medium text-slate-900 transition-colors hover:text-indigo-700 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-indigo-500 [&::-webkit-details-marker]:hidden dark:text-zinc-100 dark:hover:text-indigo-300">
                <span>{item.q}</span>
                <ChevronDown
                  className="h-4 w-4 shrink-0 text-slate-500 transition-transform duration-200 group-open:rotate-180 dark:text-zinc-400"
                  aria-hidden="true"
                />
              </summary>
              <div className="px-5 pb-4 text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
                {item.a}
              </div>
            </details>
          ))}
        </div>
      </section>
    </div>
  );
}