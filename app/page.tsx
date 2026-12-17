import Link from 'next/link';
import { ArrowRight, FileText, Layers, Maximize2, ShieldCheck } from 'lucide-react';
import { CONVERTER_TOOLS, type ConverterToolMeta } from '@/lib/tools-registry';

const CARD_ICONS: Record<ConverterToolMeta['iconKey'], typeof FileText> = {
  'file-text': FileText,
  layers: Layers,
  maximize: Maximize2,
};

const WORKFLOW_STEPS = [
  {
    step: '01',
    title: 'Drop your file',
    detail: 'Select a Word document or upload one or more images to start right away.',
  },
  {
    step: '02',
    title: 'Adjust your options',
    detail: 'Choose page size, merge layout, or target dimensions and output quality.',
  },
  {
    step: '03',
    title: 'Download cleanly',
    detail: 'Preview the finished result and save it in a single click.',
  },
];

export default function HomePage() {
  return (
    <div className="space-y-14 sm:space-y-16">
      <section className="relative overflow-hidden py-8 text-center sm:py-12">
        <div
          aria-hidden="true"
          className="bg-dot-grid pointer-events-none absolute inset-0 [mask-image:radial-gradient(ellipse_at_center,black_25%,transparent_72%)]"
        />
        <div className="relative mx-auto max-w-2xl">
          <h1 className="text-4xl font-semibold tracking-tight text-slate-900 sm:text-5xl dark:text-zinc-50">
            Simple tools for everyday files.
          </h1>
          <p className="mx-auto mt-4 max-w-xl text-base leading-relaxed text-slate-600 sm:text-lg dark:text-zinc-400">
            Convert Word documents to PDF, combine photos together, or resize images cleanly &mdash; right from your browser.
          </p>
          <div className="mt-6 inline-flex items-center gap-2 rounded-full border border-slate-200/90 bg-white/80 px-3.5 py-1.5 text-xs font-medium text-slate-600 shadow-xs backdrop-blur-sm dark:border-zinc-800 dark:bg-zinc-900/70 dark:text-zinc-400">
            <ShieldCheck className="h-3.5 w-3.5 text-emerald-600 dark:text-emerald-400" />
            <span>Private by design &middot; No sign-up &middot; Instant downloads</span>
          </div>
        </div>
      </section>

      <section aria-label="Tools" className="grid grid-cols-1 gap-5 md:grid-cols-3">
        {CONVERTER_TOOLS.map((tool) => {
          const Icon = CARD_ICONS[tool.iconKey];
          return (
            <Link
              key={tool.slug}
              href={`/tools/${tool.slug}`}
              className="group flex h-full flex-col justify-between rounded-2xl border border-slate-200/90 bg-white p-6 shadow-xs transition-all duration-200 hover:-translate-y-0.5 hover:border-slate-300 hover:shadow-lg hover:shadow-slate-900/[0.04] focus:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-800/90 dark:bg-zinc-900/90 dark:hover:border-zinc-700 dark:hover:shadow-black/30"
            >
              <div>
                <div className="flex items-start justify-between gap-3">
                  <div
                    className={`flex h-11 w-11 shrink-0 items-center justify-center rounded-xl ring-1 ring-inset ${tool.badgeClasses}`}
                  >
                    <Icon className="h-5 w-5" />
                  </div>
                  <span className="rounded-md bg-slate-100 px-2.5 py-1 text-[11px] font-medium tracking-wide text-slate-600 dark:bg-zinc-800 dark:text-zinc-300">
                    {tool.acceptedHint}
                  </span>
                </div>

                <h2 className="mt-5 text-lg font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
                  {tool.title}
                </h2>
                <p className="mt-2 text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
                  {tool.description}
                </p>
              </div>

              <div className="mt-6 flex items-center justify-between border-t border-slate-100 pt-4 text-sm font-medium text-slate-700 transition-colors group-hover:text-indigo-600 dark:border-zinc-800/80 dark:text-zinc-300 dark:group-hover:text-indigo-400">
                <span>Open tool</span>
                <ArrowRight className="h-4 w-4 transition-transform duration-200 group-hover:translate-x-1" />
              </div>
            </Link>
          );
        })}
      </section>

      <section
        aria-label="How it works"
        className="grid grid-cols-1 gap-8 border-t border-slate-200/80 pt-10 sm:grid-cols-3 dark:border-zinc-800/80"
      >
        {WORKFLOW_STEPS.map((item) => (
          <div key={item.step} className="space-y-1.5">
            <div className="text-xs font-semibold tracking-wider text-indigo-600 dark:text-indigo-400">
              {item.step}
            </div>
            <h3 className="text-sm font-semibold text-slate-900 dark:text-zinc-100">{item.title}</h3>
            <p className="text-sm leading-relaxed text-slate-600 dark:text-zinc-400">{item.detail}</p>
          </div>
        ))}
      </section>
    </div>
  );
}