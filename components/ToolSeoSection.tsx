import Link from 'next/link';
import { ArrowRight, CheckCircle2, ChevronDown, FileText, Layers, Maximize2 } from 'lucide-react';
import { BRAND, CONVERTER_TOOLS, type ConverterToolMeta } from '@/lib/tools-registry';

const TOOL_ICONS: Record<ConverterToolMeta['iconKey'], typeof FileText> = {
  'file-text': FileText,
  layers: Layers,
  maximize: Maximize2,
};

export interface ToolFaqItem {
  q: string;
  a: string;
}

export interface ToolSeoSectionProps {
  currentSlug: string;
  toolName: string;
  canonicalPath: string;
  metaDescription: string;
  howToHeading: string;
  steps: Array<{ title: string; detail: string }>;
  highlightsHeading: string;
  highlights: string[];
  faqs: ToolFaqItem[];
  featureList: string[];
}

export function ToolSeoSection({
  currentSlug,
  toolName,
  canonicalPath,
  metaDescription,
  howToHeading,
  steps,
  highlightsHeading,
  highlights,
  faqs,
  featureList,
}: ToolSeoSectionProps) {
  const otherTools = CONVERTER_TOOLS.filter((t) => t.slug !== currentSlug);
  const fullUrl = `${BRAND.domain}${canonicalPath}`;

  const structuredData = {
    '@context': 'https://schema.org',
    '@graph': [
      {
        '@type': 'BreadcrumbList',
        itemListElement: [
          {
            '@type': 'ListItem',
            position: 1,
            name: BRAND.name,
            item: `${BRAND.domain}/`,
          },
          {
            '@type': 'ListItem',
            position: 2,
            name: toolName,
            item: fullUrl,
          },
        ],
      },
      {
        '@type': 'WebApplication',
        name: `${toolName} \u2014 ${BRAND.name}`,
        url: fullUrl,
        applicationCategory: 'UtilitiesApplication',
        operatingSystem: 'Any',
        description: metaDescription,
        offers: {
          '@type': 'Offer',
          price: '0',
          priceCurrency: 'USD',
        },
        featureList,
        isPartOf: {
          '@type': 'WebSite',
          name: BRAND.name,
          url: `${BRAND.domain}/`,
        },
      },
      {
        '@type': 'FAQPage',
        mainEntity: faqs.map((item) => ({
          '@type': 'Question',
          name: item.q,
          acceptedAnswer: {
            '@type': 'Answer',
            text: item.a,
          },
        })),
      },
    ],
  };

  return (
    <>
      <script
        type="application/ld+json"
        dangerouslySetInnerHTML={{ __html: JSON.stringify(structuredData) }}
      />

      <aside
        aria-label={`${toolName} guide and details`}
        className="mt-14 space-y-12 border-t border-slate-200/80 pt-10 dark:border-zinc-800/80"
      >
        <section className="space-y-5">
          <h2 className="text-xl font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
            {howToHeading}
          </h2>
          <ol className="grid grid-cols-1 gap-4 sm:grid-cols-3">
            {steps.map((step, idx) => (
              <li
                key={step.title}
                className="rounded-2xl border border-slate-200/80 bg-white/90 p-5 dark:border-zinc-800/80 dark:bg-zinc-900/70"
              >
                <span className="inline-flex h-6 w-6 items-center justify-center rounded-full bg-indigo-50 font-mono text-xs font-semibold text-indigo-700 ring-1 ring-inset ring-indigo-200/80 dark:bg-indigo-950/70 dark:text-indigo-300 dark:ring-indigo-800/70">
                  {idx + 1}
                </span>
                <h3 className="mt-3 text-sm font-semibold text-slate-900 dark:text-zinc-100">
                  {step.title}
                </h3>
                <p className="mt-1.5 text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
                  {step.detail}
                </p>
              </li>
            ))}
          </ol>
        </section>

        <section className="space-y-4">
          <h2 className="text-xl font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
            {highlightsHeading}
          </h2>
          <ul className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            {highlights.map((point) => (
              <li
                key={point}
                className="flex items-start gap-2.5 rounded-xl border border-slate-200/80 bg-white/80 px-4 py-3 text-sm text-slate-700 dark:border-zinc-800/80 dark:bg-zinc-900/60 dark:text-zinc-300"
              >
                <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" aria-hidden="true" />
                <span>{point}</span>
              </li>
            ))}
          </ul>
        </section>

        <section className="space-y-4">
          <h2 className="text-xl font-semibold tracking-tight text-slate-900 dark:text-zinc-50">
            {toolName} FAQ
          </h2>
          <div className="divide-y divide-slate-200/80 rounded-2xl border border-slate-200/80 bg-white dark:divide-zinc-800/80 dark:border-zinc-800/80 dark:bg-zinc-900/80">
            {faqs.map((item) => (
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

        <section className="space-y-4">
          <div className="flex items-center justify-between gap-4">
            <h2 className="text-base font-semibold tracking-tight text-slate-900 dark:text-zinc-100">
              More {BRAND.name} utilities
            </h2>
            <Link
              href="/"
              className="inline-flex min-h-7 items-center rounded px-1 text-xs font-medium text-indigo-700 hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:text-indigo-300"
            >
              All tools &rarr;
            </Link>
          </div>
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            {otherTools.map((tool) => {
              const Icon = TOOL_ICONS[tool.iconKey];
              return (
                <Link
                  key={tool.slug}
                  href={`/tools/${tool.slug}/`}
                  className="group flex items-center justify-between gap-4 rounded-2xl border border-slate-200/90 bg-white p-4 transition-all hover:border-slate-300 hover:shadow-sm focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 dark:border-zinc-800/90 dark:bg-zinc-900 dark:hover:border-zinc-700"
                >
                  <div className="flex min-w-0 items-center gap-3.5">
                    <span
                      className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-xl ring-1 ring-inset ${tool.badgeClasses}`}
                    >
                      <Icon className="h-5 w-5" aria-hidden="true" />
                    </span>
                    <div className="min-w-0">
                      <div className="text-sm font-semibold text-slate-900 dark:text-zinc-100">
                        {tool.title}
                      </div>
                      <p className="truncate text-xs text-slate-600 dark:text-zinc-400">
                        {tool.description}
                      </p>
                    </div>
                  </div>
                  <ArrowRight
                    className="h-4 w-4 shrink-0 text-slate-500 transition-transform group-hover:translate-x-0.5 group-hover:text-indigo-700 dark:text-zinc-400 dark:group-hover:text-indigo-300"
                    aria-hidden="true"
                  />
                </Link>
              );
            })}
          </div>
        </section>
      </aside>
    </>
  );
}