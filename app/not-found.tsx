import Link from 'next/link';
import { ArrowLeft, ArrowRight, FileText, Layers, Maximize2 } from 'lucide-react';
import { CONVERTER_TOOLS, type ConverterToolMeta } from '@/lib/tools-registry';

const TOOL_ICONS: Record<ConverterToolMeta['iconKey'], typeof FileText> = {
  'file-text': FileText,
  layers: Layers,
  maximize: Maximize2,
};

export default function NotFound() {
  return (
    <div className="mx-auto max-w-xl py-10 text-center sm:py-16">
      <div className="inline-flex items-center rounded-full border border-slate-200/90 bg-white px-3 py-1 font-mono text-xs font-medium text-slate-600 shadow-xs dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-400">
        404 &middot; Page not found
      </div>
      <h1 className="mt-4 text-3xl font-bold tracking-tight text-slate-900 dark:text-zinc-50">
        This page doesn&rsquo;t exist.
      </h1>
      <p className="mt-2.5 text-sm leading-relaxed text-slate-600 dark:text-zinc-400">
        The link may be outdated or the route was removed. Head back home or jump straight into one of the three tools below.
      </p>

      <div className="mt-6 flex justify-center">
        <Link
          href="/"
          className="inline-flex items-center gap-2 rounded-xl bg-slate-900 px-4 py-2.5 text-sm font-medium text-white shadow-xs transition-colors hover:bg-slate-800 dark:bg-zinc-100 dark:text-zinc-950 dark:hover:bg-zinc-200"
        >
          <ArrowLeft className="h-4 w-4" />
          Back to FormaKit
        </Link>
      </div>

      <div className="mt-8 grid grid-cols-1 gap-3 text-left sm:grid-cols-3">
        {CONVERTER_TOOLS.map((tool) => {
          const Icon = TOOL_ICONS[tool.iconKey];
          return (
            <Link
              key={tool.slug}
              href={`/tools/${tool.slug}`}
              className="group flex items-center justify-between gap-2 rounded-xl border border-slate-200/90 bg-white px-3.5 py-3 text-sm font-medium text-slate-800 transition-colors hover:border-indigo-300 hover:text-indigo-600 dark:border-zinc-800 dark:bg-zinc-900 dark:text-zinc-200 dark:hover:border-indigo-700 dark:hover:text-indigo-400"
            >
              <span className="flex items-center gap-2">
                <Icon className="h-4 w-4 opacity-75" />
                {tool.title}
              </span>
              <ArrowRight className="h-3.5 w-3.5 opacity-60 transition-transform group-hover:translate-x-0.5" />
            </Link>
          );
        })}
      </div>
    </div>
  );
}