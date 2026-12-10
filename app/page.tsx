import Link from 'next/link';
import { ArrowRight, ShieldCheck, Cpu, HardDriveDownload } from 'lucide-react';
import { CONVERTER_TOOLS } from '@/lib/tools-registry';

export default function HomePage() {
  return (
    <div className="space-y-8">
      <section className="rounded-2xl border border-slate-200 bg-white p-6 shadow-xs dark:border-zinc-800 dark:bg-zinc-900 sm:p-8">
        <div className="inline-flex items-center gap-1.5 rounded-full bg-emerald-50 px-3 py-1 text-xs font-semibold text-emerald-700 dark:bg-emerald-950/60 dark:text-emerald-300">
          <ShieldCheck className="h-3.5 w-3.5" /> Zero Server Uploads • Offline-Ready
        </div>
        <h1 className="mt-3 text-2xl font-bold tracking-tight sm:text-3xl">Sanjay Converter Suite</h1>
        <p className="mt-2 max-w-2xl text-sm text-slate-600 dark:text-zinc-400">
          Private document and image conversion running 100% locally in your browser with bounded canvas memory and magic-byte validation.
        </p>
        <div className="mt-5 grid grid-cols-1 gap-3 text-xs text-slate-600 dark:text-zinc-400 sm:grid-cols-3">
          <div className="rounded-lg bg-slate-50 px-3 py-2 dark:bg-zinc-950/60">Files never leave your device</div>
          <div className="rounded-lg bg-slate-50 px-3 py-2 dark:bg-zinc-950/60">Canvas pixel-area caps prevent crashes</div>
          <div className="rounded-lg bg-slate-50 px-3 py-2 dark:bg-zinc-950/60">All libraries bundled locally</div>
        </div>
      </section>
      <section className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-3">
        {CONVERTER_TOOLS.map((tool) => (
          <Link key={tool.slug} href={`/tools/${tool.slug}`} className="group flex flex-col justify-between rounded-xl border border-slate-200 bg-white p-5 shadow-xs transition-all hover:border-indigo-400 dark:border-zinc-800 dark:bg-zinc-900">
            <div>
              <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-600 dark:bg-zinc-800 dark:text-zinc-300">{tool.acceptedHint}</span>
              <h2 className={`mt-3 text-base font-bold ${tool.accent}`}>{tool.title}</h2>
              <p className="mt-1.5 text-xs text-slate-600 dark:text-zinc-400">{tool.description}</p>
            </div>
          </Link>
        ))}
      </section>
    </div>
  );
}