'use client';

import { useState } from 'react';

interface NumberFieldProps {
  label: string;
  value: number;
  min: number;
  max: number;
  disabled?: boolean;
  onChange: (value: number) => void;
}

/** A number box that can be emptied while typing. Leaving it empty brings the last number back. */
export function NumberField({ label, value, min, max, disabled, onChange }: NumberFieldProps) {
  const [draft, setDraft] = useState<string | null>(null);
  return (
    <label className="space-y-1">
      <span className="font-medium text-slate-700 dark:text-zinc-300">{label}</span>
      <input
        type="number"
        inputMode="numeric"
        min={min}
        max={max}
        disabled={disabled}
        value={draft ?? String(value)}
        onChange={(e) => {
          setDraft(e.target.value);
          const n = Math.round(Number(e.target.value));
          if (e.target.value.trim() !== '' && Number.isFinite(n) && n >= min) onChange(Math.min(max, n));
        }}
        onBlur={() => setDraft(null)}
        className="min-h-10 w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-slate-900 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-indigo-500 disabled:opacity-50 dark:border-zinc-700 dark:bg-zinc-950 dark:text-zinc-100"
      />
    </label>
  );
}
