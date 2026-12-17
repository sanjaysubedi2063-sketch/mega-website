export function BrandMark({ className = 'h-8 w-8' }: { className?: string }) {
  return (
    <svg
      xmlns="http://www.w3.org/2000/svg"
      viewBox="0 0 32 32"
      fill="none"
      aria-hidden="true"
      className={className}
    >
      <rect width="32" height="32" rx="8" className="fill-slate-900 dark:fill-zinc-100" />
      <rect
        x="7"
        y="7"
        width="12"
        height="14"
        rx="2.5"
        strokeWidth="2"
        className="stroke-slate-400 dark:stroke-zinc-500"
      />
      <rect x="13" y="11" width="12" height="14" rx="2.5" className="fill-indigo-500 dark:fill-indigo-600" />
      <path
        d="M16.5 16.5H21.5M16.5 20H19.5"
        stroke="#FFFFFF"
        strokeWidth="1.8"
        strokeLinecap="round"
      />
    </svg>
  );
}