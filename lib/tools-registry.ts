export interface ConverterToolMeta {
  slug: string;
  title: string;
  shortTitle: string;
  description: string;
  category: 'office' | 'image';
  acceptedHint: string;
  iconKey: 'file-text' | 'layers' | 'maximize';
  badgeClasses: string;
  glowClasses: string;
}

export const BRAND = {
  name: 'FormaKit',
  domain: 'https://sanjaysubedi.com.np',
  tagline: 'Private, browser-based utilities',
  author: 'Sanjay Subedi',
  year: 2026,
  formatsNote: 'DOCX \u00b7 PNG \u00b7 JPG \u00b7 WebP \u00b7 GIF',
} as const;

export const CONVERTER_TOOLS: ConverterToolMeta[] = [
  {
    slug: 'word-to-pdf',
    title: 'Word to PDF',
    shortTitle: 'Word to PDF',
    description: 'Convert .docx files into print-ready PDFs with layout, tables, and images intact.',
    category: 'office',
    acceptedHint: 'DOCX',
    iconKey: 'file-text',
    badgeClasses:
      'bg-blue-50 text-blue-600 ring-blue-200/80 dark:bg-blue-950/55 dark:text-blue-400 dark:ring-blue-800/60',
    glowClasses: 'from-blue-500/0 via-blue-500/35 to-indigo-500/0',
  },
  {
    slug: 'image-merge',
    title: 'Image Merger',
    shortTitle: 'Image Merger',
    description: 'Stitch multiple photos vertically or horizontally into a single crisp image.',
    category: 'image',
    acceptedHint: 'PNG \u00b7 JPG \u00b7 WebP \u00b7 GIF',
    iconKey: 'layers',
    badgeClasses:
      'bg-emerald-50 text-emerald-600 ring-emerald-200/80 dark:bg-emerald-950/55 dark:text-emerald-400 dark:ring-emerald-800/60',
    glowClasses: 'from-emerald-500/0 via-emerald-500/35 to-teal-500/0',
  },
  {
    slug: 'image-resizer',
    title: 'Image Resizer',
    shortTitle: 'Image Resizer',
    description: 'Resize images to exact pixel dimensions with ratio lock and quality control.',
    category: 'image',
    acceptedHint: 'PNG \u00b7 JPG \u00b7 WebP \u00b7 GIF',
    iconKey: 'maximize',
    badgeClasses:
      'bg-amber-50 text-amber-600 ring-amber-200/80 dark:bg-amber-950/55 dark:text-amber-400 dark:ring-amber-800/60',
    glowClasses: 'from-amber-500/0 via-amber-500/35 to-orange-500/0',
  },
];