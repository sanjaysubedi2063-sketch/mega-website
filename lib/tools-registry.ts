export interface ConverterToolMeta {
  slug: string;
  title: string;
  shortTitle: string;
  description: string;
  category: 'office' | 'image';
  acceptedHint: string;
  iconKey: 'file-text' | 'layers' | 'maximize';
  badgeClasses: string;
}

export const BRAND = {
  name: 'Subedi Tools',
  tagline: 'Private, browser-based utilities',
  author: 'Sanjay Subedi',
  formatsNote: 'DOCX \u00b7 PNG \u00b7 JPG \u00b7 WebP \u00b7 GIF',
} as const;

export const CONVERTER_TOOLS: ConverterToolMeta[] = [
  {
    slug: 'word-to-pdf',
    title: 'Word to PDF',
    shortTitle: 'Word to PDF',
    description: 'Turn .docx files into clean, print-ready PDFs with preserved headings, tables, and images.',
    category: 'office',
    acceptedHint: 'DOCX',
    iconKey: 'file-text',
    badgeClasses:
      'bg-blue-50 text-blue-600 ring-blue-200/70 dark:bg-blue-950/50 dark:text-blue-400 dark:ring-blue-800/60',
  },
  {
    slug: 'image-merge',
    title: 'Image Merger',
    shortTitle: 'Merge Images',
    description: 'Combine multiple photos vertically or horizontally into one sharp image.',
    category: 'image',
    acceptedHint: 'PNG \u00b7 JPG \u00b7 WebP \u00b7 GIF',
    iconKey: 'layers',
    badgeClasses:
      'bg-emerald-50 text-emerald-600 ring-emerald-200/70 dark:bg-emerald-950/50 dark:text-emerald-400 dark:ring-emerald-800/60',
  },
  {
    slug: 'image-resizer',
    title: 'Image Resizer',
    shortTitle: 'Resize Image',
    description: 'Resize photos to exact dimensions with aspect-ratio lock and format/quality controls.',
    category: 'image',
    acceptedHint: 'PNG \u00b7 JPG \u00b7 WebP \u00b7 GIF',
    iconKey: 'maximize',
    badgeClasses:
      'bg-amber-50 text-amber-600 ring-amber-200/70 dark:bg-amber-950/50 dark:text-amber-400 dark:ring-amber-800/60',
  },
];