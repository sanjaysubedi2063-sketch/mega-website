export interface ConverterToolMeta {
  slug: string;
  title: string;
  shortTitle: string;
  description: string;
  category: 'office' | 'image';
  acceptedHint: string;
  accent: string;
}

export const CONVERTER_TOOLS: ConverterToolMeta[] = [
  {
    slug: 'word-to-pdf',
    title: 'Word (.docx) to PDF',
    shortTitle: 'Word -> PDF',
    description: 'Converts structured DOCX headings, nested formatting, lists, tables, and embedded images into PDF.',
    category: 'office',
    acceptedHint: 'Word (.docx)',
    accent: 'text-blue-600 dark:text-blue-400',
  },
  {
    slug: 'image-merge',
    title: 'Image Attach & Merger',
    shortTitle: 'Merge Images',
    description: 'Stacks or stitches multiple images vertically or horizontally within safe browser canvas budgets.',
    category: 'image',
    acceptedHint: 'JPG, PNG, WebP, GIF',
    accent: 'text-cyan-600 dark:text-cyan-400',
  },
  {
    slug: 'image-resizer',
    title: 'Image Canvas Resizer',
    shortTitle: 'Resize Image',
    description: 'Resizes images with aspect-ratio lock, stepped downscaling, and PNG/JPG/WebP quality controls.',
    category: 'image',
    acceptedHint: 'JPG, PNG, WebP, GIF',
    accent: 'text-amber-600 dark:text-amber-400',
  },
];
