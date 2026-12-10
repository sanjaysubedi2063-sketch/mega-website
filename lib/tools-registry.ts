export interface ConverterToolMeta {
  slug: string;
  title: string;
  shortTitle: string;
  description: string;
  category: 'pdf' | 'office' | 'image';
  acceptedHint: string;
  accent: string;
}

export const CONVERTER_TOOLS: ConverterToolMeta[] = [
  {
    slug: 'pdf-to-word',
    title: 'PDF to Word (.docx)',
    shortTitle: 'PDF -> Word',
    description: 'Reconstructs editable paragraphs, tables, TOC dot-leaders, superscripts, code blocks, and figures.',
    category: 'office',
    acceptedHint: 'PDF (.pdf)',
    accent: 'text-indigo-600 dark:text-indigo-400',
  },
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
    slug: 'powerpoint-to-pdf',
    title: 'PowerPoint (.pptx) to PDF',
    shortTitle: 'PPTX -> PDF',
    description: 'Preserves true presentation slide order, tables, embedded slide media, and Unicode text.',
    category: 'office',
    acceptedHint: 'PowerPoint (.pptx)',
    accent: 'text-orange-600 dark:text-orange-400',
  },
  {
    slug: 'pdf-to-powerpoint',
    title: 'PDF to PowerPoint (.pptx)',
    shortTitle: 'PDF -> PPTX',
    description: 'Renders PDF pages into crisp slides with adaptive aspect ratio and balanced compression.',
    category: 'pdf',
    acceptedHint: 'PDF (.pdf)',
    accent: 'text-rose-600 dark:text-rose-400',
  },
  {
    slug: 'pdf-to-images',
    title: 'PDF to Images',
    shortTitle: 'PDF -> Images',
    description: 'Exports PDF pages as PNG, JPG, or WebP with single-click ZIP archive download.',
    category: 'pdf',
    acceptedHint: 'PDF (.pdf)',
    accent: 'text-emerald-600 dark:text-emerald-400',
  },
  {
    slug: 'images-to-pdf',
    title: 'Images to PDF Compiler',
    shortTitle: 'Images -> PDF',
    description: 'Combines ordered photos and scans into a multi-page PDF with auto-orientation and DPI scaling.',
    category: 'image',
    acceptedHint: 'JPG, PNG, WebP, GIF',
    accent: 'text-violet-600 dark:text-violet-400',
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
