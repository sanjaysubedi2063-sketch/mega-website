import type { Metadata } from 'next';
import { ToolSeoSection } from '@/components/ToolSeoSection';

const CANONICAL = '/tools/image-merge/';
const DESCRIPTION =
  'Merge multiple photos vertically or horizontally into one crisp image online for free with FormaKit. Supports PNG, JPG, WebP, and GIF with local browser processing.';

export const metadata: Metadata = {
  title: 'Merge Images Online Free — Combine Photos Vertically or Horizontally',
  description: DESCRIPTION,
  keywords: [
    'Image Merger',
    'Merge images online free',
    'Combine photos vertically',
    'Stitch images side by side',
    'FormaKit Image Merger',
    'Join PNG JPG WebP online',
  ],
  alternates: { canonical: CANONICAL },
  openGraph: {
    type: 'website',
    title: 'Merge Images Online Free | FormaKit',
    description: DESCRIPTION,
    url: CANONICAL,
    images: [{ url: '/og-image.png', width: 1200, height: 630, alt: 'FormaKit Image Merger' }],
  },
  twitter: {
    card: 'summary_large_image',
    title: 'Merge Images Online Free | FormaKit',
    description: DESCRIPTION,
    images: ['/og-image.png'],
  },
};

export default function ImageMergeLayout({ children }: { children: React.ReactNode }) {
  return (
    <>
      {children}
      <ToolSeoSection
        currentSlug="image-merge"
        toolName="Image Merger"
        canonicalPath={CANONICAL}
        metaDescription={DESCRIPTION}
        howToHeading="How to merge multiple images into one"
        steps={[
          {
            title: 'Select two or more photos',
            detail: 'Drop PNG, JPG, WebP, or GIF images into the workspace and reorder them in the exact sequence you want.',
          },
          {
            title: 'Choose layout and spacing',
            detail: 'Switch between vertical stacking or horizontal side-by-side stitching, and set gap spacing and background color.',
          },
          {
            title: 'Export in PNG, JPG, or WebP',
            detail: 'Inspect the combined preview and download the finished merged image straight to your device.',
          },
        ]}
        highlightsHeading="Why merge images with FormaKit"
        highlights={[
          'Processes 100% locally in your browser — your photos never leave your device.',
          'Automatically aligns image widths or heights cleanly so stitched edges look sharp.',
          'Customize gap pixels, background fill color, and output format (PNG, JPG, or WebP).',
          'Ideal for combining receipts, before-and-after shots, screenshots, and photo strips.',
        ]}
        featureList={[
          'Vertical and horizontal photo stitching',
          'Drag/button reordering',
          'Custom gap and background fill',
          'PNG, JPG, and WebP export',
        ]}
        faqs={[
          {
            q: 'Can I merge images side by side or top to bottom?',
            a: 'Yes. Choose Vertical mode to stack images top-to-bottom (great for screenshots and documents) or Horizontal mode to place photos side by side.',
          },
          {
            q: 'What happens if my photos have different sizes?',
            a: 'FormaKit automatically aligns widths in vertical mode or heights in horizontal mode so every image lines up cleanly without awkward stretching.',
          },
          {
            q: 'Does Image Merger upload my photos to a server?',
            a: 'No. Merging happens entirely inside your browser on your own device, making it instant and private even for sensitive receipts or IDs.',
          },
          {
            q: 'Which image formats can I upload and download?',
            a: 'You can upload PNG, JPG, WebP, and GIF files and export the combined image as PNG (lossless), JPG, or WebP.',
          },
        ]}
      />
    </>
  );
}