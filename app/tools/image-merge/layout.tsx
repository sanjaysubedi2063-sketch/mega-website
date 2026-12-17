import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'Image Merger',
  description:
    'Stitch multiple photos vertically or horizontally into a single crisp image. Runs 100% locally in your browser with PNG, JPG, and WebP export.',
  alternates: { canonical: '/tools/image-merge' },
  openGraph: {
    title: 'Image Merger \u00b7 FormaKit',
    description: 'Stitch multiple photos vertically or horizontally into a single crisp image.',
    url: '/tools/image-merge',
  },
};

export default function ImageMergeLayout({ children }: { children: React.ReactNode }) {
  return children;
}