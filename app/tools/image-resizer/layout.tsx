import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'Image Resizer',
  description:
    'Resize images to exact pixel dimensions with ratio lock and quality control. Fast, private photo resizing directly in your browser.',
  alternates: { canonical: '/tools/image-resizer' },
  openGraph: {
    title: 'Image Resizer \u00b7 FormaKit',
    description: 'Resize images to exact pixel dimensions with ratio lock and quality control.',
    url: '/tools/image-resizer',
  },
};

export default function ImageResizerLayout({ children }: { children: React.ReactNode }) {
  return children;
}