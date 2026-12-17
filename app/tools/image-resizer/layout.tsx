import type { Metadata } from 'next';
import { ToolSeoSection } from '@/components/ToolSeoSection';

const CANONICAL = '/tools/image-resizer/';
const DESCRIPTION =
  'Resize PNG, JPG, WebP, and GIF images to exact pixel dimensions online for free with FormaKit. Includes aspect-ratio lock, fit modes, and quality compression.';

export const metadata: Metadata = {
  title: 'Resize Image Online Free — Exact Pixels & Quality Control',
  description: DESCRIPTION,
  keywords: [
    'Image Resizer',
    'Resize image online free',
    'Resize photo to exact pixels',
    'Change image dimensions',
    'FormaKit Image Resizer',
    'Compress and resize JPG PNG WebP',
  ],
  alternates: { canonical: CANONICAL },
  openGraph: {
    type: 'website',
    title: 'Resize Image Online Free | FormaKit',
    description: DESCRIPTION,
    url: CANONICAL,
    images: [{ url: '/og-image.png', width: 1200, height: 630, alt: 'FormaKit Image Resizer' }],
  },
  twitter: {
    card: 'summary_large_image',
    title: 'Resize Image Online Free | FormaKit',
    description: DESCRIPTION,
    images: ['/og-image.png'],
  },
};

export default function ImageResizerLayout({ children }: { children: React.ReactNode }) {
  return (
    <>
      {children}
      <ToolSeoSection
        currentSlug="image-resizer"
        toolName="Image Resizer"
        canonicalPath={CANONICAL}
        metaDescription={DESCRIPTION}
        howToHeading="How to resize an image to exact dimensions"
        steps={[
          {
            title: 'Load your photo',
            detail: 'Drop a PNG, JPG, WebP, or GIF image into the workspace to view its current width, height, and file size.',
          },
          {
            title: 'Enter target width and height',
            detail: 'Keep aspect-ratio lock enabled to prevent distortion, or unlock it to fit exact custom dimensions.',
          },
          {
            title: 'Pick format, quality, and download',
            detail: 'Export as PNG, JPG, or WebP with your chosen quality slider and download the resized file instantly.',
          },
        ]}
        highlightsHeading="Why resize photos with FormaKit"
        highlights={[
          'Runs 100% inside your browser so private photos are never uploaded to external servers.',
          'High-quality downscaling keeps text, edges, and product photos sharp at smaller dimensions.',
          'Lock aspect ratio automatically or use exact width/height fit modes for forms and social posts.',
          'Convert between PNG, JPG, and WebP while tuning file size and image quality.',
        ]}
        featureList={[
          'Exact pixel width and height resizing',
          'Aspect-ratio lock',
          'PNG, JPG, and WebP conversion',
          'Quality slider compression',
        ]}
        faqs={[
          {
            q: 'How do I resize an image without distorting or stretching it?',
            a: 'Keep the Aspect Ratio Lock enabled. When you enter a new width or height, FormaKit automatically calculates the matching dimension to preserve original proportions.',
          },
          {
            q: 'Can I shrink image file size while resizing?',
            a: 'Yes. Reducing pixel dimensions and exporting as WebP or JPG with a quality setting around 80-85% dramatically cuts file size while keeping photos crisp.',
          },
          {
            q: 'Does resizing keep PNG transparency?',
            a: 'Yes. When your source image has a transparent background and you choose PNG or WebP output, transparency is preserved cleanly.',
          },
          {
            q: 'Are my photos uploaded when I resize them?',
            a: 'Never. All resizing and compression happens locally inside your own browser tab.',
          },
        ]}
      />
    </>
  );
}