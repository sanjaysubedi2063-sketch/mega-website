import type { Metadata } from 'next';
import { ToolSeoSection } from '@/components/ToolSeoSection';

const CANONICAL = '/tools/word-to-pdf/';
const DESCRIPTION =
  'Convert Word (.docx) files to PDF with FormaKit using Offline Browser Draft mode (zero upload) or an explicitly configured LibreOffice backend for high-fidelity layouts.';

export const metadata: Metadata = {
  title: 'Word to PDF Converter Online Free (DOCX to PDF)',
  description: DESCRIPTION,
  keywords: [
    'Word to PDF',
    'DOCX to PDF',
    'Convert Word to PDF online free',
    'FormaKit Word to PDF',
    'Word to PDF no watermark',
    'browser Word to PDF converter',
  ],
  alternates: { canonical: CANONICAL },
  openGraph: {
    type: 'website',
    title: 'Word to PDF Converter Online Free | FormaKit',
    description: DESCRIPTION,
    url: CANONICAL,
    images: [{ url: '/og-image.png', width: 1200, height: 630, alt: 'FormaKit Word to PDF Converter' }],
  },
  twitter: {
    card: 'summary_large_image',
    title: 'Word to PDF Converter Online Free | FormaKit',
    description: DESCRIPTION,
    images: ['/og-image.png'],
  },
};

export default function WordToPdfLayout({ children }: { children: React.ReactNode }) {
  return (
    <>
      {children}
      <ToolSeoSection
        currentSlug="word-to-pdf"
        toolName="Word to PDF"
        canonicalPath={CANONICAL}
        metaDescription={DESCRIPTION}
        howToHeading="How to convert Word (.docx) to PDF"
        steps={[
          {
            title: 'Upload your .docx file',
            detail: 'Drag and drop a Microsoft Word (.docx) document into the upload box or click to choose one from your device.',
          },
          {
            title: 'Pick your page size',
            detail: 'Keep the original Word document page size, or switch to standard A4 or US Letter formatting.',
          },
          {
            title: 'Preview and download PDF',
            detail: 'Review the paginated PDF preview directly on the page and save your file with one click.',
          },
        ]}
        highlightsHeading="Why convert Word to PDF with FormaKit"
        highlights={[
          'Preserves document headings, paragraphs, bullet lists, tables, and embedded images.',
          'Defaults to Offline Browser Draft mode with zero network uploads, or connects explicitly to your configured LibreOffice backend when selected.',
          'Supports Original Word Page Size, A4, and US Letter output layouts.',
          'Works smoothly across desktop, laptop, tablet, and mobile browsers.',
        ]}
        featureList={[
          'DOCX to PDF conversion',
          'A4, US Letter, and Original page sizes',
          'Live PDF page preview',
          'No watermarks or sign-up',
        ]}
        faqs={[
          {
            q: 'Is FormaKit Word to PDF free to use?',
            a: 'Yes. You can convert .docx documents to PDF as often as you need with no sign-up, daily lockouts, or watermarks.',
          },
          {
            q: 'Which Word file formats are supported?',
            a: 'FormaKit converts modern Microsoft Word .docx files. If you have an older .doc file, open it in Word, LibreOffice, or Google Docs and save it as .docx first.',
          },
          {
            q: 'Are my Word documents kept private?',
            a: 'In Offline Browser Draft mode (the default on static hosting), your document never leaves your browser. Files are only uploaded if you explicitly configure NEXT_PUBLIC_CONVERTER_API_URL and choose Server / Local LibreOffice mode.',
          },
          {
            q: 'Will tables and embedded images appear in the PDF?',
            a: 'Headings, lists, tables, headers and footers, footnotes, pictures, charts, equations, and text boxes are kept in Offline Browser Draft mode. Fonts that are not available here are replaced by similar ones, so line and page breaks can differ slightly from Word.',
          },
        ]}
      />
    </>
  );
}