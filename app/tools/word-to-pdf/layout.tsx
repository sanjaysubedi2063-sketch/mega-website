import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'Word to PDF',
  description:
    'Convert .docx files into print-ready PDFs with layout, tables, and images intact. Private, browser-based conversion with instant download.',
  alternates: { canonical: '/tools/word-to-pdf' },
  openGraph: {
    title: 'Word to PDF \u00b7 FormaKit',
    description: 'Convert .docx files into print-ready PDFs with layout, tables, and images intact.',
    url: '/tools/word-to-pdf',
  },
};

export default function WordToPdfLayout({ children }: { children: React.ReactNode }) {
  return children;
}