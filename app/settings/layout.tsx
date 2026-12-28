import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'Preferences',
  description:
    'Configure FormaKit appearance, default Word page size, default image export format, and optional local or self-hosted LibreOffice backend connection.',
  alternates: {
    canonical: '/settings/',
  },
  robots: {
    index: false,
    follow: true,
  },
};

export default function SettingsLayout({ children }: { children: React.ReactNode }) {
  return <>{children}</>;
}