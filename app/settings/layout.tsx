import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'Preferences',
  description: 'Customize light, dark, or system theme preferences for FormaKit.',
  alternates: { canonical: '/settings' },
  robots: { index: false, follow: true },
};

export default function SettingsLayout({ children }: { children: React.ReactNode }) {
  return children;
}