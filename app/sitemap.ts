import type { MetadataRoute } from 'next';
import { BRAND, CONVERTER_TOOLS } from '@/lib/tools-registry';
import { getNormalizedBasePath } from '@/lib/route-utils';

export const dynamic = 'force-static';

export default function sitemap(): MetadataRoute.Sitemap {
  const basePath = getNormalizedBasePath();
  const rootUrl = `${BRAND.domain}${basePath}`;
  const lastModified = new Date('2026-12-28T00:00:00.000Z');

  return [
    {
      url: `${rootUrl}/`,
      lastModified,
      changeFrequency: 'weekly',
      priority: 1,
    },
    ...CONVERTER_TOOLS.map((tool) => ({
      url: `${rootUrl}/tools/${tool.slug}/`,
      lastModified,
      changeFrequency: 'monthly' as const,
      priority: 0.9,
    })),
  ];
}