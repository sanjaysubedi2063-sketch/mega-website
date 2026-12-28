import type { MetadataRoute } from 'next';
import { BRAND } from '@/lib/tools-registry';
import { getNormalizedBasePath } from '@/lib/route-utils';

export const dynamic = 'force-static';

export default function robots(): MetadataRoute.Robots {
  const basePath = getNormalizedBasePath();
  return {
    rules: {
      userAgent: '*',
      allow: '/',
    },
    sitemap: `${BRAND.domain}${basePath}/sitemap.xml`,
  };
}