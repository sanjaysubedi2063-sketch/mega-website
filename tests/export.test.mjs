import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

const OUT = path.join(process.cwd(), 'out');

test('static export produces out/ with .nojekyll, worker, robots, sitemap, and trailing-slash routes', () => {
  for (const rel of [
    '.nojekyll',
    'pdf.worker.min.mjs',
    'robots.txt',
    'sitemap.xml',
    'index.html',
    'settings/index.html',
    'tools/word-to-pdf/index.html',
    'tools/image-merge/index.html',
    'tools/image-resizer/index.html',
  ]) {
    assert.equal(fs.existsSync(path.join(OUT, rel)), true, `Expected out/${rel} to exist`);
  }

  const robotsTxt = fs.readFileSync(path.join(OUT, 'robots.txt'), 'utf8');
  assert.match(robotsTxt, /Sitemap:\s*https:\/\/sanjaysubedi\.com\.np\/sitemap\.xml/i);

  const sitemapXml = fs.readFileSync(path.join(OUT, 'sitemap.xml'), 'utf8');
  assert.match(sitemapXml, /<loc>https:\/\/sanjaysubedi\.com\.np\/<\/loc>/);
  assert.match(sitemapXml, /<loc>https:\/\/sanjaysubedi\.com\.np\/tools\/word-to-pdf\/<\/loc>/);
  assert.match(sitemapXml, /<loc>https:\/\/sanjaysubedi\.com\.np\/tools\/image-merge\/<\/loc>/);
  assert.match(sitemapXml, /<loc>https:\/\/sanjaysubedi\.com\.np\/tools\/image-resizer\/<\/loc>/);
});

test('exported HTML has self-hosted next/font assets, trailing-slash canonicals, and offline-draft Word-to-PDF copy', () => {
  const homeHtml = fs.readFileSync(path.join(OUT, 'index.html'), 'utf8');
  assert.doesNotMatch(homeHtml, /fonts\.googleapis\.com|fonts\.gstatic\.com/i);

  const wordHtml = fs.readFileSync(path.join(OUT, 'tools/word-to-pdf/index.html'), 'utf8');
  assert.match(wordHtml, /rel="canonical" href="https:\/\/sanjaysubedi\.com\.np\/tools\/word-to-pdf\/"/);
  assert.match(wordHtml, /Offline Browser Draft/);
  assert.doesNotMatch(wordHtml, /fonts\.googleapis\.com|fonts\.gstatic\.com/i);

  const settingsHtml = fs.readFileSync(path.join(OUT, 'settings/index.html'), 'utf8');
  assert.match(settingsHtml, /rel="canonical" href="https:\/\/sanjaysubedi\.com\.np\/settings\/"/);
});