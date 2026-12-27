import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

const OUT = path.join(process.cwd(), 'out');

test('static export produces out/ with .nojekyll, worker, sitemap, and trailing-slash routes', () => {
  assert.equal(fs.existsSync(OUT), true, 'out/ directory must exist (run npm run build first)');

  const requiredFiles = [
    '.nojekyll',
    'index.html',
    'robots.txt',
    'sitemap.xml',
    'pdf.worker.min.mjs',
    'tools/word-to-pdf/index.html',
    'tools/image-merge/index.html',
    'tools/image-resizer/index.html',
    'settings/index.html',
  ];

  for (const rel of requiredFiles) {
    const full = path.join(OUT, rel);
    assert.equal(fs.existsSync(full), true, `Missing exported artifact: out/${rel}`);
  }
});

test('exported HTML has trailing-slash canonicals and honest Word-to-PDF mode copy', () => {
  const homeHtml = fs.readFileSync(path.join(OUT, 'index.html'), 'utf8');
  assert.match(homeHtml, /https:\/\/sanjaysubedi\.com\.np\//);

  const w2pHtml = fs.readFileSync(path.join(OUT, 'tools/word-to-pdf/index.html'), 'utf8');
  assert.match(w2pHtml, /https:\/\/sanjaysubedi\.com\.np\/tools\/word-to-pdf\//);
  assert.match(w2pHtml, /Offline Browser Draft/);
  assert.match(w2pHtml, /Server \/ Local LibreOffice/);
  assert.doesNotMatch(w2pHtml, /location\.hostname.*:8000/);
});