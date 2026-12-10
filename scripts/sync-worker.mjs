import fs from 'node:fs';
import path from 'node:path';

const candidates = [
  'node_modules/pdfjs-dist/build/pdf.worker.min.mjs',
  'node_modules/pdfjs-dist/build/pdf.worker.min.js'
];

const source = candidates.find(p => fs.existsSync(p));
if (!source) {
  console.warn('[sync-worker] pdf.worker not found yet; will copy after npm install.');
  process.exit(0);
}

fs.mkdirSync('public', { recursive: true });
fs.copyFileSync(source, path.join('public', 'pdf.worker.min.mjs'));
console.log(`[sync-worker] Copied ${source} -> public/pdf.worker.min.mjs`);
