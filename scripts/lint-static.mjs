import fs from 'node:fs';
import path from 'node:path';

const ROOT = process.cwd();
const errors = [];

function read(rel) {
  return fs.readFileSync(path.join(ROOT, rel), 'utf8');
}

// 1. Scan frontend sources for banned patterns (:8000 host-guessing, external Google Fonts links)
for (const dir of ['app', 'components', 'lib']) {
  const fullDir = path.join(ROOT, dir);
  const stack = [fullDir];
  while (stack.length > 0) {
    const cur = stack.pop();
    for (const entry of fs.readdirSync(cur, { withFileTypes: true })) {
      const full = path.join(cur, entry.name);
      if (entry.isDirectory()) {
        stack.push(full);
      } else if (/\.(ts|tsx)$/.test(entry.name)) {
        const text = fs.readFileSync(full, 'utf8');
        const rel = path.relative(ROOT, full);
        if (/\$\{.*hostname.*\}:\d+/.test(text) || /location\.hostname.*:8000/.test(text)) {
          errors.push(`${rel}: insecure dynamic :8000 fallback detected`);
        }
        if (/fonts\.googleapis\.com|fonts\.gstatic\.com/.test(text)) {
          errors.push(`${rel}: external Google Fonts link detected (use next/font/google)`);
        }
      }
    }
  }
}

// 2. Ensure backend CORS does not default to wildcard '*'
const backendMain = read('converter-backend/main.py');
if (/os\.getenv\(\s*["']ALLOWED_ORIGINS["']\s*,\s*["']\*["']\s*\)/.test(backendMain)) {
  errors.push('converter-backend/main.py: wildcard CORS default detected');
}

// 3. Ensure package.json & package-lock.json names match
const pkg = JSON.parse(read('package.json'));
const lock = JSON.parse(read('package-lock.json'));
if (pkg.name !== lock.name || (lock.packages?.['']?.name && lock.packages[''].name !== pkg.name)) {
  errors.push(`Package naming mismatch: package.json="${pkg.name}", package-lock.json="${lock.name}"`);
}

// 4. Ensure public/.nojekyll exists for GitHub Pages static export
if (!fs.existsSync(path.join(ROOT, 'public/.nojekyll'))) {
  errors.push('public/.nojekyll is missing');
}

// 5. Ensure stale duplicate static robots.txt / sitemap.xml are absent (managed by app/robots.ts & app/sitemap.ts)
for (const dup of ['robots.txt', 'sitemap.xml', 'public/robots.txt', 'public/sitemap.xml']) {
  if (fs.existsSync(path.join(ROOT, dup))) {
    errors.push(`Stale duplicate SEO file detected: ${dup} (use app/robots.ts and app/sitemap.ts)`);
  }
}

if (errors.length > 0) {
  console.error('Static lint checks failed:');
  for (const e of errors) console.error(`  - ${e}`);
  process.exit(1);
}

console.log('Static lint checks passed (0 issues).');