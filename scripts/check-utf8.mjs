import fs from 'node:fs';
import path from 'node:path';

const ROOT = process.cwd();
const INCLUDE_DIRS = ['app', 'components', 'lib', 'converter-backend', 'scripts', '.github'];
const INCLUDE_ROOT_FILES = ['package.json', 'next.config.ts', 'README.md', '.editorconfig', '.gitignore'];
const EXTS = new Set(['.ts', '.tsx', '.js', '.mjs', '.css', '.py', '.json', '.md', '.yml', '.yaml']);
const IGNORE_DIRS = new Set(['node_modules', '.next', 'out', '.venv', '__pycache__', '.git']);

const MOJIBAKE_TOKENS = [
  '\u00e2\u20ac', // â€
  '\u00ef\u00bb\u00bf', // ï»¿
  '\u00c3\u00a2', // Ã¢
  '\u00c2\u00b7', // Â·
  '\ufffd', // replacement char
];

const decoder = new TextDecoder('utf-8', { fatal: true });
const errors = [];

function walk(dir, out) {
  if (!fs.existsSync(dir)) return;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    if (IGNORE_DIRS.has(entry.name)) continue;
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      walk(full, out);
    } else if (EXTS.has(path.extname(entry.name).toLowerCase()) || entry.name === '.editorconfig' || entry.name === '.gitignore') {
      out.push(full);
    }
  }
}

const files = [];
for (const d of INCLUDE_DIRS) walk(path.join(ROOT, d), files);
for (const f of INCLUDE_ROOT_FILES) {
  const full = path.join(ROOT, f);
  if (fs.existsSync(full)) files.push(full);
}

for (const full of files) {
  const rel = path.relative(ROOT, full);
  const buf = fs.readFileSync(full);

  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    errors.push(`${rel}: contains UTF-8 BOM`);
    continue;
  }

  let text;
  try {
    text = decoder.decode(buf);
  } catch {
    errors.push(`${rel}: invalid UTF-8 byte sequence`);
    continue;
  }

  const lines = text.split(/\r?\n/);
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (rel === path.normalize('scripts/check-utf8.mjs')) continue;
    for (const tok of MOJIBAKE_TOKENS) {
      if (line.includes(tok)) {
        errors.push(`${rel}:${i + 1}: mojibake sequence detected`);
      }
    }
    if (/px \? \$\{/.test(line) || /page\(s\) \?/.test(line)) {
      errors.push(`${rel}:${i + 1}: corrupted '?' separator placeholder`);
    }
  }
}

if (errors.length > 0) {
  console.error('UTF-8 / Encoding check failed:');
  for (const e of errors) console.error(`  - ${e}`);
  process.exit(1);
}

console.log(`UTF-8 check passed across ${files.length} files (0 BOMs, 0 mojibake).`);