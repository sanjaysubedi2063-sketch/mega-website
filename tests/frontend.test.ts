import test from 'node:test';
import assert from 'node:assert/strict';
import {
  formatBytes,
  sanitizeFileName,
  sniffMagicBytes,
  validateUploadedFile,
} from '../lib/file-sniffer';
import { UrlPool } from '../lib/url-pool';
import { sanitizeXmlText } from '../lib/sanitize';
import {
  convertDocxViaServer,
  getConfiguredConverterApiUrl,
  isServerConversionConfigured,
} from '../lib/engines/office-server-client';

function makeFile(bytes: Uint8Array, name: string, type = ''): File {
  return new File([Buffer.from(bytes)], name, { type });
}

test('sniffMagicBytes and validateUploadedFile enforce OOXML, PDF, and image magic bytes', async () => {
  const docxFile = makeFile(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00]), 'report.docx');
  assert.equal(await sniffMagicBytes(docxFile), 'zip');
  assert.equal((await validateUploadedFile(docxFile, 'docx')).ok, true);

  const fakeDocx = makeFile(new TextEncoder().encode('hello world'), 'fake.docx');
  const fakeRes = await validateUploadedFile(fakeDocx, 'docx');
  assert.equal(fakeRes.ok, false);

  const legacyDoc = makeFile(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1]), 'old.doc');
  const legacyRes = await validateUploadedFile(legacyDoc, 'docx');
  assert.equal(legacyRes.ok, false);
  assert.match(legacyRes.error || '', /Legacy binary \.doc/i);

  const emptyDocx = makeFile(new Uint8Array([]), 'empty.docx');
  assert.equal((await validateUploadedFile(emptyDocx, 'docx')).ok, false);

  const pngFile = makeFile(new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), 'photo.png', 'image/png');
  assert.equal((await validateUploadedFile(pngFile, 'image')).ok, true);

  const pdfFile = makeFile(new TextEncoder().encode('%PDF-1.7\n'), 'doc.pdf', 'application/pdf');
  assert.equal((await validateUploadedFile(pdfFile, 'pdf')).ok, true);
});

test('formatBytes and sanitizeFileName handle edge cases safely', () => {
  assert.equal(formatBytes(0), '0 B');
  assert.equal(formatBytes(1024), '1.00 KB');
  assert.equal(sanitizeFileName('My:Bad/Report?.docx'), 'My_Bad_Report_');
  assert.equal(sanitizeFileName('...', 'Fallback'), 'Fallback');
});

test('UrlPool tracks and revokes all created object URLs cleanly', () => {
  const origCreate = URL.createObjectURL;
  const origRevoke = URL.revokeObjectURL;
  let seq = 0;
  const revoked: string[] = [];

  URL.createObjectURL = () => `blob:test-${++seq}`;
  URL.revokeObjectURL = (u: string) => {
    revoked.push(u);
  };

  try {
    const pool = new UrlPool();
    const u1 = pool.create(new Blob(['a']));
    const u2 = pool.create(new Blob(['b']));
    const u3 = pool.create(new Blob(['c']));

    pool.revoke(u2);
    assert.deepEqual(revoked, [u2]);

    pool.revokeAll();
    assert.deepEqual(revoked, [u2, u1, u3]);

    pool.revokeAll();
    assert.equal(revoked.length, 3);
  } finally {
    URL.createObjectURL = origCreate;
    URL.revokeObjectURL = origRevoke;
  }
});

test('sanitizeXmlText strips control bytes and unpaired surrogates', () => {
  assert.equal(sanitizeXmlText('Hello\u0000\u0007World\uD800!'), 'HelloWorld!');
});

test('getConfiguredConverterApiUrl rejects unconfigured and insecure HTTP URLs on HTTPS pages', () => {
  const origWindow = (globalThis as Record<string, unknown>).window;
  const origEnv = process.env.NEXT_PUBLIC_CONVERTER_API_URL;
  delete process.env.NEXT_PUBLIC_CONVERTER_API_URL;

  try {
    assert.equal(getConfiguredConverterApiUrl(), null);
    assert.equal(isServerConversionConfigured(), false);
    assert.equal(getConfiguredConverterApiUrl('not-a-url'), null);
    assert.equal(getConfiguredConverterApiUrl('https://api.sanjaysubedi.com.np///'), 'https://api.sanjaysubedi.com.np');

    (globalThis as Record<string, unknown>).window = { location: { protocol: 'https:' } };
    assert.equal(getConfiguredConverterApiUrl('http://sanjaysubedi.com.np:8000'), null);
    assert.equal(getConfiguredConverterApiUrl('http://localhost:8000'), 'http://localhost:8000');
    assert.equal(getConfiguredConverterApiUrl('https://convert.sanjaysubedi.com.np'), 'https://convert.sanjaysubedi.com.np');
  } finally {
    if (origWindow === undefined) delete (globalThis as Record<string, unknown>).window;
    else (globalThis as Record<string, unknown>).window = origWindow;
    if (origEnv === undefined) delete process.env.NEXT_PUBLIC_CONVERTER_API_URL;
    else process.env.NEXT_PUBLIC_CONVERTER_API_URL = origEnv;
  }
});

test('convertDocxViaServer validates PDF output, parses 413/503 errors, and respects AbortController', async () => {
  const origFetch = globalThis.fetch;
  const sampleDocx = makeFile(new Uint8Array([0x50, 0x4b, 0x03, 0x04]), 'sample.docx');

  try {
    let fetchCalls = 0;
    globalThis.fetch = (async () => {
      fetchCalls += 1;
      return new Response(new Uint8Array(), { status: 200 });
    }) as typeof fetch;

    await assert.rejects(
      () => convertDocxViaServer(sampleDocx, { pageSize: 'NATIVE', apiUrl: '' }),
      /not configured/i,
    );
    assert.equal(fetchCalls, 0);

    globalThis.fetch = (async () =>
      new Response(JSON.stringify({ detail: 'Uploaded file exceeds the 30 MB server limit.' }), {
        status: 413,
        headers: { 'Content-Type': 'application/json' },
      })) as typeof fetch;

    await assert.rejects(
      () => convertDocxViaServer(sampleDocx, { pageSize: 'A4', apiUrl: 'https://convert.example.com' }),
      /30 MB server limit/i,
    );

    globalThis.fetch = (async () =>
      new Response('<html>oops</html>', {
        status: 200,
        headers: { 'Content-Type': 'application/pdf' },
      })) as typeof fetch;

    await assert.rejects(
      () => convertDocxViaServer(sampleDocx, { pageSize: 'NATIVE', apiUrl: 'https://convert.example.com' }),
      /not a valid PDF/i,
    );

    globalThis.fetch = (async () =>
      new Response('%PDF-1.7\n%mock', {
        status: 200,
        headers: {
          'Content-Type': 'application/pdf',
          'X-Page-Count': '3',
          'X-Conversion-Engine': 'libreoffice-isolated',
          'X-Cache': 'MISS',
          'X-Elapsed-Ms': '420',
        },
      })) as typeof fetch;

    const ok = await convertDocxViaServer(sampleDocx, {
      pageSize: 'NATIVE',
      apiUrl: 'https://convert.example.com',
    });
    assert.equal(ok.pageCount, 3);
    assert.equal(ok.engine, 'libreoffice-isolated');
    assert.equal(ok.cacheStatus, 'MISS');

    const ac = new AbortController();
    ac.abort();
    await assert.rejects(
      () =>
        convertDocxViaServer(sampleDocx, {
          pageSize: 'NATIVE',
          apiUrl: 'https://convert.example.com',
          signal: ac.signal,
        }),
      /cancelled/i,
    );
  } finally {
    globalThis.fetch = origFetch;
  }
});