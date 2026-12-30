import test from 'node:test';
import assert from 'node:assert/strict';
import { canvasSizesToTry } from '../lib/canvas-engine';
import { extensionFor, matchingFormat, resultNotes, stripEdges } from '../lib/engines/image-tools';
import { explainUnreadableImage, sniffMagicBytes } from '../lib/file-sniffer';

const file = (bytes: number[], name: string) => new File([new Uint8Array(bytes)], name);
const HEIC = [0, 0, 0, 24, ...Buffer.from('ftypheic'), 0, 0, 0, 0];

test('merged pictures touch exactly, also when the whole strip is made smaller', () => {
  for (const scale of [1, 0.37, 0.913]) {
    const edges = stripEdges([3333, 1201, 77, 4000], 0, scale);
    for (let i = 1; i < edges.length; i++) assert.equal(edges[i].start, edges[i - 1].end);
    assert.equal(edges[3].end, Math.round(8611 * scale));
  }
  assert.deepEqual(stripEdges([10, 10], 5, 1), [{ start: 0, end: 10 }, { start: 15, end: 25 }]);
});

test('large pictures keep their size first and get smaller sizes only as a fallback', () => {
  const phone = canvasSizesToTry(8064, 6048, 65_500);
  assert.deepEqual([phone[0].width, phone[0].height, phone[0].wasClamped], [8064, 6048, false]);
  assert.ok(phone[phone.length - 1].width * phone[phone.length - 1].height <= 16_800_000);
  assert.equal(canvasSizesToTry(1080, 48_000, 65_500)[0].height, 48_000);
  assert.equal(canvasSizesToTry(1080, 48_000, 16_383)[0].height, 16_383);
  assert.equal(canvasSizesToTry(800, 600, 65_500).length, 1);
});

test('results keep the original format and are named after what was really saved', () => {
  assert.equal(matchingFormat(['jpeg', 'jpeg']), 'image/jpeg');
  assert.equal(matchingFormat(['webp']), 'image/webp');
  assert.equal(matchingFormat(['jpeg', 'png']), 'image/png');
  assert.equal(matchingFormat([]), 'image/png');
  const png = new Blob(['x'], { type: 'image/png' });
  assert.equal(extensionFor(png), 'png');
  assert.match(resultNotes({ blob: png, width: 5, height: 5, reduced: false }, 'image/webp'), /is PNG/);
  assert.equal(resultNotes({ blob: png, width: 5, height: 5, reduced: false }, 'image/png'), '');
});

test('pictures a browser cannot open are explained', async () => {
  assert.equal(await sniffMagicBytes(file(HEIC, 'a.heic')), 'heic');
  assert.match(await explainUnreadableImage(file(HEIC, 'a.heic')), /HEIC/);
  assert.match(await explainUnreadableImage(file([0x49, 0x49, 0x2a, 0], 'a.tif')), /TIFF/);
  assert.match(await explainUnreadableImage(file([1, 2, 3, 4], 'a.jpg')), /damaged/);
});
