import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fontMetrics, getPdfMake, mapWordFont, segmentByFont } from '../lib/engines/docx-fonts';
import { formatNumber, merge, symbolChar, type ParaProps } from '../lib/engines/docx-model';
import { layoutDocument, spanWidth } from '../lib/engines/docx-layout';
import { presetOutline } from '../lib/engines/docx-geometry';
import type { Block, DocumentBody, Op, Par, Piece, Section, Span, Table } from '../lib/engines/docx-types';

test('Word font names map to bundled fonts, and every bundled font file ships with the site', () => {
  assert.equal(mapWordFont('Calibri Light'), 'Carlito');
  assert.equal(mapWordFont('Times New Roman'), 'LiberationSerif');
  assert.equal(mapWordFont('Arial'), 'LiberationSans');
  assert.equal(mapWordFont('Courier New'), 'LiberationMono');
  assert.equal(mapWordFont('Cambria'), 'Caladea');

  const { Roboto: _builtIn, ...bundled } = getPdfMake().fonts!;
  for (const files of Object.values(bundled)) {
    for (const f of Object.values(files)) {
      assert.ok(fs.existsSync(path.join(process.cwd(), 'public/fonts/docx', f)), `missing public/fonts/docx/${f}`);
    }
  }
});

test('Nepali text and symbols are routed to fonts that can draw them', () => {
  const mixed = segmentByFont('Hello नेपाली भाषा ok ☐', 'Carlito');
  assert.deepEqual(mixed.parts.map((p) => p.family), ['Carlito', 'NotoDevanagari', 'Carlito', 'DejaVu']);
  assert.equal(mixed.parts.map((p) => p.text).join(''), 'Hello नेपाली भाषा ok ☐');
  assert.equal(mixed.missing, 0);
  assert.equal(segmentByFont('中文', 'Carlito').missing, 2);
});

test('list numbers, symbols and line spacing follow Word', () => {
  assert.equal(formatNumber(28, 'lowerLetter'), 'bb');
  assert.equal(formatNumber(14, 'upperRoman'), 'XIV');
  assert.equal(formatNumber(12, 'ordinal'), '12th');
  assert.equal(formatNumber(25, 'hindiNumbers'), '२५');
  assert.equal(symbolChar(0xf0b7, 'Symbol'), '\u2022');
  assert.equal(symbolChar(0xf0fc, 'Wingdings'), '\u2713');
  assert.equal(symbolChar(0xf0e8, 'Wingdings'), '\u2794');
  assert.equal(symbolChar(0x61, 'Symbol'), '\u03B1');
  assert.equal(fontMetrics('Calibri').family, 'Carlito');
  assert.ok(Math.abs(fontMetrics('Calibri').ascent + fontMetrics('Calibri').descent - 1.2207) < 0.001);
  assert.equal(formatNumber(21, 'cardinalText'), 'Twenty-one');
  assert.equal(formatNumber(12, 'ordinalText'), 'Twelfth');
  assert.deepEqual(merge<ParaProps>({ before: 6, after: 6 }, { after: 0, line: undefined }), { before: 6, after: 0 });
});

test('the PDF is built through getStream so that pdfmake errors reach the page', () => {
  const src = fs.readFileSync(path.join(process.cwd(), 'lib/engines/docx-draw.ts'), 'utf8');
  assert.match(src, /\.getStream\(\{ bufferPages: true \}\)/);
  assert.doesNotMatch(src, /\.getBlob\(\(/);
  assert.doesNotMatch(src, /\bid = 'keep-next'/);
});

// ------------------------------------------------------------------ layout
// Every letter is half as wide as its size here, so results do not depend on a browser

const canvasStub = { getContext: () => ({ font: '', fontKerning: '', measureText: (t: string) => ({ width: t.length * 50 }) }) };
(globalThis as Record<string, unknown>).document ??= { createElement: () => canvasStub };

const span: Span = { font: 'Carlito', bold: false, italic: false, size: 10, color: '#000000', rise: 0, spacing: 0, scale: 1, ascent: 9, descent: 3 };
const piece = (text: string, more: Partial<Piece> = {}): Piece => ({ kind: text === ' ' ? 'space' : 'word', span, text, w: spanWidth(text, span), brk: text === ' ', ...more });
const words = (text: string): Piece[] => text.split(/( )/).filter(Boolean).map((t) => piece(t));
const par = (text: string, more: Partial<Par> = {}): Par => ({
  type: 'par', pieces: words(text), left: 0, right: 0, first: 0, align: 'left', tabs: [], before: 0, after: 0, keepNext: false, keepLines: false,
  widow: true, breakBefore: false, bidi: false, snapToGrid: true, mark: span, ...more,
});
const section = (more: Partial<Section> = {}): Section => ({
  width: 300, height: 220, margins: [50, 50, 50, 50], headerDist: 20, footerDist: 20, fixedTop: false, fixedBottom: false, start: 'nextPage',
  columns: [{ w: 200, gap: 0 }], columnLine: false, rtl: false, vAlign: 'top', titlePage: false, pageFormat: 'decimal',
  headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null }, ...more,
});
const body = (blocks: Block[], more: Partial<DocumentBody> = {}): DocumentBody => ({
  blocks, sections: [section()], notes: new Map(),
  settings: { defaultTab: 36, compat: 15, collapseSpacing: true, evenAndOdd: false, stretchBrokenLines: true }, ...more,
});
/** Text marks of a page with their place on it. */
const marks = (ops: Op[], x = 0, y = 0): Array<{ x: number; y: number; s: string }> =>
  ops.flatMap((op) => (op.t === 'at' ? marks(op.ops, x + op.x, y + op.y) : op.t === 'group' ? marks(op.ops, x + op.m[4], y + op.m[5]) : op.t === 'text' ? [{ x: x + op.x, y: y + op.y, s: op.s }] : []));
/** The words of a page as someone reads them: a new line parts words just like a space does. */
const textOf = (ops: Op[]) => marks(ops).reduce((out, m, i, all) => out + (i && Math.abs(m.y - all[i - 1].y) > 0.01 ? ' ' : '') + m.s, '').replace(/\s+/g, ' ').trim();
const lines = (ops: Op[]) => [...new Set(marks(ops).map((m) => Math.round(m.y)))];
const many = (n: number, tag: string) => Array.from({ length: n }, (_, i) => `${tag}${i}`).join(' ');

test('text keeps every word, stays inside the margins and never leaves one line alone on a page', () => {
  const text = many(260, 'word');
  const pages = layoutDocument(body([par(text)]));
  assert.ok(pages.length > 1);
  assert.equal(pages.map((p) => textOf(p.ops)).join(' ').replace(/\s+/g, ' ').trim(), text);
  for (const page of pages) {
    assert.ok(lines(page.ops).length >= 2);
    for (const m of marks(page.ops)) {
      assert.ok(m.x >= 50 - 0.01 && m.x + m.s.trimEnd().length * 5 <= 250.01, `${m.s} at ${m.x}`);
      assert.ok(m.y > 50 && m.y <= 170);
    }
  }
});

test('a heading moves to the next page together with the text it belongs to', () => {
  const filler = Array.from({ length: 8 }, (_, i) => par(`line${i}`));
  const pages = layoutDocument(body([...filler, par('Heading', { keepNext: true }), par(many(40, 'after'))]));
  assert.ok(!textOf(pages[0].ops).includes('Heading'));
  assert.match(textOf(pages[1].ops), /^Heading ?after0/);
});

test('long tables continue on the next page with their header row and all of their text', () => {
  const cell = (text: string, col: number) => ({ col, span: 1, rowSpan: 1, blocks: [par(text)], pad: [2, 2, 2, 2] as [number, number, number, number], align: 'top' as const });
  const table: Table = {
    type: 'table', widths: [100, 100], x: 0, align: 'left', headerRows: 1,
    rows: Array.from({ length: 20 }, (_, r) => ({
      cells: [cell(r === 0 ? 'Name' : `a${r}`, 0), cell(r === 5 ? many(60, 'long') : `b${r}`, 1)], height: 0, exact: false, cantSplit: false, keepNext: false, breakBefore: false,
    })),
  };
  const pages = layoutDocument(body([table, par('end')]));
  const all = pages.map((p) => textOf(p.ops)).join(' ');
  assert.ok(pages.length > 2);
  for (const page of pages) assert.ok(textOf(page.ops).startsWith('Name'));
  for (let i = 0; i < 60; i++) assert.ok(all.includes(`long${i}`), `long${i}`);
  assert.ok(all.includes('b19') && all.endsWith('end'));
});

test('text goes around a picture, footnotes sit at the bottom, and page numbers are filled in', () => {
  const picture = piece('', {
    kind: 'anchor', w: 0,
    anchor: { id: 1, art: { w: 80, h: 40 }, h: { from: 'column', offset: 0 }, v: { from: 'paragraph', offset: 0 }, wrap: 'square', side: 'both', gap: [0, 0, 10, 0], behind: false, z: 0 },
  });
  const noted = par(many(30, 'w'));
  noted.pieces.unshift(picture);
  noted.pieces.push(piece('1', { note: 'n1' }));
  const footer = par('Page ');
  footer.pieces.push(piece('0', { field: 'PAGE' }), piece(' '), piece('0', { field: 'NUMPAGES' }));
  const doc = body([noted, par('next', { breakBefore: true })], {
    notes: new Map([['n1', [par('note text')]]]),
    sections: [section({ footers: { default: [footer], first: null, even: null } })],
  });
  const pages = layoutDocument(doc);
  const first = marks(pages[0].ops);
  for (const m of first.filter((q) => /^w\d/.test(q.s))) assert.ok(m.y - 9 >= 90 - 0.01 || m.x >= 140 - 0.01, `${m.s} runs into the picture`);
  const note = first.find((m) => m.s.startsWith('note'))!;
  assert.ok(note.y > 150 && note.y <= 170);
  assert.match(textOf(pages[1].ops), /next/);
  assert.match(textOf(pages[0].ops), /Page 1 2/);
  assert.match(textOf(pages[1].ops), /Page 2 2/);
});

test('columns are filled one after the other and shared evenly before the next section', () => {
  const two = section({ columns: [{ w: 90, gap: 20 }, { w: 90, gap: 0 }] });
  const left = Array.from({ length: 6 }, (_, i) => par(`c${i}`));
  left[5].endsSection = 0;
  const pages = layoutDocument(body([...left, par('below')], { sections: [two, section({ start: 'continuous' })] }));
  const at = new Map(marks(pages[0].ops).map((m) => [m.s, m]));
  assert.equal(pages.length, 1);
  assert.equal(at.get('c0')!.y, at.get('c3')!.y);
  assert.ok(at.get('c3')!.x > at.get('c2')!.x + 90);
  assert.ok(at.get('below')!.y > at.get('c5')!.y);
});

test('shapes have closed outlines and unknown ones fall back to a rectangle', () => {
  for (const name of ['roundRect', 'ellipse', 'star5', 'rightArrow', 'wedgeRoundRectCallout', 'cloud', 'can', 'notAShape']) {
    const { d } = presetOutline(name, 100, 50, {});
    assert.match(d, /^M[\d.-]+ [\d.-]+.*Z/);
    assert.doesNotMatch(d, /NaN|undefined/);
  }
});
