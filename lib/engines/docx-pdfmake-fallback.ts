import JSZip from 'jszip';
import type { OfficePageSize } from './office-server-client';
import { drawPdf } from './docx-draw';
import { isCustomFontRegistered, type CustomFontFiles } from './docx-fonts';
import { DocxImages } from './docx-images';
import { layoutDocument } from './docx-layout';
import { DocxModel, byLocalName, kid, parseXml } from './docx-model';
import { DocxReader, findParts } from './docx-reader';

/**
 * Word to PDF in the browser, without uploading the file:
 * docx-reader reads the package, docx-layout arranges it on pages, docx-draw writes the PDF.
 */

export { loadCustomFontFromUrl, registerPdfMakeCustomFont } from './docx-fonts';
export type { CustomFontFiles };

const MAX_ARCHIVE_ENTRIES = 5000;
const MAX_UNCOMPRESSED_BYTES = 300 * 1024 * 1024;

export interface DraftPdfCompileOptions {
  pageSize: OfficePageSize;
  customFontFamily?: string;
  onLog?: (msg: string) => void;
}

export interface DraftPdfCompileResult {
  blob: Blob;
  warnings: string[];
  pageSizePoints: { width: number; height: number };
}

export async function loadSafeOoxmlZip(file: File, expectedMarker = 'word/document.xml'): Promise<JSZip> {
  const head = new Uint8Array(await file.slice(0, 4).arrayBuffer());
  if (head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0) {
    throw new Error('This file is locked with a password or saved in the old .doc format. Open it in Word, remove the password or save it as .docx, and try again.');
  }
  if (head.length < 4 || head[0] !== 0x50 || head[1] !== 0x4b || head[2] !== 0x03 || head[3] !== 0x04) {
    throw new Error('Invalid .docx file header (expected ZIP/OOXML magic bytes).');
  }

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(await file.arrayBuffer());
  } catch {
    throw new Error('This .docx file is damaged or incomplete. Open it in Word, save it again, and retry.');
  }
  const names = Object.keys(zip.files);
  if (names.length > MAX_ARCHIVE_ENTRIES) {
    throw new Error(`DOCX archive contains too many entries (${names.length} > ${MAX_ARCHIVE_ENTRIES}).`);
  }

  let totalUncompressed = 0;
  for (const name of names) {
    const entry = zip.files[name] as JSZip.JSZipObject & { _data?: { uncompressedSize?: number } };
    totalUncompressed += entry._data?.uncompressedSize || 0;
    if (totalUncompressed > MAX_UNCOMPRESSED_BYTES) {
      throw new Error('DOCX archive exceeds the 300 MB safe uncompressed memory limit.');
    }
  }

  if (zip.file('mimetype') && zip.file('content.xml')) {
    throw new Error('This is an OpenDocument (.odt) file with a .docx name. Open it in Word or LibreOffice, save it as .docx, and try again.');
  }
  // Some programs give the main part another name, which the package's own index then tells
  const named = expectedMarker === 'word/document.xml' && zip.file('_rels/.rels') ? Boolean(zip.file((await findParts(zip)).main)) : false;
  if (!zip.file('[Content_Types].xml') || (!zip.file(expectedMarker) && !named)) {
    throw new Error('File is not a valid Word (.docx) OOXML package.');
  }
  return zip;
}

export async function compileDocxToPdfDraft(file: File, opts: DraftPdfCompileOptions): Promise<DraftPdfCompileResult> {
  opts.onLog?.('Unpacking .docx OOXML package locally in browser...');
  const zip = await loadSafeOoxmlZip(file, 'word/document.xml');
  const read = async (path: string) => (await zip.file(path)?.async('text')) ?? null;

  const parts = await findParts(zip);
  const settings = await read(parts.settings);
  const model = new DocxModel({ styles: await read(parts.styles), numbering: await read(parts.numbering), theme: await read(parts.theme), settings });
  const images = new DocxImages(zip);
  const customFont = isCustomFontRegistered(opts.customFontFamily) ? opts.customFontFamily : undefined;
  const reader = new DocxReader(zip, model, images, customFont, opts.pageSize, parts);
  const doc = await reader.read(settings);

  const { width, height } = doc.sections[0];
  opts.onLog?.(`Compiling offline PDF draft (${Math.round(width)}x${Math.round(height)} pt)...`);
  const pages = layoutDocument(doc);
  const blob = await drawPdf(pages, images.data, await readInfo(read));

  const { counts } = reader;
  const warnings: string[] = [];
  if (counts.legacyNepali > 0) {
    warnings.push(
      'This document uses an old Nepali font such as Preeti or Kantipur, which stores Nepali as English letters. Convert that text to Unicode Nepali in Word first, or it will not be readable in the PDF.',
    );
  }
  if (counts.charts > 0) warnings.push(`${counts.charts} chart(s) or diagram(s) could not be drawn and are marked in the PDF.`);
  if (counts.pictures > 0) warnings.push(`${counts.pictures} picture(s) are damaged, linked from the web or in a format that cannot be opened here, and are marked in the PDF.`);
  if (counts.fontsMissing) {
    warnings.push('Some document fonts could not be loaded, so a basic font was used. Check your connection and convert again for a closer match.');
  }
  return { blob, warnings, pageSizePoints: { width: pages[0].width, height: pages[0].height } };
}

/** Title and author, shown by PDF readers in the window title and file properties. */
async function readInfo(read: (path: string) => Promise<string | null>): Promise<{ title?: string; author?: string; subject?: string; keywords?: string }> {
  const xml = await read('docProps/core.xml');
  if (!xml) return {};
  try {
    const root = parseXml(xml).documentElement;
    const text = (name: string) => (kid(root, name) || byLocalName(root, name)[0])?.textContent?.trim() || undefined;
    return Object.fromEntries(
      Object.entries({ title: text('title'), author: text('creator'), subject: text('subject'), keywords: text('keywords') }).filter(([, v]) => v),
    );
  } catch {
    return {};
  }
}
