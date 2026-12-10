import JSZip from 'jszip';

const MAX_ARCHIVE_ENTRIES = 600;
const MAX_ENTRY_UNCOMPRESSED_BYTES = 45 * 1024 * 1024;

export async function loadSafeZipArchive(buffer: ArrayBuffer): Promise<JSZip> {
  const zip = await JSZip.loadAsync(buffer);
  const entries = Object.values(zip.files);
  if (entries.length === 0) throw new Error('The archive is empty.');
  if (entries.length > MAX_ARCHIVE_ENTRIES) {
    throw new Error(`Archive contains too many internal entries (${entries.length}).`);
  }
  return zip;
}

export async function readZipTextSafe(zip: JSZip, entryPath: string): Promise<string> {
  const file = zip.file(entryPath);
  if (!file) throw new Error(`Missing required archive entry: ${entryPath}`);
  const bytes = await file.async('uint8array');
  if (bytes.byteLength > MAX_ENTRY_UNCOMPRESSED_BYTES) {
    throw new Error(`Archive entry "${entryPath}" exceeds the 45 MB safety ceiling.`);
  }
  return new TextDecoder('utf-8').decode(bytes);
}

export async function buildZipBlob(
  files: Array<{ name: string; data: Blob | Uint8Array }>
): Promise<Blob> {
  const zip = new JSZip();
  for (const item of files) zip.file(item.name, item.data);
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}
