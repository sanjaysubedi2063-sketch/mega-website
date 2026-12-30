export type DetectedFileKind =
  | 'pdf' | 'zip' | 'png' | 'jpeg' | 'webp' | 'gif' | 'bmp' | 'heic' | 'avif' | 'tiff' | 'ole-legacy' | 'unknown';

export interface FileValidationResult {
  ok: boolean;
  kind: DetectedFileKind;
  error?: string;
}

const MAX_FILE_BYTES = 150 * 1024 * 1024;

export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  const units = ['B', 'KB', 'MB', 'GB'];
  const idx = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), units.length - 1);
  return `${(bytes / Math.pow(1024, idx)).toFixed(idx === 0 ? 0 : 2)} ${units[idx]}`;
}

export function sanitizeFileName(name: string, fallback = 'Converted_File'): string {
  const base = name.replace(/\.[^.]+$/, '').replace(/[<>:"/\\|?*\u0000-\u001F]/g, '_').replace(/^[.\s]+|[.\s]+$/g, '').trim();
  return base || fallback;
}

export async function sniffMagicBytes(file: File): Promise<DetectedFileKind> {
  const slice = await file.slice(0, 16).arrayBuffer();
  const b = new Uint8Array(slice);
  if (b.length < 4) return 'unknown';
  if (b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46) return 'pdf';
  if (b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04) return 'zip';
  if (b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) return 'ole-legacy';
  if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png';
  if (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'jpeg';
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x38) return 'gif';
  if (b[0] === 0x42 && b[1] === 0x4d) return 'bmp';
  if ((b[0] === 0x49 && b[1] === 0x49 && b[2] === 0x2a) || (b[0] === 0x4d && b[1] === 0x4d && b[3] === 0x2a)) return 'tiff';
  const box = String.fromCharCode(...b.slice(4, 12));
  if (/^ftypavi[fs]/.test(box)) return 'avif';
  if (/^ftyp(hei|hev|mif1|msf1)/.test(box)) return 'heic';
  if (
    b.length >= 12 &&
    b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 &&
    b[8] === 0x57 && b[9] === 0x45 && b[10] === 0x42 && b[11] === 0x50
  ) return 'webp';
  return 'unknown';
}

export async function validateUploadedFile(
  file: File,
  expected: 'pdf' | 'docx' | 'pptx' | 'image'
): Promise<FileValidationResult> {
  if (file.size === 0) return { ok: false, kind: 'unknown', error: `"${file.name}" is empty (0 bytes).` };
  if (file.size > MAX_FILE_BYTES) {
    return { ok: false, kind: 'unknown', error: `"${file.name}" (${formatBytes(file.size)}) exceeds the 150 MB limit.` };
  }
  const kind = await sniffMagicBytes(file);
  const lower = file.name.toLowerCase();

  if (expected === 'pdf') {
    return kind === 'pdf'
      ? { ok: true, kind }
      : { ok: false, kind, error: `"${file.name}" is not a valid PDF file.` };
  }
  if (expected === 'docx') {
    if (kind === 'ole-legacy' || lower.endsWith('.doc')) {
      return { ok: false, kind, error: 'Legacy binary .doc files are unsupported. Save as .docx in Word/LibreOffice first.' };
    }
    return kind === 'zip' && lower.endsWith('.docx')
      ? { ok: true, kind }
      : { ok: false, kind, error: `"${file.name}" is not a valid .docx archive.` };
  }
  if (expected === 'pptx') {
    if (kind === 'ole-legacy' || lower.endsWith('.ppt')) {
      return { ok: false, kind, error: 'Legacy binary .ppt files are unsupported. Save as .pptx in PowerPoint/LibreOffice first.' };
    }
    return kind === 'zip' && lower.endsWith('.pptx')
      ? { ok: true, kind }
      : { ok: false, kind, error: `"${file.name}" is not a valid .pptx archive.` };
  }
  const imageKinds: DetectedFileKind[] = ['png', 'jpeg', 'webp', 'gif', 'bmp', 'heic', 'avif', 'tiff'];
  return imageKinds.includes(kind) || file.type.startsWith('image/')
    ? { ok: true, kind }
    : { ok: false, kind, error: `"${file.name}" is not a supported image format.` };
}

/** Why a picture could not be opened, in words that tell the person what to do. */
export async function explainUnreadableImage(file: File): Promise<string> {
  const kind = await sniffMagicBytes(file);
  if (kind === 'heic') return `"${file.name}" is a HEIC photo (often from an iPhone), which this browser cannot open. Save it as JPG first.`;
  if (kind === 'tiff') return `"${file.name}" is a TIFF picture, which this browser cannot open. Save it as PNG or JPG first.`;
  return `"${file.name}" could not be opened. The file is damaged or is not a picture this browser can read.`;
}
