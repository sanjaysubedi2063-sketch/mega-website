import { sanitizeXmlText } from '../sanitize';

export interface UnsupportedGlyphCounts {
  nonLatin: number;
  symbols: number;
}

/**
 * Clean control bytes and unpaired surrogates while preserving standard
 * typographic punctuation supported by Roboto (em-dash, en-dash, ellipsis, curly quotes).
 */
export function normalizeUnicodeSymbols(raw: string): string {
  return sanitizeXmlText(raw).replace(/\u00A0/g, ' ');
}

/**
 * Count characters that the default bundled Roboto VFS font may omit or render as tofu:
 * - nonLatin: Cyrillic, Hebrew/Arabic, Devanagari/Indic, CJK, Hangul
 * - symbols: arrows, dingbats/misc symbols (e.g. warning sign), emoji, and uncommon math operators
 */
export function countUnsupportedRobotoGlyphs(text: string): UnsupportedGlyphCounts {
  const nonLatinMatches = text.match(
    /[\u0400-\u04FF\u0590-\u06FF\u0900-\u0D7F\u3000-\u9FFF\uAC00-\uD7AF]/g,
  );
  const symbolMatches = text.match(
    /[\u2190-\u21FF\u2200-\u2211\u2213-\u2219\u221B-\u221D\u221F-\u2247\u2249-\u225F\u2261-\u2263\u2266-\u22FF\u2600-\u27BF]|[\u{1F000}-\u{1FAFF}]/gu,
  );
  return {
    nonLatin: nonLatinMatches ? nonLatinMatches.length : 0,
    symbols: symbolMatches ? symbolMatches.length : 0,
  };
}

/**
 * Parse an OOXML ST_OnOff element (such as <w:pageBreakBefore/> or <w:keepNext/>).
 * Returns undefined when the element is absent so style inheritance can apply.
 */
export function parseOoxmlOnOff(present: boolean, rawVal = ''): boolean | undefined {
  if (!present) return undefined;
  const v = rawVal.trim().toLowerCase();
  if (v === '0' || v === 'false' || v === 'off' || v === 'none') return false;
  return true;
}

/**
 * Prefer locally parsed pdf.js page count over server metadata headers when available.
 */
export function resolveEffectivePageCount(
  localPageCount: number | undefined,
  serverPageCount: number | undefined,
): number {
  if (typeof localPageCount === 'number' && Number.isFinite(localPageCount) && localPageCount > 0) {
    return Math.floor(localPageCount);
  }
  if (typeof serverPageCount === 'number' && Number.isFinite(serverPageCount) && serverPageCount > 0) {
    return Math.floor(serverPageCount);
  }
  return 0;
}

/**
 * Build a clear preview notice when thumbnail rendering is capped below the total PDF page count.
 */
export function getPreviewCapNotice(renderedCount: number, totalPages: number): string | null {
  if (renderedCount > 0 && totalPages > renderedCount) {
    return `Showing preview for pages 1\u2013${renderedCount} of ${totalPages}. All ${totalPages} pages are included in the downloaded PDF.`;
  }
  return null;
}
/**
 * Convert OOXML <w:spacing w:line="..." w:lineRule="..."/> to a pdfmake lineHeight multiplier.
 * Returns undefined when absent or invalid so style inheritance can apply.
 */
export function parseOoxmlLineHeight(
  rawLine: string,
  rawRule = 'auto',
  fontSizePt = 11,
): number | undefined {
  const lineVal = Number((rawLine || '').trim());
  if (!Number.isFinite(lineVal) || lineVal <= 0) return undefined;
  const rule = (rawRule || 'auto').trim().toLowerCase();
  const baseFont = Math.max(8, fontSizePt || 11);
  const mult = rule === 'exact' || rule === 'atleast' ? lineVal / 20 / baseFont : lineVal / 240;
  return Math.round(Math.max(1.05, Math.min(3.0, mult)) * 100) / 100;
}

/**
 * Only keep compact tables unbreakable when both row count and estimated height fit comfortably.
 */
export function shouldKeepTableUnbreakable(
  rowCount: number,
  estimatedHeightPt: number,
  contentHeightPt: number,
): boolean {
  if (rowCount <= 0 || rowCount > 10) return false;
  if (!Number.isFinite(estimatedHeightPt) || !Number.isFinite(contentHeightPt) || contentHeightPt <= 0) {
    return false;
  }
  return estimatedHeightPt <= contentHeightPt * 0.55;
}

/**
 * Detect short "Table X..." / "Figure X..." caption paragraphs while excluding body prose
 * and List of Figures / List of Tables entries.
 */
export function isLikelyCaption(rawText: string, hasTab = false): boolean {
  if (hasTab || rawText.includes('\t')) return false;
  const trimmed = rawText.trim();
  if (trimmed.length < 8 || trimmed.length > 100) return false;
  if (trimmed.endsWith('.') || /\s{2,}\d+$/.test(trimmed)) return false;
  return /^(?:table|figure|fig\.)\s+\d+(?:[.-]\d+)*\s+\S/i.test(trimmed);
}
