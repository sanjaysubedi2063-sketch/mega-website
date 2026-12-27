/**
 * Strip illegal XML control characters and unpaired UTF-16 surrogates
 * before passing extracted OOXML text into pdfmake or UI status strings.
 */
export function sanitizeXmlText(input: string): string {
  return String(input || '')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '');
}