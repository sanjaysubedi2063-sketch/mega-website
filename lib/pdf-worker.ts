import * as pdfjsLib from 'pdfjs-dist';

let configured = false;

export function getPdfJs() {
  if (!configured && typeof window !== 'undefined') {
    const basePath = process.env.NEXT_PUBLIC_BASE_PATH || '';
    pdfjsLib.GlobalWorkerOptions.workerSrc = `${basePath}/pdf.worker.min.mjs`;
    configured = true;
  }
  return pdfjsLib;
}
