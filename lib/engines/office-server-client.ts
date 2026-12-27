export type OfficePageSize = 'NATIVE' | 'A4' | 'LETTER';

export interface ServerConversionResult {
  blob: Blob;
  pageCount?: number;
  engine: string;
  elapsedMs?: number;
  cacheStatus?: string;
}

export interface ServerConversionOptions {
  pageSize: OfficePageSize;
  apiUrl?: string;
  timeoutMs?: number;
  signal?: AbortSignal;
  onLog?: (msg: string) => void;
}

const DEFAULT_TIMEOUT_MS = 65_000;
const LOOPBACK_HOSTS = new Set(['localhost', '127.0.0.1', '[::1]']);

/**
 * Resolve an explicitly configured converter backend URL.
 * Never guesses `:8000` on the current host and refuses insecure HTTP endpoints from HTTPS pages.
 */
export function getConfiguredConverterApiUrl(overrideUrl?: string): string | null {
  const raw = (overrideUrl ?? process.env.NEXT_PUBLIC_CONVERTER_API_URL ?? '').trim();
  if (!raw) return null;

  let parsed: URL;
  try {
    parsed = new URL(raw);
  } catch {
    return null;
  }

  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    return null;
  }

  const isLoopback = LOOPBACK_HOSTS.has(parsed.hostname.toLowerCase());
  const pageIsHttps = typeof window !== 'undefined' && window.location.protocol === 'https:';
  if (pageIsHttps && parsed.protocol !== 'https:' && !isLoopback) {
    return null;
  }

  return parsed.toString().replace(/\/+$/, '');
}

export function isServerConversionConfigured(overrideUrl?: string): boolean {
  return getConfiguredConverterApiUrl(overrideUrl) !== null;
}

async function parseErrorDetail(res: Response): Promise<string> {
  const fallback = `Server returned HTTP ${res.status}.`;
  try {
    const contentType = res.headers.get('content-type') || '';
    if (contentType.includes('application/json')) {
      const payload = (await res.json()) as { detail?: unknown; message?: unknown };
      if (typeof payload.detail === 'string' && payload.detail.trim()) return payload.detail.trim();
      if (typeof payload.message === 'string' && payload.message.trim()) return payload.message.trim();
    } else {
      const text = (await res.text()).trim();
      if (text) return text.slice(0, 240);
    }
  } catch {
    // Fall back to status message
  }
  return fallback;
}

async function hasPdfMagicHeader(blob: Blob): Promise<boolean> {
  if (blob.size < 5) return false;
  const head = new Uint8Array(await blob.slice(0, 5).arrayBuffer());
  return head[0] === 0x25 && head[1] === 0x50 && head[2] === 0x44 && head[3] === 0x46 && head[4] === 0x2d;
}

export async function convertDocxViaServer(
  file: File,
  opts: ServerConversionOptions,
): Promise<ServerConversionResult> {
  const baseUrl = getConfiguredConverterApiUrl(opts.apiUrl);
  if (!baseUrl) {
    throw new Error(
      'LibreOffice server mode is not configured. Set NEXT_PUBLIC_CONVERTER_API_URL to an HTTPS (or localhost) backend URL, or switch to Offline Browser Draft mode.',
    );
  }

  const endpoint = `${baseUrl}/api/convert/office-to-pdf`;
  const timeoutMs = Math.max(5_000, opts.timeoutMs ?? DEFAULT_TIMEOUT_MS);
  const controller = new AbortController();

  const onExternalAbort = () => controller.abort(opts.signal?.reason);
  if (opts.signal) {
    if (opts.signal.aborted) {
      controller.abort(opts.signal.reason);
    } else {
      opts.signal.addEventListener('abort', onExternalAbort, { once: true });
    }
  }

  const timer = globalThis.setTimeout(() => controller.abort(new Error('timeout')), timeoutMs);

  try {
    if (controller.signal.aborted) {
      throw new Error('Conversion was cancelled.');
    }
    opts.onLog?.(`Uploading "${file.name}" to configured LibreOffice backend (${baseUrl})...`);
    const form = new FormData();
    form.append('file', file, file.name);
    form.append('page_size', opts.pageSize);

    const response = await fetch(endpoint, {
      method: 'POST',
      body: form,
      signal: controller.signal,
    });

    if (!response.ok) {
      const detail = await parseErrorDetail(response);
      if (response.status === 413) {
        throw new Error(`File too large for server limit: ${detail}`);
      }
      if (response.status === 503) {
        throw new Error(`Conversion server busy: ${detail}`);
      }
      throw new Error(detail);
    }

    const blob = await response.blob();
    if (!(await hasPdfMagicHeader(blob))) {
      throw new Error('Backend response was not a valid PDF document.');
    }

    const rawPages = Number(response.headers.get('X-Page-Count') || '0');
    const rawElapsed = Number(response.headers.get('X-Elapsed-Ms') || '0');
    const engine = response.headers.get('X-Conversion-Engine') || 'libreoffice-isolated';
    const cacheStatus = response.headers.get('X-Cache') || undefined;

    opts.onLog?.(
      `LibreOffice server conversion complete (${rawPages || '?'} pages${cacheStatus ? `, cache ${cacheStatus}` : ''}).`,
    );

    return {
      blob,
      pageCount: rawPages > 0 ? rawPages : undefined,
      engine,
      elapsedMs: rawElapsed > 0 ? rawElapsed : undefined,
      cacheStatus,
    };
  } catch (err) {
    if (controller.signal.aborted) {
      const reason = controller.signal.reason;
      if (reason instanceof Error && reason.message === 'timeout') {
        throw new Error(`LibreOffice server timed out after ${Math.round(timeoutMs / 1000)}s.`);
      }
      throw new Error('Conversion was cancelled.');
    }
    if (err instanceof TypeError) {
      throw new Error(
        `Could not reach the LibreOffice backend at ${baseUrl}. Check that the server is running and CORS allows this origin, or switch to Offline Browser Draft mode.`,
      );
    }
    throw err;
  } finally {
    globalThis.clearTimeout(timer);
    opts.signal?.removeEventListener('abort', onExternalAbort);
  }
}