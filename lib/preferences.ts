import { getConfiguredConverterApiUrl, type OfficePageSize } from './engines/office-server-client';

export type ThemeMode = 'system' | 'light' | 'dark';
/** 'auto' keeps the format of the original picture. */
export type ImageFormatPref = 'auto' | 'image/png' | 'image/jpeg' | 'image/webp';

export interface FormaKitPreferences {
  theme: ThemeMode;
  defaultWordPageSize: OfficePageSize;
  defaultImageFormat: ImageFormatPref;
  converterApiUrlOverride: string;
}

export const PREF_KEYS = {
  theme: 'cv_theme',
  wordPageSize: 'cv_word_page_size',
  imageFormat: 'cv_image_format',
  converterApiUrl: 'cv_converter_api_url',
} as const;

export const THEME_CHANGE_EVENT = 'cv-theme-change';
export const PREFS_CHANGE_EVENT = 'cv-prefs-change';

export const DEFAULT_PREFERENCES: FormaKitPreferences = {
  theme: 'system',
  defaultWordPageSize: 'NATIVE',
  defaultImageFormat: 'auto',
  converterApiUrlOverride: '',
};

const VALID_THEMES = new Set<ThemeMode>(['system', 'light', 'dark']);
const VALID_PAGE_SIZES = new Set<OfficePageSize>(['NATIVE', 'A4', 'LETTER']);
const VALID_IMAGE_FORMATS = new Set<ImageFormatPref>(['auto', 'image/png', 'image/jpeg', 'image/webp']);

export function parseThemeMode(raw: unknown): ThemeMode {
  return typeof raw === 'string' && VALID_THEMES.has(raw as ThemeMode)
    ? (raw as ThemeMode)
    : DEFAULT_PREFERENCES.theme;
}

export function parseWordPageSize(raw: unknown): OfficePageSize {
  return typeof raw === 'string' && VALID_PAGE_SIZES.has(raw as OfficePageSize)
    ? (raw as OfficePageSize)
    : DEFAULT_PREFERENCES.defaultWordPageSize;
}

export function parseImageFormat(raw: unknown): ImageFormatPref {
  return typeof raw === 'string' && VALID_IMAGE_FORMATS.has(raw as ImageFormatPref)
    ? (raw as ImageFormatPref)
    : DEFAULT_PREFERENCES.defaultImageFormat;
}

export function parseConverterApiUrlOverride(raw: unknown): string {
  if (typeof raw !== 'string') return '';
  return raw.trim();
}

function safeGetItem(key: string): string | null {
  if (typeof window === 'undefined') return null;
  try {
    return window.localStorage.getItem(key);
  } catch {
    return null;
  }
}

function safeSetItem(key: string, value: string): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(key, value);
  } catch {
    // Ignore storage quota or private-mode restrictions
  }
}

function safeRemoveItem(key: string): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.removeItem(key);
  } catch {
    // Ignore storage restrictions
  }
}

export function readPreferences(): FormaKitPreferences {
  return {
    theme: parseThemeMode(safeGetItem(PREF_KEYS.theme)),
    defaultWordPageSize: parseWordPageSize(safeGetItem(PREF_KEYS.wordPageSize)),
    defaultImageFormat: parseImageFormat(safeGetItem(PREF_KEYS.imageFormat)),
    converterApiUrlOverride: parseConverterApiUrlOverride(safeGetItem(PREF_KEYS.converterApiUrl)),
  };
}

export function applyThemeToDocument(mode: ThemeMode): boolean {
  if (typeof window === 'undefined' || typeof document === 'undefined') return false;
  const prefersDark =
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(prefers-color-scheme: dark)').matches;
  const isDark = mode === 'dark' || (mode === 'system' && prefersDark);
  document.documentElement.classList.toggle('dark', isDark);
  return isDark;
}

export function saveThemeMode(mode: ThemeMode): ThemeMode {
  const valid = parseThemeMode(mode);
  safeSetItem(PREF_KEYS.theme, valid);
  applyThemeToDocument(valid);
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new Event(THEME_CHANGE_EVENT));
    window.dispatchEvent(new Event(PREFS_CHANGE_EVENT));
  }
  return valid;
}

export function saveWordPageSizePref(size: OfficePageSize): OfficePageSize {
  const valid = parseWordPageSize(size);
  safeSetItem(PREF_KEYS.wordPageSize, valid);
  if (typeof window !== 'undefined') window.dispatchEvent(new Event(PREFS_CHANGE_EVENT));
  return valid;
}

export function saveImageFormatPref(format: ImageFormatPref): ImageFormatPref {
  const valid = parseImageFormat(format);
  safeSetItem(PREF_KEYS.imageFormat, valid);
  if (typeof window !== 'undefined') window.dispatchEvent(new Event(PREFS_CHANGE_EVENT));
  return valid;
}

export function saveConverterApiUrlOverride(rawUrl: string): string {
  const cleaned = parseConverterApiUrlOverride(rawUrl);
  if (!cleaned) {
    safeRemoveItem(PREF_KEYS.converterApiUrl);
  } else {
    safeSetItem(PREF_KEYS.converterApiUrl, cleaned);
  }
  if (typeof window !== 'undefined') window.dispatchEvent(new Event(PREFS_CHANGE_EVENT));
  return cleaned;
}

export function resetAllPreferences(): FormaKitPreferences {
  safeSetItem(PREF_KEYS.theme, DEFAULT_PREFERENCES.theme);
  safeRemoveItem(PREF_KEYS.wordPageSize);
  safeRemoveItem(PREF_KEYS.imageFormat);
  safeRemoveItem(PREF_KEYS.converterApiUrl);
  applyThemeToDocument(DEFAULT_PREFERENCES.theme);
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new Event(THEME_CHANGE_EVENT));
    window.dispatchEvent(new Event(PREFS_CHANGE_EVENT));
  }
  return { ...DEFAULT_PREFERENCES };
}

/**
 * Resolves the effective LibreOffice backend URL without ever guessing :8000:
 * 1. Explicit user preference override (if non-empty and valid/secure)
 * 2. Explicit build-time NEXT_PUBLIC_CONVERTER_API_URL (if valid/secure)
 */
export function resolveEffectiveConverterApiUrl(overrideFromCaller?: string): {
  url: string | null;
  source: 'override' | 'env' | 'none';
} {
  const candidateOverride =
    overrideFromCaller !== undefined
      ? parseConverterApiUrlOverride(overrideFromCaller)
      : readPreferences().converterApiUrlOverride;

  if (candidateOverride) {
    const validatedOverride = getConfiguredConverterApiUrl(candidateOverride);
    if (validatedOverride) {
      return { url: validatedOverride, source: 'override' };
    }
    return { url: null, source: 'none' };
  }

  const envUrl = getConfiguredConverterApiUrl();
  if (envUrl) {
    return { url: envUrl, source: 'env' };
  }

  return { url: null, source: 'none' };
}