import test from 'node:test';
import assert from 'node:assert/strict';
import { isRouteActive, normalizePath } from '../lib/route-utils';
import {
  DEFAULT_PREFERENCES,
  parseConverterApiUrlOverride,
  parseImageFormat,
  parseThemeMode,
  parseWordPageSize,
  resolveEffectiveConverterApiUrl,
} from '../lib/preferences';

test('isRouteActive enforces strict segment boundaries without prefix false-matches', () => {
  assert.equal(normalizePath('/tools/image-merge/'), '/tools/image-merge');
  assert.equal(isRouteActive('/', '/'), true);
  assert.equal(isRouteActive('/tools/word-to-pdf/', '/'), false);
  assert.equal(isRouteActive('/tools/image-merge/', '/tools/image-merge'), true);
  assert.equal(isRouteActive('/tools/image-merge/', '/tools/image-merge/'), true);
  assert.equal(isRouteActive('/tools/image-merge/', '/tools/image'), false);
  assert.equal(isRouteActive('/settings/', '/settings'), true);
  assert.equal(isRouteActive('/settings-extra/', '/settings'), false);
});

test('preference parsers safely fall back to defaults on corrupted localStorage values', () => {
  assert.equal(parseThemeMode('dark'), 'dark');
  assert.equal(parseThemeMode('light'), 'light');
  assert.equal(parseThemeMode('system'), 'system');
  assert.equal(parseThemeMode('neon-invalid'), DEFAULT_PREFERENCES.theme);
  assert.equal(parseThemeMode(null), DEFAULT_PREFERENCES.theme);

  assert.equal(parseWordPageSize('A4'), 'A4');
  assert.equal(parseWordPageSize('LETTER'), 'LETTER');
  assert.equal(parseWordPageSize('TABLOID'), DEFAULT_PREFERENCES.defaultWordPageSize);

  assert.equal(parseImageFormat('image/webp'), 'image/webp');
  assert.equal(parseImageFormat('image/bmp'), DEFAULT_PREFERENCES.defaultImageFormat);

  assert.equal(parseConverterApiUrlOverride('  https://api.example.com/  '), 'https://api.example.com/');
  assert.equal(parseConverterApiUrlOverride(undefined), '');
});

test('resolveEffectiveConverterApiUrl validates override safely without guessing :8000', () => {
  const prevEnv = process.env.NEXT_PUBLIC_CONVERTER_API_URL;
  delete process.env.NEXT_PUBLIC_CONVERTER_API_URL;
  try {
    assert.deepEqual(resolveEffectiveConverterApiUrl(''), { url: null, source: 'none' });
    assert.deepEqual(resolveEffectiveConverterApiUrl('https://convert.example.com/'), {
      url: 'https://convert.example.com',
      source: 'override',
    });
    assert.deepEqual(resolveEffectiveConverterApiUrl('javascript:alert(1)'), {
      url: null,
      source: 'none',
    });
  } finally {
    if (prevEnv !== undefined) process.env.NEXT_PUBLIC_CONVERTER_API_URL = prevEnv;
  }
});