import { afterEach, describe, expect, it, vi } from 'vitest';
import { readSearchDefaults, toSearchTabSettings } from '../../src/host/search-defaults';
import { setHostAppVersion } from '../../src/host/host-capabilities';
import { searchWithUserDefaults } from '../../src/host/otzaria-reader';

type Reply = { success: boolean; data: unknown; error: { code: string; message: string } | null };
const ok = (data: unknown): Reply => ({ success: true, data, error: null });
const fail = (code: string): Reply => ({ success: false, data: null, error: { code, message: code } });

function host(replies: Record<string, Reply[]>): ReturnType<typeof vi.fn> {
  const call = vi.fn(async (method: string) => replies[method]!.shift()!);
  window.Otzaria = { call } as never;
  return call;
}

afterEach(() => {
  setHostAppVersion(null);
  delete (window as Partial<Window>).Otzaria;
});

describe('toSearchTabSettings', () => {
  it('בלי העדפות שמורות — ברירות המחדל של אוצריא', () => {
    expect(toSearchTabSettings({})).toEqual({ mode: 'exact', anyOrder: true });
  });

  it('מצב מתקדם מעביר את האפשרויות הדלוקות ואת המרווח של המצב', () => {
    expect(
      toSearchTabSettings({
        'key-search-default-mode': 'advanced',
        'key-search-default-options': JSON.stringify({ 'כתיב מלא/חסר': true, 'קידומות': false, 'אפשרות ישנה': true }),
        'key-search-default-options-exact': JSON.stringify({ 'חלק ממילה': true }),
        'key-search-default-distance': 9,
        'key-search-default-distance-advanced': 3,
        'key-search-default-any-order': false,
      }),
    ).toEqual({
      mode: 'advanced',
      distance: 3,
      options: { 'כתיב מלא/חסר': true },
      proximityScope: 'wordDistance',
      wordMatchMode: 'all',
      anyOrder: false,
    });
  });

  it('אינו שולח צירופים שאוצריא דוחה', () => {
    const stored = {
      'key-search-default-proximity-scope': 'sameParagraph',
      'key-search-default-word-match-mode': 'atLeast',
      'key-search-default-word-match-count': 4,
      'key-search-default-distance': 5,
    };
    expect(toSearchTabSettings({ ...stored, 'key-search-default-mode': 'fuzzy' })).toEqual({ mode: 'fuzzy' });
    expect(toSearchTabSettings({ ...stored, 'key-search-default-mode': 'exact' })).toEqual({
      mode: 'exact', distance: 5, anyOrder: true,
    });
    expect(toSearchTabSettings({ ...stored, 'key-search-default-mode': 'advanced' })).toEqual({
      mode: 'advanced', distance: 5, proximityScope: 'sameParagraph', wordMatchMode: 'atLeast', wordMatchCount: 4,
    });
  });

  it('ערכים פגומים נופלים לברירת המחדל', () => {
    expect(
      toSearchTabSettings({ 'key-search-default-mode': 'x', 'key-search-default-options-exact': '{' }),
    ).toEqual({ mode: 'exact', anyOrder: true });
  });
});

describe('searchWithUserDefaults', () => {
  it('פותחת את החיפוש עם ההעדפות', async () => {
    const call = host({
      'settings.getMany': [ok({ 'key-search-default-mode': 'fuzzy' })],
      'reader.openSearchTab': [ok(true)],
    });
    await expect(searchWithUserDefaults('שבת')).resolves.toMatchObject({ ok: true });
    expect(call).toHaveBeenLastCalledWith('reader.openSearchTab', { query: 'שבת', settings: { mode: 'fuzzy' } });
  });

  it('בלי הרשאת קריאה החיפוש נפתח כמו קודם', async () => {
    const call = host({
      'settings.getMany': [fail('error.permission_denied')],
      'reader.openSearchTab': [ok(true)],
    });
    await expect(searchWithUserDefaults('שבת')).resolves.toMatchObject({ ok: true });
    expect(call).toHaveBeenLastCalledWith('reader.openSearchTab', { query: 'שבת' });
  });

  it('הגדרה שאוצריא דחתה אינה חוסמת את החיפוש', async () => {
    const call = host({
      'settings.getMany': [ok({ 'key-search-default-mode': null })],
      'reader.openSearchTab': [fail('error.invalid_params'), ok(true)],
    });
    await expect(searchWithUserDefaults('שבת')).resolves.toMatchObject({ ok: true });
    expect(call).toHaveBeenLastCalledWith('reader.openSearchTab', { query: 'שבת' });
  });

  it('אוצריא ישנה מקבלת את מצב החיפוש בלי השדה anyOrder', async () => {
    setHostAppVersion('0.9.98');
    const call = host({
      'settings.getMany': [ok({ 'key-search-default-mode': 'exact' })],
      'reader.openSearchTab': [ok(true)],
    });
    await expect(searchWithUserDefaults('שבת')).resolves.toMatchObject({ ok: true });
    expect(call).toHaveBeenCalledTimes(2);
    expect(call).toHaveBeenLastCalledWith('reader.openSearchTab', { query: 'שבת', settings: { mode: 'exact' } });
  });

  it('מפתחות שאינם קריאים משאירים את ברירת המחדל של המאחז', async () => {
    host({ 'settings.getMany': [ok({})] });
    await expect(readSearchDefaults()).resolves.toBeUndefined();
  });

  it('תשובה שאינה מפה אינה הופכת להגדרות', async () => {
    host({ 'settings.getMany': [ok(null)] });
    await expect(readSearchDefaults()).resolves.toBeUndefined();
  });
});
