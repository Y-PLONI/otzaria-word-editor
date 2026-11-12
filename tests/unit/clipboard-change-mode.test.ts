import { describe, expect, it } from 'vitest';
import { clipboardChangeMode } from '../../src/engine/document-api';

const hostIn = (mode: unknown) => ({ activeEditor: { host: { getDocumentMode: () => mode } } });

describe('clipboardChangeMode (superdoc 2.30: clipboard.insert no longer inherits suggesting)', () => {
  it('asks for a tracked change only in suggesting mode', () => {
    expect(clipboardChangeMode(hostIn('suggesting'))).toBe('tracked');
    expect(clipboardChangeMode(hostIn('editing'))).toBeUndefined();
    expect(clipboardChangeMode(hostIn('viewing'))).toBeUndefined();
  });

  it('leaves the input alone when the mode cannot be read', () => {
    expect(clipboardChangeMode(null)).toBeUndefined();
    expect(clipboardChangeMode({ activeEditor: { host: {} } })).toBeUndefined();
    expect(clipboardChangeMode({ activeEditor: { host: { getDocumentMode: () => { throw new Error('x'); } } } })).toBeUndefined();
  });
});
