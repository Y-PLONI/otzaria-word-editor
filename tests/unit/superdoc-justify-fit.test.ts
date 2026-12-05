import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { patchJustifyFit } from '../../scripts/superdoc-justify-fit';

const root = join(process.cwd(), 'node_modules/@superdoc/docx-engine/dist');
const source = readFileSync(join(root, 'docx-engine.es.js'), 'utf8');

// Execute the actual installed fitter, with its measured constants and primary
// font-family normalizer. This reproduces the real browser regression without
// depending on canvas or an installed system font.
function fitter(code: string): (overflow: number, candidate: number, spaces: number, base: number, font: string, tight: boolean) => boolean {
  const declaration = code.match(/function Utr\([^}]+\}/)?.[0];
  if (!declaration) throw new Error('Cannot find the pinned engine fitter.');
  return new Function('Vtr', 'jtr', 'Btr', 'xUt', 'ztr', 'qtr', 'Xtr', 'Ire', `return (${declaration});`)(
    0.14, 0.6, new Map([['helvetica', 0.25]]), 0.275, 0.44, 0.46, 3.65,
    (font: string) => font.split(',')[0]!.trim().replace(/^['"]|['"]$/g, '').toLowerCase(),
  );
}

describe('SuperDoc 2.37 justification fit compatibility', () => {
  it('restores the actual 24-word Assistant line without increasing compression limits', () => {
    const args = [20.49951171875, 69.887939453125, 24, 3.1999969482421875, 'Assistant, sans-serif', true] as const;
    expect(fitter(source)(...args)).toBe(false);
    expect(fitter(patchJustifyFit(source))(...args)).toBe(true);
  });

  it('retains natural wrapping, the 27.5% cap, and Helvetica tight-fit behavior', () => {
    const before = fitter(source), after = fitter(patchJustifyFit(source));
    for (const font of ['Assistant', 'Times New Roman', 'Arial', 'Helvetica']) {
      for (const tight of [false, true]) {
        expect(after(30, 100, 24, 3.2, font, tight)).toBe(false);
        expect(after(90.53, 104.83, 25, 3.2, font, tight)).toBe(false);
        expect(after(3.0275, 52.416, 24, 3.2, font, tight)).toBe(true);
        if (font === 'Helvetica' || !tight) {
          for (const overflow of [0, 1, 4, 10, 20, 30]) {
            expect(after(overflow, 70, 24, 3.2, font, tight)).toBe(before(overflow, 70, 24, 3.2, font, tight));
          }
        }
      }
    }
  });

  it('patches all shipped implementations and refuses changed or already patched guards', () => {
    const chunks = [root, join(root, 'document-runtime-chunks')].flatMap((dir) => readdirSync(dir)
      .filter((name) => /^(?:docx-engine\.es|parts-header-footer-[\w-]+|content-controls-cc-a-[\w-]+)\.js$/.test(name))
      .map((name) => readFileSync(join(dir, name), 'utf8')));
    expect(chunks).toHaveLength(4);
    for (const chunk of chunks) {
      const patched = patchJustifyFit(chunk);
      expect(patched).not.toBe(chunk);
      expect(() => patchJustifyFit(patched)).toThrow(/no longer matches/);
    }
    expect(() => patchJustifyFit('changed upstream code')).toThrow(/no longer matches/);
    expect(() => patchJustifyFit(source + source)).toThrow(/no longer matches/);
  });
});
