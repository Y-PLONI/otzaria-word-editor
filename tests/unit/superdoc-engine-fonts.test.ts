import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { ENGINE_FONTS_MODULE, extractEngineFonts } from '../../scripts/superdoc-engine-fonts';

const engine = join(process.cwd(), 'node_modules/@superdoc/docx-engine/dist/docx-engine.es.js');

describe('חילוץ גופני המנוע מהקובץ הגדול', () => {
  it('מחליף כל ליטרל במערך ומשאיר את שאר הקוד זהה', () => {
    const src = `const a='data:font/woff2;base64,AAAA';const b='data:font/woff2;base64,BBBB';const c='data:font/woff2;base64,AAAA';`;
    const { code, fonts } = extractEngineFonts(src);
    expect(fonts).toEqual(['data:font/woff2;base64,AAAA', 'data:font/woff2;base64,BBBB']);
    expect(code).toContain(`from '${ENGINE_FONTS_MODULE}'`);
    expect(code).toContain('const a=__otzariaEngineFonts[0];const b=__otzariaEngineFonts[1];const c=__otzariaEngineFonts[0];');
  });

  it('קוד בלי גופנים לא נוגע', () => {
    expect(extractEngineFonts('const a=1;')).toEqual({ code: 'const a=1;', fonts: [] });
  });

  it('על המנוע המותקן: משחזר את המקור בייט-בייט', () => {
    const source = readFileSync(engine, 'utf8');
    const { code, fonts } = extractEngineFonts(source);
    expect(fonts.length).toBeGreaterThan(30);
    const body = code.slice(code.indexOf('\n') + 1);
    const restored = body.replace(/__otzariaEngineFonts\[(\d+)\]/g, (_m, i: string) => `'${fonts[Number(i)]}'`);
    expect(restored).toBe(source);
  });
});
