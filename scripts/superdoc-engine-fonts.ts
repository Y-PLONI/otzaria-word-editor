import type { Plugin } from 'vite';

export const ENGINE_FONTS_MODULE = 'virtual:otzaria-engine-fonts';
export const ENGINE_FONTS_CHUNK = 'engine-fonts';

// החנות דוחה כל קובץ js/css/html מעל 16MiB (MAX_PLUGIN_CODE_BYTES בשרת). המנוע
// נושא ~6MB של גופני woff2 כ-data URI, ובלעדיהם הוא נכנס בתקציב.
const FONT_LITERAL = /'(data:font\/woff2;base64,[A-Za-z0-9+/=]+)'/g;

/** מוציא את ליטרלי הגופנים למודול נפרד; הקוד נשאר זהה פרט להפניה למערך. */
export function extractEngineFonts(source: string): { code: string; fonts: string[] } {
  const fonts: string[] = [];
  const index = new Map<string, number>();
  const code = source.replace(FONT_LITERAL, (_match, uri: string) => {
    let at = index.get(uri);
    if (at === undefined) { at = fonts.push(uri) - 1; index.set(uri, at); }
    return `__otzariaEngineFonts[${at}]`;
  });
  if (!fonts.length) return { code: source, fonts };
  return { code: `import { fonts as __otzariaEngineFonts } from '${ENGINE_FONTS_MODULE}';\n${code}`, fonts };
}

export function superdocEngineFonts(): Plugin {
  const resolved = `\0${ENGINE_FONTS_MODULE}`;
  let fonts: string[] = [];
  return {
    name: 'otzaria-superdoc-engine-fonts', enforce: 'pre', apply: 'build',
    buildStart() { fonts = []; },
    resolveId(id) { return id === ENGINE_FONTS_MODULE ? resolved : undefined; },
    load(id) {
      return id === resolved ? `export const fonts = ${JSON.stringify(fonts)};\n` : undefined;
    },
    transform(source, id) {
      const path = id.split('\\').join('/').split('?')[0]!;
      if (!/\/@superdoc\/docx-engine\/dist\/docx-engine\.es\.js$/.test(path)) return;
      const result = extractEngineFonts(source);
      // המנוע נטען פעם אחת; בנייה חוזרת (watch) מחליפה את המערך כולו.
      if (result.fonts.length) fonts = result.fonts;
      return { code: result.code, map: null };
    },
  };
}
