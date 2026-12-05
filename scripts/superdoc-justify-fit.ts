import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import type { Plugin } from 'vite';

// The 2.37 npm build applies its tight-fit guard to every font, whereas the
// previous engine restricted that guard to Helvetica. Ordinary DOCX paragraphs
// can carry the flag too: Assistant at 26.69% space compression is rejected even
// though it is within the unchanged 27.5% fit limit. Restore that family check;
// keep all compression limits and the new engine's Helvetica behavior intact.
const GUARD = /return ([\w$]+)<=[\w$]+&&[\w$]+<=[\w$]+\?!0x0:([\w$]+)\|\|\1>\(([\w$]+)\?[\w$]+\['get'\]\(\3\)\?\?[\w$]+:[\w$]+\)/g;

export function patchJustifyFit(source: string): string {
  const matches = [...source.matchAll(GUARD)];
  if (matches.length !== 1) {
    throw new Error('SuperDoc justification fit patch no longer matches; review the upstream workaround.');
  }
  const match = matches[0]!;
  const original = match[0];
  const patched = original.replace(`${match[2]}||`, `${match[2]}&&${match[3]}==='helvetica'||`);
  return source.replace(original, patched);
}

function fitChunks(root: string): string[] {
  const dir = join(root, 'node_modules/@superdoc/docx-engine/dist');
  return [dir, join(dir, 'document-runtime-chunks')].flatMap((folder) =>
    readdirSync(folder)
      .filter((name) => /^(?:docx-engine\.es|parts-header-footer-[\w-]+|content-controls-cc-a-[\w-]+)\.js$/.test(name))
      .map((name) => join(folder, name)));
}

export function superdocJustifyFit(): Plugin {
  let root = process.cwd();
  const paths = new Set<string>();
  return {
    name: 'superdoc-justify-fit',
    enforce: 'pre',
    configResolved(config) { root = config.root; },
    buildStart() {
      const { version } = JSON.parse(readFileSync(join(root, 'node_modules/superdoc/package.json'), 'utf8'));
      if (version !== '2.37.0') throw new Error(`Review the SuperDoc justification workaround for version ${version}.`);
      paths.clear();
      const chunks = fitChunks(root);
      if (chunks.length !== 4) throw new Error('Cannot locate all four SuperDoc justification fit implementations.');
      for (const path of chunks) {
        patchJustifyFit(readFileSync(path, 'utf8'));
        // Vite resolves dependencies through their real path, including symlinks.
        paths.add(path.split('\\').join('/'));
      }
    },
    transform(source, id) {
      const path = id.split('\\').join('/').split('?')[0]!;
      if (!paths.has(path) && !/\/@superdoc\/docx-engine\/dist\/(?:document-runtime-chunks\/)?(?:docx-engine\.es|parts-header-footer-[\w-]+|content-controls-cc-a-[\w-]+)\.js$/.test(path)) return;
      return { code: patchJustifyFit(source), map: null };
    },
  };
}
