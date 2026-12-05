import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import type { Plugin } from 'vite';

interface Atom { get(key: string): unknown; }
interface AtomArray { toArray(): Atom[]; delete(index: number, count: number): void; }
interface Block { get(key: string): unknown; }
interface Change { rsid?: unknown; kind?: unknown; author?: unknown; email?: unknown; s: number; e: number; }
interface NativeChange { rsid?: unknown; kind?: unknown; author?: unknown; email?: unknown; start: Atom; end: Atom; }
interface EmptyPair { start: Atom; end: Atom; startArray: AtomArray; endArray: AtomArray; }

/** The wrapper writer and text formatter already traverse physical tails. Its
 * change metadata reader must use the same concatenated Y.Text coordinates.
 */
export function chainLinkChanges(chain: Block[], read: (block: Block) => NativeChange[], at: (atom: Atom) => number): Change[] {
  const changes: Change[] = [];
  let shift = 0;
  for (const block of chain) {
    for (const change of read(block)) changes.push({
      rsid: change.rsid, kind: change.kind, author: change.author, email: change.email,
      s: shift + at(change.start), e: shift + at(change.end),
    });
    shift += (block.get('text') as { length: number }).length;
  }
  return changes;
}

/** Keep the upstream rejection for insertion, foreign changes, nested links,
 * and non-text content. Only the app's explicit, nonempty wrap operation is
 * extended; no document text, paragraph identity, or unrelated link is rebuilt.
 */
export function canWrapMergedLink(
  paragraph: { runs: Array<{ text: string; link?: unknown; nestedAtomId?: unknown; math?: unknown; noteRef?: unknown; atomText?: unknown; sdt?: unknown; fieldAtomId?: unknown }> },
  target: { anchor: { paragraphId: string; offset: number }; focus: { paragraphId: string; offset: number } },
  link: { url?: string }, options: { apiWrapSource?: boolean }, editing: boolean,
  changes: Change[], owns: (change: Change) => boolean,
): boolean {
  if (!options.apiWrapSource || target.anchor.paragraphId !== target.focus.paragraphId || !link.url
    || !/^otzaria:\/\/open\/(?:(?:book|pdf)\/[1-9]\d*|detection)(?:\?[^\s#]*)?$/i.test(link.url)) return false;
  const start = Math.min(target.anchor.offset, target.focus.offset), end = Math.max(target.anchor.offset, target.focus.offset);
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || start >= end) return false;
  if (changes.length && (!editing || changes.some((change) => change.kind !== 'ins' || !owns(change)))) return false;
  let offset = 0;
  for (const run of paragraph.runs) {
    const next = offset + run.text.length;
    if (offset <= end && next >= start && (run.link || run.nestedAtomId || run.math || run.noteRef || run.atomText || run.sdt || run.fieldAtomId)) return false;
    offset = next;
  }
  return end <= offset;
}

/** Delete only adjacent empty wrapper pairs, never their text or other atoms.
 * They survive ordinary deletion but cannot be removed through the engine's
 * XML-replay API on a merged paragraph. Physical offsets are summed just like
 * the native wrapper writer. Collection is read-only; removal happens inside
 * the same native transaction that writes the replacement link.
 */
export function emptyLinkAtoms(chain: Block[], start: number, end: number, at: (atom: Atom) => number): EmptyPair[] {
  const entries: Array<{ atom: Atom; array: AtomArray; offset: number }> = [];
  let shift = 0;
  for (const block of chain) {
    const array = block.get('atoms') as AtomArray | undefined;
    if (array && typeof array.toArray === 'function') for (const atom of array.toArray()) {
      if (atom && typeof atom.get === 'function') entries.push({ atom, array, offset: shift + at(atom) });
    }
    shift += (block.get('text') as { length: number }).length;
  }
  const pairs: EmptyPair[] = [];
  for (let i = 0; i + 1 < entries.length; i++) {
    const a = entries[i]!, b = entries[i + 1]!;
    if (a.offset < start || a.offset > end || a.offset !== b.offset
      || a.atom.get('length') !== 0 || b.atom.get('length') !== 0
      || a.atom.get('kind') !== 'preserved' || b.atom.get('kind') !== 'preserved') continue;
    const xml = String(a.atom.get('xml') ?? '');
    if (xml.endsWith('/>')) continue;
    const open = xml.match(/^<((?:[\w.-]+:)?hyperlink)(?:[^>"']|"[^"]*"|'[^']*')*>$/);
    if (open && String(b.atom.get('xml')) === `</${open[1]}>`) pairs.push({ start: a.atom, end: b.atom, startArray: a.array, endArray: b.array });
  }
  return pairs;
}

export function removeEmptyLinkAtoms(pairs: EmptyPair[]): void {
  for (const pair of pairs) {
    const end = pair.endArray.toArray().indexOf(pair.end);
    if (end < 0 || pair.startArray.toArray().indexOf(pair.start) < 0) continue;
    if (end >= 0) pair.endArray.delete(end, 1);
    const start = pair.startArray.toArray().indexOf(pair.start);
    if (start >= 0) pair.startArray.delete(start, 1);
  }
}

const REASON = 'paragraph\\x20with\\x20merged\\x20tails\\x20(cut)';
const GUARD = /if\(([\w$]+)\['chainOf'\]\(([\w$]+)\)\['length'\]!==0x1\)return\{'status':'error','reason':'paragraph\\x20with\\x20merged\\x20tails\\x20\(cut\)'\};/;
const TRACKED = /([\w$]+)=([\w$]+)\(([\w$]+)\)\['map'\]\(([\w$]+)=>\(\{'rsid':\4\['rsid'\],'kind':\4\['kind'\],'author':\4\['author'\],'email':\4\['email'\],'s':([\w$]+)\(\4\['start'\]\),'e':\5\(\4\['end'\]\)\}\)\)/g;

export function patchMergedLinks(source: string): string {
  let selected: { start: number; end: number; body: string } | undefined;
  for (let offset = source.indexOf(REASON); offset >= 0; offset = source.indexOf(REASON, offset + REASON.length)) {
    const start = source.lastIndexOf('function ', offset), next = source.indexOf('}function ', offset), end = next + 1;
    const body = source.slice(start, end);
    if (next < 0 || body.length > 20_000 || !body.includes("['apiWrapSource']") || !GUARD.test(body)) continue;
    if (selected) throw new Error('Multiple native hyperlink resolvers; review the merged-link workaround.');
    selected = { start, end, body };
  }
  if (!selected) throw new Error('SuperDoc merged hyperlink resolver changed; review the workaround.');
  let body = selected.body;
  const signature = body.match(/^function [\w$]+\(([\w$]+),[\w$]+,([\w$]+),([\w$]+),[\w$]+=!0x1,([\w$]+)=\{\}\)/);
  const guard = body.match(GUARD);
  const maps = [...body.matchAll(TRACKED)];
  const foreign = body.match(/if\(([\w$]+)&&!([\w$]+)&&([\w$]+)\['some'\]\(([\w$]+)=>\4\['kind'\]==='ins'&&!([\w$]+)\(\4\)/);
  if (!signature || !guard || maps.length !== 1 || !foreign) throw new Error('Native hyperlink metadata guards changed.');
  const [, editor, target, link, options] = signature;
  const [, view, block] = guard;
  const [, , read, mappedBlock, , at] = maps[0]!;
  const paragraph = body.match(new RegExp(`([\\w$]+)=${view}\\?\\.\\['paragraphs'\\]\\[${view}\\['indexOf'\\]\\([\\w$]+\\)\\]`))?.[1];
  const raw = paragraph && body.match(new RegExp(`const ([\\w$]+)=([\\w$]+)\\(${paragraph},([\\w$]+)\\),([\\w$]+)=\\3===[\\w$]+\\?\\1\\+[\\w$]+\\['length'\\]:\\2\\(${paragraph},[\\w$]+\\);`));
  const transaction = `${editor}['transact'](()=>{`;
  if (!paragraph || !raw || mappedBlock !== block || body.split(transaction).length !== 2) throw new Error('Native hyperlink coordinate mapping changed.');
  const chain = `${view}['chainOf'](${block})`;
  const validation = `if(${chain}['length']!==0x1&&!__oweCanWrapMerged(${paragraph},${target},${link},${options},!!${foreign[1]},${foreign[3]},${foreign[5]}))return{'status':'error','reason':'${REASON}'};const __oweEmptyLinks=${chain}['length']!==0x1?__oweEmptyLinkAtoms(${chain},${raw[1]},${raw[4]},${at}):[];`;
  body = body.replace(guard[0], '')
    .replace(maps[0]![0], `${maps[0]![1]}=__oweChainLinkChanges(${chain},${read},${at})`)
    .replace(foreign[0], validation + foreign[0])
    .replace(transaction, transaction + '__oweRemoveEmptyLinkAtoms(__oweEmptyLinks);');
  const helpers = [
    [canWrapMergedLink, '__oweCanWrapMerged'], [chainLinkChanges, '__oweChainLinkChanges'],
    [emptyLinkAtoms, '__oweEmptyLinkAtoms'], [removeEmptyLinkAtoms, '__oweRemoveEmptyLinkAtoms'],
  ].map(([fn, name]) => (fn as Function).toString().replace(/^function [^(]+\(/, `function ${name}(`)).join('\n');
  return source.slice(0, selected.start) + helpers + '\n' + body + source.slice(selected.end);
}

export function mergedLinkChunks(root: string): string[] {
  const dist = join(root, 'node_modules/@superdoc/docx-engine/dist');
  return [dist, join(dist, 'document-runtime-chunks')].flatMap((dir) => readdirSync(dir)
    .filter((name) => /^(?:docx-engine\.es|collaboration-worker|host-[\w-]+|typed-document-engine-[\w-]+)\.js$/.test(name))
    .map((name) => join(dir, name)));
}

export function superdocMergedLinks(): Plugin {
  let root = process.cwd();
  return {
    name: 'superdoc-merged-links', enforce: 'pre',
    configResolved(config) { root = config.root; },
    buildStart() {
      const { version } = JSON.parse(readFileSync(join(root, 'node_modules/superdoc/package.json'), 'utf8'));
      if (version !== '2.37.0') throw new Error(`Review the SuperDoc merged-link workaround for version ${version}.`);
      const paths = mergedLinkChunks(root);
      if (paths.length !== 4) throw new Error('Cannot locate all native hyperlink resolvers.');
      for (const path of paths) patchMergedLinks(readFileSync(path, 'utf8'));
    },
    transform(source, id) {
      const path = id.split('\\').join('/').split('?')[0]!;
      if (!/\/@superdoc\/docx-engine\/dist\/(?:document-runtime-chunks\/)?(?:docx-engine\.es|collaboration-worker|host-[\w-]+|typed-document-engine-[\w-]+)\.js$/.test(path)) return;
      return { code: patchMergedLinks(source), map: null };
    },
  };
}
