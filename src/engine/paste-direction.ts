/** Restore direction for complete HTML paragraphs without inventing paragraph marks.
 * SuperDoc 2.37 only consumes pPrXml on complete blocks. A final partial block
 * therefore keeps the engine's existing behavior: forcing it complete would
 * split the destination suffix into an extra paragraph (issue #170).
 */
import { generate, parse, type CssNode, type List } from 'css-tree';
import { calculate, compare } from 'specificity';
import type { PasteBlock, PasteFragment, PasteParagraph } from './paste-formatting';

type Specificity = ReturnType<typeof calculate>;

type Direction = 'rtl' | 'ltr';
type DirectionValue = Direction | 'inherit';
export interface SourceParagraph {
  text: string;
  direction: Direction | null;
}

const BLOCK = 'p, h1, h2, h3, h4, h5, h6, li, div, blockquote, pre';
const BIDI_PPR = '<w:pPr><w:bidi/></w:pPr>';
const RTL_ALIGNMENT: Readonly<Record<string, string>> = { right: 'left', left: 'right', center: 'center', justify: 'justify' };
interface Declaration { value: DirectionValue; important: boolean }
interface CascadeValue extends Declaration { specificity: Specificity; inline: boolean }
const ZERO: Specificity = { A: 0, B: 0, C: 0 };

function declaration(nodes: List<CssNode>): Declaration | null {
  let found: Declaration | null = null;
  nodes.forEach((node) => {
    if (node.type !== 'Declaration' || node.property.toLowerCase() !== 'direction') return;
    const value = generate(node.value).trim().toLowerCase();
    if (!['rtl', 'ltr', 'inherit', 'unset', 'initial'].includes(value)) return;
    const important = Boolean(node.important);
    if (found?.important && !important) return;
    found = { value: value === 'initial' ? 'ltr' : value === 'unset' ? 'inherit' : value as DirectionValue, important };
  });
  return found;
}

function inlineDirection(element: Element): Declaration | null {
  try {
    const ast = parse(element.getAttribute('style') ?? '', { context: 'declarationList' });
    return ast.type === 'DeclarationList' ? declaration(ast.children) : null;
  } catch { return null; }
}

/** Later source order breaks ties only after importance and specificity. */
function wins(candidate: CascadeValue, previous: CascadeValue | undefined): boolean {
  if (!previous) return true;
  if (candidate.important !== previous.important) return candidate.important;
  if (candidate.inline !== previous.inline) return candidate.inline;
  return compare(candidate.specificity, previous.specificity) >= 0;
}

/** Parse inert CSS; no clipboard markup or resource is mounted in the live page. */
function directions(doc: Document): WeakMap<Element, CascadeValue> {
  const values = new WeakMap<Element, CascadeValue>();
  function rules(nodes: List<CssNode>): void {
    nodes.forEach((node) => {
      if (node.type === 'Atrule') {
        const condition = node.prelude ? generate(node.prelude) : '';
        const active = node.name.toLowerCase() === 'media'
          ? typeof matchMedia === 'function' && matchMedia(condition).matches
          : node.name.toLowerCase() === 'supports' && typeof CSS !== 'undefined' && typeof CSS.supports === 'function' && CSS.supports(condition);
        // Word's @font-face, @page and @list do not declare element direction.
        if (active && node.block) rules(node.block.children);
        return;
      }
      if (node.type !== 'Rule' || node.prelude.type !== 'SelectorList') return;
      const declared = declaration(node.block.children);
      if (!declared) return;
      node.prelude.children.forEach((selector) => {
        try {
          const text = generate(selector);
          const candidate = { ...declared, specificity: calculate(text), inline: false };
          // One selector query per rule, rather than retesting all rules at
          // every paragraph and every ancestor.
          for (const element of doc.querySelectorAll(text)) {
            if (wins(candidate, values.get(element))) values.set(element, candidate);
          }
        } catch { /* Invalid/unsupported Word selectors have no effect. */ }
      });
    });
  }
  for (const style of doc.querySelectorAll('style')) {
    const media = style.getAttribute('media');
    if (media && (typeof matchMedia !== 'function' || !matchMedia(media).matches)) continue;
    try {
      const ast = parse((style.textContent ?? '').replace(/<!--|-->/g, ' '));
      if (ast.type === 'StyleSheet') rules(ast.children);
    } catch { /* An invalid stylesheet must not abort paste. */ }
  }
  return values;
}

function normalized(text: string): string {
  return text.replace(/[\s\u200e\u200f\u202a-\u202e\u2066-\u2069]+/g, '');
}

/** A nested list item is a separate paragraph; its parent still owns its own text. */
function paragraphText(element: Element): { text: string; nested: boolean } {
  const chunks: string[] = [];
  let nested = false;
  const walker = element.ownerDocument.createTreeWalker(element, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      if (node.nodeType !== Node.ELEMENT_NODE) return NodeFilter.FILTER_ACCEPT;
      const child = node as Element;
      if (child.matches(BLOCK) || child.localName === 'table') {
        nested = true;
        return NodeFilter.FILTER_REJECT;
      }
      if (/mso-list\s*:\s*ignore/i.test(child.getAttribute('style') ?? '')) return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_ACCEPT;
    },
  });
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType === Node.TEXT_NODE) chunks.push(node.nodeValue ?? '');
  }
  return { text: normalized(chunks.join('')), nested };
}

export function sourceParagraphs(html: string): SourceParagraph[] {
  if (typeof DOMParser === 'undefined' || !html) return [];
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const cascade = directions(doc);
  const inherited = new WeakMap<Element, Direction | null>();
  function direction(element: Element): Direction | null {
    const ancestors: Element[] = [];
    let node: Element | null = element;
    while (node && !inherited.has(node)) {
      ancestors.push(node);
      node = node.parentElement;
    }
    let resolved = node ? inherited.get(node)! : null;
    for (let ancestor = ancestors.pop(); ancestor; ancestor = ancestors.pop()) {
      let own = cascade.get(ancestor);
      const inline = inlineDirection(ancestor);
      if (inline) {
        const candidate = { ...inline, specificity: ZERO, inline: true };
        if (wins(candidate, own)) own = candidate;
      }
      const dir = ancestor.getAttribute('dir')?.toLowerCase();
      const value = own?.value ?? (dir === 'rtl' || dir === 'ltr' ? dir : 'inherit');
      if (value !== 'inherit') resolved = value;
      inherited.set(ancestor, resolved);
    }
    return resolved;
  }
  const out: SourceParagraph[] = [];
  for (const element of doc.body.querySelectorAll(BLOCK)) {
    if (element.closest('table')) continue;
    const { text, nested } = paragraphText(element);
    if (!text && nested) continue;
    out.push({ text, direction: direction(element) });
  }
  return out;
}

function blockText(block: PasteParagraph): string {
  return normalized((block.runs ?? []).map((run) => (typeof run.text === 'string' ? run.text : '')).join(''));
}

function rtlParagraph(block: PasteParagraph): PasteParagraph {
  const props = block.paragraphProps as { alignment?: string } | undefined;
  const alignment = props?.alignment !== undefined ? RTL_ALIGNMENT[props.alignment] : undefined;
  return {
    ...block,
    ...(props ? { paragraphProps: { ...props, ...(alignment ? { alignment } : {}) } } : {}),
    pPrXml: BIDI_PPR,
    complete: true,
  };
}

export function withSourceDirection<T extends PasteFragment>(fragment: T, source: string | readonly SourceParagraph[]): T {
  const sources = typeof source === 'string' ? sourceParagraphs(source) : source;
  if (!sources.some((paragraph) => paragraph.direction === 'rtl')) return fragment;
  const byText = new Map<string, { indices: number[]; cursor: number }>();
  sources.forEach((paragraph, index) => {
    let queue = byText.get(paragraph.text);
    if (!queue) byText.set(paragraph.text, queue = { indices: [], cursor: 0 });
    queue.indices.push(index);
  });
  let next = 0;
  let changed = false;
  const original = fragment.blocks ?? [];
  const blocks = original.map((block: PasteBlock, index): PasteBlock => {
    if (block.kind !== 'paragraph' && block.kind !== 'heading') return block;
    const paragraph = block as PasteParagraph;
    const queue = byText.get(blockText(paragraph));
    if (!queue) return block;
    while (queue.cursor < queue.indices.length && queue.indices[queue.cursor]! < next) queue.cursor++;
    const found = queue.indices[queue.cursor++];
    if (found === undefined) return block;
    next = found + 1;
    if (sources[found]!.direction !== 'rtl' || paragraph.pPrXml !== undefined) return block;
    // The final block may be a partial paragraph. No following block means
    // there is no copied paragraph mark to justify making it complete.
    if (paragraph.complete !== true && index === original.length - 1) return block;
    if (index === 0 && paragraph.paragraphProps === undefined && !paragraph.listIntent && paragraph.kind !== 'heading') return block;
    changed = true;
    return rtlParagraph(paragraph);
  });
  return changed ? { ...fragment, blocks } : fragment;
}
