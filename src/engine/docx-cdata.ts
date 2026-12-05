/**
 * SuperDoc reads CDATA delimiters as literal text (#4154). In 2.37 even untouched
 * paragraphs are serialized again, so saving exposes the delimiters in Word.
 * Normalize CDATA to equivalent XML character data before import. Escaping the
 * content preserves its XML value, including literal entities and markup.
 */
export function normalizeCdata(xml: string): string | null {
  if (!xml.includes('<![CDATA[')) return null;
  const tokens = /<!--|<\?|<!\[CDATA\[/g;
  const pieces: string[] = [];
  let copied = 0;
  for (let match = tokens.exec(xml); match; match = tokens.exec(xml)) {
    const opener = match[0];
    const closer = opener === '<!--' ? '-->' : opener === '<?' ? '?>' : ']]>';
    const end = xml.indexOf(closer, tokens.lastIndex);
    // Do not rewrite an incomplete XML construct or anything after it.
    if (end < 0) return null;
    if (opener === '<![CDATA[') {
      const text = xml.slice(tokens.lastIndex, end)
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
      pieces.push(xml.slice(copied, match.index), text);
      copied = end + closer.length;
    }
    tokens.lastIndex = end + closer.length;
  }
  if (!pieces.length) return null;
  pieces.push(xml.slice(copied));
  return pieces.join('');
}
