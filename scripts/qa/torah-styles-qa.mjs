/**
 * „סגנון תורני” מול המנוע האמיתי (issue #48): לחיצה על הכפתור מוסיפה את הסגנון
 * למסמך ומחילה אותו, לחיצה שנייה אינה יוצרת עותק, ושום דבר אחר במסמך לא זז.
 *
 * הרצה:  npm run build && node scripts/qa/torah-styles-qa.mjs   (QA_PORT דורס 9878)
 */
import assert from 'node:assert/strict';
import { openApp, sleep } from './harness.mjs';

const app = await openApp({ name: 'torah-styles', port: Number(process.env.QA_PORT ?? 9878), settle: 1000 });
try {
  const ask = async (code) => JSON.parse(await app.js(`(async()=>JSON.stringify(await (${code})))()`));
  const catalog = () => ask("window.__qa.doc().styles.getCatalog({view:'currentDocument'}).then(c=>c.items.map(s=>({id:s.id,name:s.name})))");
  const definitions = (xml, name) =>
    (xml.match(/<w:style\b[^>]*>[\s\S]*?<\/w:style>/g) ?? []).filter((s) => s.includes(`<w:name w:val="${name}"/>`));
  const part = (xml, tag) => xml.match(new RegExp(`<w:${tag}\\b[^>]*>[\\s\\S]*?</w:${tag}>|<w:${tag}\\b[^>]*/>`))?.[0];
  const appliedStyle = (files) => files['word/document.xml'].match(/<w:pStyle w:val="([^"]+)"/)?.[1] ?? null;
  const color = () => app.js("getComputedStyle(document.querySelector('.editor-stack .superdoc-text-run')).color");

  /** לוחצת וממתינה עד שהפסקה נושאת את הסגנון בשם הזה. */
  async function press(name) {
    assert.equal(await app.click(name), true, `הכפתור „${name}” לא נמצא`);
    for (let attempt = 0; attempt < 20; attempt++) {
      await sleep(500);
      const files = await app.docx();
      const [definition] = definitions(files['word/styles.xml'], name);
      const id = definition?.match(/w:styleId="([^"]+)"/)?.[1];
      if (id && appliedStyle(files) === id) return { files, id, definition };
    }
    throw new Error(`„${name}” לא הוחל: ${JSON.stringify(await app.messages())}`);
  }

  await app.caretPara('', { verifyMs: 10_000 });
  await app.type('הקשו בתוספות', 30);
  const before = await app.docx();
  await app.tab('✦ אוצריא');

  const chidush = await press('חידוש');
  assert.match(chidush.definition, /<w:bidi\/>/);
  assert.match(chidush.definition, /<w:rtl\/>/);
  assert.equal(await color(), 'rgb(31, 56, 100)');
  assert.ok((await catalog()).some((s) => s.id === chidush.id && s.name === 'חידוש'), 'הסגנון אינו בקטלוג');

  const kushya = await press('קושיא');
  assert.notEqual(kushya.id, chidush.id);
  assert.equal(await color(), 'rgb(156, 28, 28)');

  const again = await press('חידוש');
  assert.equal(again.id, chidush.id);
  assert.equal(definitions(again.files['word/styles.xml'], 'חידוש').length, 1, 'נוצר עותק שני של הסגנון');

  assert.equal(part(again.files['word/styles.xml'], 'docDefaults'), part(before['word/styles.xml'], 'docDefaults'));
  assert.equal(part(again.files['word/document.xml'], 'sectPr'), part(before['word/document.xml'], 'sectPr'));
  assert.equal(await ask('window.__qa.doc().getText({})'), 'הקשו בתוספות');
  console.log('PASS: torah styles created once, applied, RTL, in catalog; docDefaults/sectPr/text unchanged');
} finally {
  app.close();
}
