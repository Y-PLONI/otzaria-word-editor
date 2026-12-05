/**
 * „עמודות ← שתיים” על טקסט מסומן: רק הפסקאות שבבחירה עוברות לשני טורים, כמו ב-Word.
 *
 * הדרך היא הרצועה עצמה (לחיצה על „עמודות” ו„שתיים”), והבדיקה נעשית בשני מקומות:
 * - ב-docx: שלושה `sectPr`, `w:num="2"` רק על האמצעי, ואותן חמש פסקאות בלי פסקה
 *   ריקה נוספת. המקטע שאחרי הבחירה מסומן `continuous`, כי בלי זה Word פותח בו עמוד חדש.
 * - בעורך: עמוד אחד, ושתי הפסקאות שבבחירה מצוירות זו לצד זו.
 * ואחר כך סמן בלי בחירה ו„אחת”: הפעולה חלה על כל המקטעים, כמו קודם.
 *
 * דורש superdoc 2.33 ומעלה. עד 2.32 המקטע שנוצר באמצע הגוף לא הופיע ב-`sections.list` (#4139).
 */
import { openApp, createReport, sleep } from './harness.mjs';

const WORDS = ['אחת', 'שתיים', 'שלוש', 'ארבע', 'חמש'];
const report = createReport('עמודות לטקסט נבחר', { strict: true });
const app = await openApp({ name: 'columns-selection', port: Number(process.env.QA_PORT ?? 9671) });

const sectPrs = (xml) => (xml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g) ?? []).map((s) => ({
  type: /<w:type w:val="([^"]+)"/.exec(s)?.[1] ?? null,
  num: Number(/<w:cols\b[^>]*w:num="(\d+)"/.exec(s)?.[1] ?? 1),
}));
const paragraphTexts = (xml) => {
  const body = xml.slice(xml.indexOf('<w:body>'));
  return (body.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? []).map((p) =>
    (p.match(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, '')).join(''));
};
const painted = () => app.js(`JSON.stringify({
  pages: document.querySelectorAll('.superdoc-page').length,
  lines: [...document.querySelectorAll('.superdoc-line')].map((l) => {
    const r = l.getBoundingClientRect();
    return { text: l.textContent.trim(), left: Math.round(r.left), right: Math.round(r.right), top: Math.round(r.top) };
  }),
})`).then(JSON.parse);

try {
  await app.caretPara('', { verifyMs: 15_000 });
  for (const [i, word] of WORDS.entries()) {
    if (i > 0) await app.press('Enter', 'Enter', 13, 0, '\r');
    await app.type(word, 30);
  }
  await sleep(1200);
  await app.tab('פריסה');

  // בחירה מתחילת „שתיים” עד סוף „שלוש”
  await app.caretPara('שתיים');
  await app.press('Home', 'Home', 36);
  await app.press('ArrowDown', 'ArrowDown', 40, 8);
  await app.press('End', 'End', 35, 8);
  await sleep(700);
  const selected = JSON.parse(await app.js(
    `window.__qa.doc().selection.current().then((s) => JSON.stringify((s?.target?.segments ?? []).length))`,
  ));
  if (selected !== 2) throw new Error(`הבחירה לא תפסה שתי פסקאות (${selected})`);

  if (!(await app.openMenu('עמודות'))) throw new Error('אין כפתור „עמודות” ברצועה');
  if (!(await app.clickMenu('שתיים', { after: 2500 }))) throw new Error('אין „שתיים” בתפריט העמודות');

  const xml = (await app.docx())['word/document.xml'];
  const sects = sectPrs(xml);
  const texts = paragraphTexts(xml);
  const expected = [{ type: 'continuous', num: 1 }, { type: 'continuous', num: 2 }, { type: 'continuous', num: 1 }];
  if (JSON.stringify(sects) === JSON.stringify(expected)) report.pass('docx: שלושה מקטעים, שני טורים רק באמצעי', JSON.stringify(sects));
  else report.fail('docx: שלושה מקטעים, שני טורים רק באמצעי', JSON.stringify(sects));
  if (JSON.stringify(texts) === JSON.stringify(WORDS)) report.pass('docx: אותן חמש פסקאות, בלי פסקה ריקה');
  else report.fail('docx: אותן חמש פסקאות, בלי פסקה ריקה', JSON.stringify(texts));

  const view = await painted();
  const line = (text) => view.lines.find((l) => l.text === text);
  const [two, three, four] = [line('שתיים'), line('שלוש'), line('ארבע')];
  if (view.pages === 1) report.pass('עורך: הכול בעמוד אחד');
  else report.fail('עורך: הכול בעמוד אחד', `${view.pages} עמודים — המקטע שאחרי הבחירה פתח עמוד חדש`);
  const sideBySide = two && three && Math.abs(two.top - three.top) < 4 && two.left > three.right;
  if (sideBySide) report.pass('עורך: „שתיים” בטור הימני ו„שלוש” בשמאלי, באותו גובה', JSON.stringify([two, three]));
  else report.fail('עורך: „שתיים” בטור הימני ו„שלוש” בשמאלי, באותו גובה', JSON.stringify(view.lines));
  const fullWidth = four && three && four.right - four.left > (three.right - three.left) * 1.6;
  if (fullWidth) report.pass('עורך: „ארבע” חזר לרוחב מלא');
  else report.fail('עורך: „ארבע” חזר לרוחב מלא', JSON.stringify([three, four]));

  // סמן בלי בחירה: „אחת” חלה על כל המקטעים
  await app.caretPara('חמש');
  if (!(await app.openMenu('עמודות'))) throw new Error('אין כפתור „עמודות” ברצועה');
  if (!(await app.clickMenu('אחת', { after: 2500 }))) throw new Error('אין „אחת” בתפריט העמודות');
  const after = sectPrs((await app.docx())['word/document.xml']);
  if (after.length === 3 && after.every((s) => s.num === 1)) report.pass('בלי בחירה: „אחת” על כל המקטעים', JSON.stringify(after));
  else report.fail('בלי בחירה: „אחת” על כל המקטעים', JSON.stringify(after));

  const errors = (await app.messages()).filter((m) => /נכשל/.test(String(m?.text ?? m)));
  if (errors.length === 0) report.pass('בלי הודעת כשל');
  else report.fail('בלי הודעת כשל', JSON.stringify(errors));

  // A partial paragraph cannot be isolated by section boundaries alone. Refuse
  // without mutating the surrounding text or silently changing the document.
  const beforePartial = (await app.docx())['word/document.xml'];
  await app.js(`(async () => {
    const sd = window.__otzariaEditor.superdoc;
    const selection = await sd.activeEditor.doc.selection.current();
    const point = { ...selection.selectionTarget.end, offset: 1 };
    return sd.ui.selection.apply({ kind: 'selection', start: point, end: { ...point, offset: 2 } });
  })()`);
  await sleep(350);
  await app.openMenu('עמודות');
  await app.clickMenu('שתיים', { after: 800 });
  const afterPartial = (await app.docx())['word/document.xml'];
  const partialStatus = await app.status();
  if (afterPartial === beforePartial && partialStatus.error && /פסקאות שלמות/.test(partialStatus.text)) {
    report.pass('בחירה חלקית: סירוב מפורש בלי לשנות טקסט או מקטעים');
  } else report.fail('בחירה חלקית: סירוב מפורש בלי לשנות טקסט או מקטעים', JSON.stringify(partialStatus));

} catch (error) {
  report.fail('השער הסתיים', String(error?.stack ?? error));
} finally {
  app.close();
}
report.print();
