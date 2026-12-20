/** Word RTL paste must preserve paragraph boundaries, CSS direction and history.
 * Uses event clipboardData only; never reads or writes the system clipboard.
 */
import assert from 'node:assert/strict';
import { openApp } from './harness.mjs';

const app = await openApp({ name: 'word-paste-direction', port: Number(process.env.QA_PORT ?? 9517) });
function paragraphs(xml) {
  return [...xml.matchAll(/<w:p(?: [^>]*)?>([\s\S]*?)<\/w:p>/g)].map((match) => ({
    text: [...match[1].matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((text) => text[1]).join(''),
    properties: match[1].match(/<w:pPr(?: [^>]*)?>[\s\S]*?<\/w:pPr>/)?.[0] ?? '',
  }));
}
async function exported() { return paragraphs((await app.docx())['word/document.xml']); }
async function reset(seed = '') {
  await app.js(`__qa.sd().activeEditor.doc.clearContent({})`);
  await app.caret(0);
  if (seed) {
    await app.js(`(async()=>{const sd=__qa.sd();const r=await sd.activeEditor.doc.clipboard.insert({target:sd.ui.selection.getSnapshot().selectionTarget,fragment:{kind:'superdoc.clipboard.fragment',version:'v2.2',blocks:[{kind:'paragraph',runs:[{text:${JSON.stringify(seed)}}]}]}});if(!r.success)throw Error(JSON.stringify(r))})()`);
    await app.sleep(200);
  }
}
async function paste(html, plain, intercepted = true) {
  const result = JSON.parse(await app.js(`(async()=>{
    const sd=__qa.sd(),target=document.activeElement;
    if(!sd.element.contains(target))throw Error('Paste target is outside the document');
    let finish;
    const done=new Promise(resolve=>finish=resolve);
    const onFinish=()=>finish();
    sd.element.addEventListener('otzaria:paste-finished',onFinish,{once:true});
    const data=new DataTransfer();data.setData('text/html',${JSON.stringify(html)});data.setData('text/plain',${JSON.stringify(plain)});
    const event=new ClipboardEvent('paste',{bubbles:true,cancelable:true,clipboardData:data});
    target.dispatchEvent(event);
    if(${intercepted}){
      let timeout;
      try{await Promise.race([done,new Promise((_,reject)=>{timeout=setTimeout(()=>reject(Error('Paste did not finish')),10000)})])}
      finally{clearTimeout(timeout);sd.element.removeEventListener('otzaria:paste-finished',onFinish)}
    }else{sd.element.removeEventListener('otzaria:paste-finished',onFinish)}
    return JSON.stringify({prevented:event.defaultPrevented,status:__qa.status()});
  })()`));
  assert.doesNotMatch(result.status?.text ?? '', /ההדבקה נכשלה|ההדבקה לא בוצעה/);
  await app.sleep(300);
}

try {
  await app.js(`__qa.sd().activeEditor.doc.styles.apply({target:{scope:'docDefaults',channel:'paragraph'},patch:{rightToLeft:false}})`);
  const wordStyle = '<style>p.MsoNormal{margin-top:0;margin-bottom:8pt;text-align:right;direction:rtl}</style>';
  await reset('אבגד');
  await app.caretPara('אבגד');
  await app.js(`(async()=>{const sd=__qa.sd(),t=structuredClone(sd.ui.selection.getSnapshot().selectionTarget);t.start.offset=2;t.end={...t.start};const r=await sd.ui.selection.apply(t);if(!r.ok)throw Error(JSON.stringify(r))})()`);
  await app.sleep(300);
  assert.equal(await app.js('__qa.sd().ui.selection.getSnapshot().selectionTarget.start.offset'), 2, 'the caret is settled in the middle before paste');
  await paste(`${wordStyle}<p class="MsoNormal" dir="rtl">שלום</p>`, 'שלום');
  assert.deepEqual((await exported()).map((p) => p.text), ['אב', 'שלוםגד'], 'partial final paragraph must not split the destination suffix');
  console.log('PASS partial Word paragraph preserves the destination suffix');

  await reset();
  await paste(`${wordStyle}<p class="MsoNormal">שלום</p><p class="MsoNormal">שורה</p>`, 'שלום\r\nשורה\r\n');
  const complete = (await exported()).filter((p) => p.text);
  assert.deepEqual(complete.map((p) => p.text), ['שלום', 'שורה']);
  for (const p of complete) { assert.match(p.properties, /<w:bidi\s*\/>/); assert.match(p.properties, /<w:jc w:val="left"/); }
  await app.js('__qa.sd().activeEditor.doc.history.undo()');
  assert.equal((await exported()).map((p) => p.text).join(''), '', 'one Undo removes the entire paste');
  await app.js('__qa.sd().activeEditor.doc.history.redo()');
  assert.deepEqual((await exported()).filter((p) => p.text), complete, 'Redo restores direction and alignment');
  console.log('PASS complete Word RTL paragraphs, alignment, single Undo and Redo');

  await reset();
  await paste('<style>p.normal{direction:ltr} p{direction:rtl}</style><p class="normal" style="text-align:left">English paragraph</p>', 'English paragraph', false);
  const english = (await exported()).find((p) => p.text === 'English paragraph');
  assert(english, 'native LTR paste inserts the paragraph');
  assert.doesNotMatch(english.properties, /<w:bidi\s*\/>/);
  assert.match(english.properties, /<w:jc w:val="left"/);
  console.log('PASS CSS specificity keeps English LTR on the native paste path');

  await reset();
  await paste('<ul dir="rtl"><li>אב<ul><li>בן</li></ul></li></ul><p dir="rtl" style="text-align:right">סוף</p>', 'אב\r\nבן\r\nסוף\r\n');
  const nested = (await exported()).filter((p) => p.text);
  assert.deepEqual(nested.map((p) => p.text), ['אב', 'בן', 'סוף']);
  for (const p of nested) assert.match(p.properties, /<w:bidi\s*\/>/);
  assert.match(nested[0].properties, /<w:numPr>/);
  assert.match(nested[1].properties, /<w:numPr>/);
  assert.match(nested[1].properties, /<w:ilvl w:val="1"/);
  console.log('PASS nested list parent and child retain direction and numbering');
} finally { app.close(); }
