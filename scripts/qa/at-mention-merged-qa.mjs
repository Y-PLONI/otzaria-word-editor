/**
 * Public-API regression checks for links in merged paragraph tails (SuperDoc
 * 2.37). A real Backspace merges two formatted paragraphs. Verify the resulting
 * link and its relationship/field, surrounding formatting, and one-step history.
 * Foreign revisions, existing links, controls and other URL schemes must fail
 * without changing the document. Header stories and ordinary table cells are
 * covered independently; no native engine objects or debug hooks are used.
 */
import assert from 'node:assert/strict';
import { openApp, createReport, unzip } from './harness.mjs';
import { buildDocx, zipStored, table } from './docx-fixtures.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TOKEN = '@פסחים לד';
const LABEL = 'פסחים דף לד';
const HREF = 'otzaria://open/book/42?index=1234';
const report = createReport('אזכור @ — מקטעים, עיצוב והיסטוריה', { strict: true });
const PORT = Number(process.env.QA_PORT ?? 9680);
const prefix = '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">PRE </w:t></w:r>';
const token = `<w:r><w:rPr><w:i/></w:rPr><w:t>${TOKEN}</w:t></w:r>`;
const suffix = '<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"> suffix</w:t></w:r>';

function fixture(kind) {
  let middle = token;
  if (kind === 'foreign') middle = '<w:ins w:id="7" w:author="Foreign Writer" w:date="2026-01-01T00:00:00Z">' + token + '</w:ins>';
  if (kind === 'control') middle = '<w:sdt><w:sdtPr><w:alias w:val="Proof"/></w:sdtPr><w:sdtContent>' + token + '</w:sdtContent></w:sdt>';
  if (kind === 'overlap') middle = '<w:hyperlink r:id="rId3">' + token + '</w:hyperlink>';
  if (kind === 'orphan') middle += '<w:hyperlink r:id="rId3"><w:r/></w:hyperlink>';
  const paragraphs = `<w:p>${prefix}</w:p><w:p><w:r><w:t xml:space="preserve">DROP </w:t></w:r>${middle}${suffix}</w:p>`;
  if (kind === 'table') return buildDocx({ body: table(`<w:p>${prefix}${token}${suffix}</w:p>`) });
  const parts = unzip(buildDocx({ body: kind === 'header' ? '<w:p><w:r><w:t>BODY UNCHANGED</w:t></w:r></w:p>' : paragraphs }));
  if (['header', 'overlap', 'orphan'].includes(kind)) {
    parts['word/document.xml'] = parts['word/document.xml'].replace('<w:document ', `<w:document xmlns:r="${R}" `);
  }
  if (kind === 'header') {
    parts['word/document.xml'] = parts['word/document.xml'].replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/>');
    parts['word/_rels/document.xml.rels'] = parts['word/_rels/document.xml.rels'].replace('</Relationships>', `<Relationship Id="rId3" Type="${R}/header" Target="header1.xml"/></Relationships>`);
    parts['[Content_Types].xml'] = parts['[Content_Types].xml'].replace('</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>');
    parts['word/header1.xml'] = `<w:hdr xmlns:w="${W}">${paragraphs}</w:hdr>`;
  }
  if (kind === 'overlap' || kind === 'orphan') {
    parts['word/_rels/document.xml.rels'] = parts['word/_rels/document.xml.rels'].replace('</Relationships>', `<Relationship Id="rId3" Type="${R}/hyperlink" Target="https://existing.invalid/original" TargetMode="External"/></Relationships>`);
  }
  return zipStored(parts);
}

function restoreFixture(bytes) {
  return `<script>(()=>{
    const bytes=Uint8Array.from(atob(${JSON.stringify(bytes.toString('base64'))}),c=>c.charCodeAt(0));
    const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'}));
    const h=window.__qaHost;
    h.replies['fs.resolveFileUrl']={url,name:'mention-context.docx',size:bytes.length};
    h.storage.session={version:2,activeId:'context',documents:[{id:'context',document:{token:'context',name:'mention-context.docx',writable:false},caret:null,draft:null,previousDraft:null}],view:{zoom:100,focusMode:false,ribbonTab:'home',ribbonCollapsed:false}};
  })();</script>`;
}

const textOf = (xml) => [...xml.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map((match) => match[1]).join('');
const unescapeXml = (text) => text.replace(/&quot;/g, '"').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
function state(parts, part) {
  const xml = parts[part];
  assert.equal(typeof xml, 'string', `missing ${part}`);
  const relPath = part.replace(/([^/]+)$/, '_rels/$1.rels');
  const targets = Object.fromEntries([...(parts[relPath] ?? '').matchAll(/<Relationship\b[^>]*>/g)].map(([tag]) => [
    /\bId="([^"]+)"/.exec(tag)?.[1], /\bTarget="([^"]+)"/.exec(tag)?.[1],
  ]));
  const links = [...xml.matchAll(/<w:hyperlink\b([^>]*)>([\s\S]*?)<\/w:hyperlink>/g)].map((match) => ({
    text: textOf(match[2]), href: unescapeXml(targets[/\br:id="([^"]+)"/.exec(match[1])?.[1]] ?? ''),
  }));
  const runs = [...xml.matchAll(/<w:r\b[\s\S]*?<\/w:r>/g)].map(([run]) => ({
    text: textOf(run), properties: /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(run)?.[0] ?? '',
  })).filter((run) => run.text);
  const fields = [...xml.matchAll(/<w:instrText(?:\s[^>]*)?>([\s\S]*?)<\/w:instrText>/g)]
    .flatMap((match) => [...unescapeXml(match[1]).matchAll(/HYPERLINK\s+"([^"]+)"/g)].map((field) => field[1]));
  return { text: textOf(xml), runs, links, fields };
}

async function prepare(app, kind) {
  const story = kind === 'header' ? { kind: 'story', storyType: 'headerFooterPart', refId: 'rId3' } : { kind: 'story', storyType: 'body' };
  if (kind === 'table') {
    // caretPara verifies against body blocks and cannot verify cell paragraphs.
    await app.clickSel('.superdoc-text-run', 0, { after: 500 });
    return app.js(`(async()=>{
      const t=(await window.__qa.doc().selection.current()).selectionTarget;
      return {blockId:t.end.blockId,story:t.story??t.end.story??${JSON.stringify(story)}};
    })()`);
  }
  const context = await app.js(`(async()=>{
    const sd=window.__qa.sd(),d=sd.activeEditor.doc,story=${JSON.stringify(story)};
    const blocks=(await d.blocks.list({includeText:true,in:story})).blocks;
    if(blocks.length!==2)throw new Error('expected two fixture paragraphs');
    const result=await sd.ui.selection.apply({kind:'selection',start:{kind:'text',blockId:blocks[0].nodeId,offset:4,story},end:{kind:'text',blockId:blocks[1].nodeId,offset:5,story},story});
    if(result?.ok===false)throw new Error(JSON.stringify(result));
    return {blockId:blocks[0].nodeId,story};
  })()`);
  await app.sleep(250);
  await app.press('Backspace', 'Backspace', 8, 0);
  await app.sleep(600);
  return context;
}

const cases = [
  { name: 'merged: direct replacement', kind: 'body' },
  { name: 'merged: own tracked replacement', kind: 'body', tracked: true },
  { name: 'merged: foreign tracked insertion rejected', kind: 'foreign', tracked: true, reject: true },
  { name: 'merged: existing hyperlink rejected', kind: 'overlap', reject: true },
  { name: 'merged: content control rejected', kind: 'control', reject: true },
  { name: 'merged: unrelated URL scheme rejected', kind: 'external', reject: true },
  { name: 'merged: empty wrapper cleanup shares undo', kind: 'orphan' },
  { name: 'header: direct replacement', kind: 'header' },
  { name: 'header: own tracked replacement', kind: 'header', tracked: true },
  { name: 'table cell: direct replacement', kind: 'table' },
  { name: 'table cell: own tracked replacement', kind: 'table', tracked: true },
];

for (const [index, test] of cases.entries()) {
  const app = await openApp({ name: `mention-context-${index}`, port: PORT + index, buildDirectory: process.env.QA_BUILD_DIR, extra: restoreFixture(fixture(test.kind)) });
  try {
    const context = await prepare(app, test.kind);
    const part = test.kind === 'header' ? 'word/header1.xml' : 'word/document.xml';
    const beforeParts = await app.docx();
    const before = state(beforeParts, part);
    assert.equal(before.text, `PRE ${TOKEN} suffix`, 'fixture selection/merge must preserve the intended text');
    const result = await app.js(`(async()=>{
      const sd=window.__qa.sd(),d=sd.activeEditor.doc,context=${JSON.stringify(context)};
      ${test.tracked ? "await sd.setDocumentMode('suggesting');" : ''}
      const depth=d.history.get().undoDepth,p={kind:'text',blockId:context.blockId,story:context.story};
      let group,receipt,replaced;
      try{
        ${test.reject ? '' : `group=d.history.beginGroup();replaced=await d.insert({type:'text',value:${JSON.stringify(LABEL)},target:{kind:'selection',start:{...p,offset:4},end:{...p,offset:13},story:context.story}});if(replaced.success===false)throw new Error(JSON.stringify(replaced));`}
        receipt=await d.hyperlinks.wrap({target:{kind:'text',blockId:context.blockId,range:{start:4,end:${test.reject ? 13 : 4 + LABEL.length}},story:context.story},link:{destination:{href:${JSON.stringify(test.kind === 'external' ? 'https://unrelated.invalid/link' : HREF)}}}});
      }finally{if(group)d.history.endGroup({groupId:group.groupId})}
      return {receipt,depthBefore:depth,depthAfter:d.history.get().undoDepth};
    })()`);
    const afterParts = await app.docx();
    const after = state(afterParts, part);
    if (test.reject) {
      assert.equal(result.receipt?.success, false, 'unsafe context must be rejected');
      assert.equal(result.depthAfter, result.depthBefore, 'rejection must not create a history entry');
      assert.equal(afterParts[part], beforeParts[part], 'rejection must not rewrite text/formatting');
      assert.deepEqual(after, before);
    } else {
      assert.equal(result.receipt?.success, true, JSON.stringify(result.receipt));
      assert.equal(result.depthAfter, result.depthBefore + 1, 'the complete replacement must undo in one step');
      assert.equal(after.text, `PRE ${LABEL} suffix`);
      assert.equal(after.links.some((link) => link.text === ''), false, 'no orphan hyperlink may survive acceptance');
      assert.deepEqual(after.links.length ? after.links.map((link) => link.href) : after.fields, [HREF], 'verify actual hyperlink relationship or tracked field target');
      for (const text of ['PRE ', ' suffix']) {
        assert.deepEqual(after.runs.filter((run) => run.text === text), before.runs.filter((run) => run.text === text), `surrounding formatting: ${text}`);
      }
      const replacedRuns = after.runs.filter((run) => !['PRE ', ' suffix'].includes(run.text));
      assert.equal(replacedRuns.map((run) => run.text).join(''), LABEL);
      assert.ok(replacedRuns.every((run) => /<w:i(?:\s|\/)/.test(run.properties)), 'replacement retains original italic formatting');
      if (test.kind === 'header') assert.equal(afterParts['word/document.xml'], beforeParts['word/document.xml'], 'header edit must not rewrite the body');
      await app.js('window.__qa.doc().history.undo()');
      assert.deepEqual(state(await app.docx(), part), before, 'Undo restores original text, formatting and wrappers');
      await app.js('window.__qa.doc().history.redo()');
      assert.deepEqual(state(await app.docx(), part), after, 'Redo restores the link and its target');
    }
    report.pass(test.name);
  } catch (error) {
    report.fail(test.name, String(error?.stack ?? error));
  } finally {
    app.close();
  }
}
process.exit(report.print() > 0 ? 1 : 0);
