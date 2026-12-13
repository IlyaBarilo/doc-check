import { chromium } from 'playwright-core';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createServer } from 'node:http';

const html = readFileSync(process.env.DOC_CHECK_HTML || new URL('../doc-check.html', import.meta.url));
const harness = '<style>body{margin:0}iframe{width:100%;height:100%;border:0}</style><iframe src="/doc-check.html"></iframe>';
const server = createServer((request, response) => {
  response.writeHead(200, { 'Content-Type': 'text/html;charset=utf-8' });
  response.end(request.url === '/doc-check.html' ? html : harness);
});
await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));

async function openExample(name) {
  const app = document.querySelector('iframe').contentWindow;
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const p = s => '<w:p><w:r><w:t>' + s + '</w:t></w:r></w:p>';
  const picture = '<w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="img"/></w:drawing></w:r></w:p>';
  const body = p('Выпускная квалификационная работа') + p('Иванов Иван Петрович') + p('Кострома 2026') +
    p('Введение') + p('Я сделал сайт.') + p('Мы проверили.') + p('Метка X123') + p('Текст').repeat(150) + picture;
  const parts = new Map([
    ['word/document.xml','<w:document xmlns:w="'+w+'" xmlns:r="'+r+'"><w:body>'+body+'<w:sectPr/></w:body></w:document>'],
    ['word/styles.xml','<w:styles xmlns:w="'+w+'"/>'],
    ['word/_rels/document.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="'+r+'/image" Target="media/test.png"/></Relationships>'],
    ['word/media/test.png',await app.createPlaceholderPngBytes()]
  ]);
  const blob = await app.writeZip({list:()=>[...parts.keys()], bytes:async key=>{
    const value = parts.get(key);
    return typeof value === 'string' ? new TextEncoder().encode(value) : value;
  }},new Map(),new Map());
  await app.handleFile(new File([blob],name));
}

let browser;
try {
  const options = process.env.DOC_CHECK_CHROME ? { executablePath: process.env.DOC_CHECK_CHROME } : { channel: 'chrome' };
  browser = await chromium.launch({headless:true, ...options});
  const page = await browser.newPage({ viewport: { width:1280, height:850 } });
  page.setDefaultTimeout(6000);
  const errors = [];
  page.on('pageerror', err => errors.push(err.message));
  await page.goto('http://127.0.0.1:' + server.address().port);
  const app = page.frameLocator('iframe');
  const el = selector => app.locator(selector);
  await page.evaluate(openExample,'Иванов.docx');
  assert.equal(await el('#results').isVisible(), true, (await el('#fileMeta').textContent()) + errors.join());
  assert.ok(await el('.issue-category').count());
  await el('#summaryGrid [data-severity=warning]').click();
  assert.equal(await el('#issueList .issue:not(.warning)').count(),0);
  await el('#issueGroup').selectOption('priority');
  assert.equal(await el('.issue-category').count(),0);
  const item = el('[data-review^="FIRST_PERSON-"]');
  await item.selectOption('fixed');
  await el('#reviewFilter').selectOption('fixed');
  assert.equal(await el('.issue').count(),1);
  await el('.issue [data-requirement]').click();
  assert.match(await el('#requirementTitle').textContent(),/12/);
  await el('#requirementDialog button').click();
  await el('#profileSelect').selectOption('mdp');
  assert.equal(await el('.issue').count(),0);
  await el('#profileSelect').selectOption('vkr');
  assert.equal(await item.inputValue(),'fixed');
  await page.emulateMedia({media:'print'});
  assert.equal(await el('#printTitle').isVisible(),true);
  assert.equal(await el('.issue-actions .print-only').textContent(),'Исправлено');
  assert.equal(await el('.toolbar').first().isVisible(),false);
  await page.emulateMedia({media:'screen'});
  await el('.go-to-issue').click();
  await el('.document-paragraph.active').waitFor();
  assert.match(await el('.document-paragraph.active').innerText(),/Я сделал/);
  const stable = await el('[data-document-paragraph="1"]').elementHandle();
  await el('[data-issue-example-nav="1"]').click();
  assert.match(await el('.document-paragraph.active').innerText(),/Мы проверили/);
  assert.equal(await stable.evaluate(node=>node.isConnected),true);
  assert.equal(await el('.document-image').count(),0);
  await el('[data-preview-paragraph]').scrollIntoViewIfNeeded();
  await el('img.document-image').waitFor();
  await el('img.document-image').evaluate(img=>img.decode());
  await el('[data-tab="markdown"]').click();
  assert.doesNotMatch(await el('#aiMarkdown').inputValue(),/Иванов/);
  await el('#maskPersonal').uncheck();
  assert.match(await el('#aiMarkdown').inputValue(),/Иванов/);
  await el('#privacyOptions summary').click();
  await el('#privateTerms').fill('X123');
  await el('#markdownVariantSelect').selectOption('formatting');
  assert.doesNotMatch(await el('#aiMarkdown').inputValue(),/Иванов|X123/);
  const readDownload = async selector => {
    const [download] = await Promise.all([page.waitForEvent('download'), el(selector).click()]);
    return { name: download.suggestedFilename(), text: readFileSync(await download.path(),'utf8') };
  };
  const md = await readDownload('#exportMarkdownBtn');
  assert.doesNotMatch(md.text+md.name,/Иванов|X123/);
  const json = JSON.parse((await readDownload('#exportReportBtn')).text);
  assert.equal(json.issues.find(i=>i.rule==='FIRST_PERSON').review,'fixed');
  await page.evaluate(openExample,'next.docx');
  assert.equal(await el('#reviewFilter').inputValue(),'');
  assert.equal(await item.inputValue(),'');
  assert.equal(await el('#privateTerms').inputValue(),'');
  await page.setViewportSize({width:375,height:760});
  for (const tab of ['issues','document','structure','markdown','raw']) {
    await el('[data-tab="'+tab+'"]').click();
    assert.equal(await el('body').evaluate(body=>body.scrollWidth<=body.clientWidth),true,tab+' overflows on mobile');
  }
  assert.deepEqual(errors,[]);
  console.log('Browser smoke test passed');
} finally {
  await browser?.close();
  server.close();
}
