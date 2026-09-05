const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const zlib = require('node:zlib');
const { DOMParser, XMLSerializer } = require('@xmldom/xmldom');

const htmlPath = process.env.DOC_CHECK_HTML || path.join(__dirname, '..', 'doc-check.html');
const source = fs.readFileSync(htmlPath, 'utf8').match(/<script>([\s\S]*?)<\/script>/)[1];
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const defaultStyles = `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/><w:spacing w:line="360" w:before="0" w:after="0"/><w:ind w:firstLine="709"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>`;
const margins = '<w:pgMar w:left="1701" w:right="567" w:top="1134" w:bottom="1134"/>';
const portrait = `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>${margins}</w:sectPr>`;
const landscape = `<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>${margins}</w:sectPr>`;
const p = (text, props = '', runProps = '') => `<w:p><w:pPr>${props}</w:pPr><w:r><w:rPr>${runProps}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const heading = text => p(text, '<w:pStyle w:val="Heading1"/>');
const sources = count => heading('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ') + Array.from({ length: count }, (_, i) => p(`${i + 1}. Источник ${i + 1}`)).join('');

function runtime() {
  const elements = new Map();
  const c = vm.createContext({
    console, DOMParser, XMLSerializer, Node: { ELEMENT_NODE: 1 },
    Blob, Response, TextEncoder, TextDecoder, DecompressionStream, CompressionStream, URL,
    setTimeout, clearTimeout,
    window: { DecompressionStream, CompressionStream },
    document: { getElementById(id) {
      if (!elements.has(id)) elements.set(id, { textContent: '', value: '', classList: { add() {}, remove() {} } });
      return elements.get(id);
    } }
  });
  vm.runInContext(source.replace(/^\s*applyAppHeader\(\);/m, '').replace(/^\s*setupUi\(\);/m, ''), c);
  c.stateForTest = vm.runInContext('state', c);
  return c;
}

function zipParts(body, options = {}) {
  const parts = new Map([
    ['word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}${options.section === false ? '' : options.section || portrait}</w:body></w:document>`],
    ['word/styles.xml', `<w:styles xmlns:w="${W}">${options.styles ?? defaultStyles}</w:styles>`]
  ]);
  if (options.numbering) parts.set('word/numbering.xml', `<w:numbering xmlns:w="${W}">${options.numbering}</w:numbering>`);
  for (const [name, content] of options.parts || []) parts.set(name, content);
  return {
    list: () => [...parts.keys()], has: name => parts.has(name),
    text: async name => parts.get(name),
    bytes: async name => new TextEncoder().encode(parts.get(name))
  };
}

async function parse(c, body, options) { return c.parseDocx(zipParts(body, options)); }
function check(c, name, parsed) { const issues = []; c[name](parsed, issue => issues.push(issue)); return issues; }
function deferred() { let resolve, reject; const promise = new Promise((a, b) => { resolve = a; reject = b; }); return { promise, resolve, reject }; }
function json(value) { return JSON.parse(JSON.stringify(value)); }

test('inline JavaScript compiles', () => { new vm.Script(source); });

test('five sources pass; four sources fail for course and VKR', async () => {
  const c = runtime();
  for (const [count, severity] of [[4, 'critical'], [5, 'ok']]) {
    const parsed = await parse(c, p('Основной текст [1]') + sources(count));
    assert.equal(check(c, 'checkReferencesAndSources', parsed).find(i => i.rule === 'SOURCES_COUNT').severity, severity);
  }
  assert.equal(c.ruleAppliesToDocumentType(c.getRuleDocumentTypes('SOURCES_COUNT'), 'course'), true);
  assert.equal(c.ruleAppliesToDocumentType(c.getRuleDocumentTypes('SOURCES_COUNT'), 'vkr'), true);
});

test('paragraph mark size does not override text or Markdown formatting', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Основной текст', '<w:rPr><w:sz w:val="40"/></w:rPr>'));
  assert.equal(parsed.paragraphs[0].runs[0].props.sizePt, 14);
  assert.equal(parsed.paragraphs[0].props.align, 'both');
  const record = parsed.formattingReader.read(parsed.xml.document.getElementsByTagNameNS(W, 'p')[0]);
  assert.equal(record.segments[0].format['размер'], '14 пт');
  assert.equal(record.emptyFormat['размер'], '20 пт');
});

test('style bold toggles and explicit overrides agree with Markdown', async () => {
  const c = runtime();
  const styles = defaultStyles + '<w:style w:type="paragraph" w:styleId="Base"><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/><w:rPr><w:b/></w:rPr></w:style>';
  const parsed = await parse(c, p('Обычное начертание', '<w:pStyle w:val="Child"/>') + p('Прямое выделение', '<w:pStyle w:val="Child"/>', '<w:b/>'), { styles });
  assert.equal(parsed.paragraphs[0].runs[0].props.bold, false);
  assert.equal(parsed.paragraphs[1].runs[0].props.bold, true);
});

test('docDefaults 11pt is checked; unresolved size is not OK', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Текст документа'), { styles: '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>' });
  assert.equal(check(c, 'checkTypography', parsed).find(i => i.rule === 'FONT_SIZE').severity, 'info');
  const unknown = await parse(c, p('Текст документа'), { styles: '' });
  assert.equal(check(c, 'checkTypography', unknown).some(i => i.rule === 'FONT_SIZE' && i.severity === 'ok'), false);
  assert.ok(check(c, 'checkTypography', unknown).some(i => i.rule === 'FONT_SIZE_UNDETERMINED'));
});

test('direct hanging indent replaces inherited first-line indent', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Пункт списка', '<w:ind w:hanging="360"/>'));
  assert.equal(parsed.paragraphs[0].props.firstLineMm, undefined);
  assert.ok(parsed.paragraphs[0].props.hangingMm > 6);
});

test('theme fonts stay unresolved; Cyrillic uses hAnsi font', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Текст кириллицей', '', '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Arial"/>') + p('Текст темы', '', '<w:rFonts w:hAnsiTheme="minorHAnsi"/>'));
  assert.equal(parsed.paragraphs[0].runs[0].props.font, 'Arial');
  assert.equal(parsed.paragraphs[1].runs[0].props.fontUnknown, true);
  assert.equal(check(c, 'checkTypography', parsed).find(i => i.rule === 'FONT_FAMILY').severity, 'critical');
});

test('automatic chapter labels are used in structure and section assignment', async () => {
  const c = runtime();
  const numbering = '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const props = '<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
  const parsed = await parse(c, heading('СОДЕРЖАНИЕ') + heading('ВВЕДЕНИЕ') + p('Анализ', props) + p('Разработка', props) + p('Основной текст') + heading('ЗАКЛЮЧЕНИЕ') + sources(5), { numbering });
  assert.equal(check(c, 'checkStructure', parsed).find(i => i.rule === 'REQUIRED_SECTIONS').severity, 'ok');
  assert.equal(parsed.paragraphs[4].sectionKey, 'chapter-2');
});

test('bibliography and numeric table cells do not become chapters', async () => {
  const c = runtime();
  const table = '<w:tbl><w:tr><w:tc>' + p('3 Значения в ячейке') + '</w:tc></w:tr></w:tbl>';
  const parsed = await parse(c, heading('1 Анализ') + heading('2 Разработка') + table + p('Текст после таблицы') + sources(5));
  assert.equal(parsed.paragraphs[3].sectionKey, 'chapter-2');
  assert.equal(check(c, 'checkNumbering', parsed).some(i => i.rule === 'SECTION_NUMBERING_DUPLICATES'), false);
  assert.equal(parsed.paragraphs.at(-1).role, 'body');
});

test('manual numbered lists are not structural headings', async () => {
  const c = runtime();
  const parsed = await parse(c, p('1. Первый пункт.') + p('2. Второй пункт.'));
  assert.equal(parsed.paragraphs.every(p => p.role === 'body'), true);
});

test('page break does not mark first paragraph of next page as title', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Титульный лист') + p('ВВЕДЕНИЕ', '<w:pageBreakBefore/>') + p('Основной текст'));
  assert.equal(parsed.paragraphs[0].isTitlePage, true);
  assert.equal(parsed.paragraphs[1].isTitlePage, false);
});

test('explicit false and inherited pageBreakBefore are respected', async () => {
  const c = runtime();
  const styles = defaultStyles + '<w:style w:type="paragraph" w:styleId="NewPage"><w:basedOn w:val="Normal"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style>';
  const parsed = await parse(c, p('Первый абзац', '<w:pStyle w:val="NewPage"/><w:pageBreakBefore w:val="0"/>') + p('Второй абзац', '<w:pStyle w:val="NewPage"/>'), { styles });
  assert.equal(parsed.paragraphs[0].pageBreakBefore, false);
  assert.equal(parsed.paragraphs[1].pageBreakBefore, true);
});

test('second section margins and size are checked', async () => {
  const c = runtime();
  const invalid = '<w:sectPr><w:pgSz w:w="5670" w:h="5670"/><w:pgMar w:left="100" w:right="100" w:top="100" w:bottom="100"/></w:sectPr>';
  const parsed = await parse(c, p('Первый раздел', portrait) + p('Второй раздел'), { section: invalid });
  const issues = check(c, 'checkLayout', parsed);
  assert.ok(issues.some(i => i.rule === 'PAGE_MARGINS' && i.severity === 'critical' && i.section === 'Раздел Word 2'));
  assert.ok(issues.some(i => i.rule === 'PAGE_SIZE_A4' && i.severity === 'critical'));
  assert.equal(parsed.paragraphs[1].wordSectionIndex, 1);
});

test('landscape table is measured against its own section', async () => {
  const c = runtime();
  const table = '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="14570"/></w:tblPr><w:tr><w:tc>' + p('Таблица в альбомном разделе') + '</w:tc></w:tr></w:tbl>';
  const parsed = await parse(c, p('Книжный раздел', portrait) + table, { section: landscape });
  assert.equal(parsed.tables[0].wordSectionIndex, 1);
  assert.equal(check(c, 'checkTableWidths', parsed).find(i => i.rule === 'TABLE_WIDTH').severity, 'ok');
});

test('Cyrillic first person is detected without matching word fragments', async () => {
  const c = runtime();
  const yes = await parse(c, p('Мы разработали приложение для анализа данных.'));
  assert.equal(check(c, 'checkAcademicStyle', yes)[0].severity, 'warning');
  const no = await parse(c, p('Система выполняет анализ данных автоматически.'));
  assert.equal(check(c, 'checkAcademicStyle', no)[0].severity, 'ok');
});

test('field instructions are excluded from both local text and Markdown', async () => {
  const c = runtime();
  const parsed = await parse(c, '<w:p><w:r><w:instrText> REF _Ref123 \\h </w:instrText></w:r><w:r><w:t>1</w:t></w:r></w:p>');
  assert.equal(parsed.paragraphs[0].text, '1');
  assert.equal(parsed.paragraphs[0].runs.length, 1);
});

test('every font finding has an explicit navigation anchor', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Первый фрагмент', '', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>') + p('Второй фрагмент', '', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'));
  const report = c.analyzeDocument(parsed, { name: 'anchors.docx', size: 100 });
  assert.deepEqual(json(report.issues.find(i => i.rule === 'FONT_FAMILY').examples.map(e => e.paragraphIndex)), [1, 2]);
});

test('conditional table formatting remains unknown instead of producing false errors', async () => {
  const c = runtime();
  const styles = '<w:style w:type="table" w:styleId="Table"><w:tblStylePr w:type="firstRow"><w:pPr><w:ind w:firstLine="400"/><w:spacing w:before="200"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:tblStylePr></w:style>';
  const table = '<w:tbl><w:tblPr><w:tblStyle w:val="Table"/></w:tblPr><w:tr><w:tc>' + p('Текст таблицы', '<w:jc w:val="center"/>') + '</w:tc></w:tr></w:tbl>';
  const parsed = await parse(c, table, { styles });
  const issues = check(c, 'checkParagraphFormatting', parsed);
  assert.ok(issues.some(i => i.rule === 'PARAGRAPH_SPACING_UNDETERMINED'));
  assert.equal(issues.some(i => ['CENTERED_TEXT_NO_INDENT', 'PARAGRAPH_SPACING_ZERO'].includes(i.rule) && i.severity === 'warning'), false);
});

test('exact 18pt line spacing is not reported as one-and-a-half', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Основной текст абзаца', '<w:spacing w:line="360" w:lineRule="exact"/>'));
  assert.equal(check(c, 'checkParagraphFormatting', parsed).find(i => i.rule === 'LINE_SPACING').severity, 'warning');
});

test('paragraph spacing stored in lines is checked', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Основной текст абзаца', '<w:spacing w:beforeLines="100"/>'));
  assert.equal(check(c, 'checkParagraphFormatting', parsed).find(i => i.rule === 'PARAGRAPH_SPACING_ZERO').severity, 'warning');
});

test('huge numbering values terminate and gaps use compact intervals', () => {
  const c = runtime();
  const result = vm.runInContext('findSkippedNumbers([100000000000000000000])', c, { timeout: 100 });
  assert.deepEqual(json(result), []);
  assert.deepEqual(json(c.findSkippedNumbers([1, 1000000000])), ['2–999999999']);
  assert.deepEqual(json(c.findSkippedNumbers([1, 3])), [2]);
});

test('compound citations and page locators preserve all source numbers', () => {
  const c = runtime();
  assert.deepEqual(json(c.parseCitationNumbers('[1, 3; 5–7] [2, с. 67–69]').numbers), [1, 3, 5, 6, 7, 2]);
  assert.equal(c.parseCitationNumbers('[100000000000000000000]').invalid.length, 1);
  assert.equal(c.parseCitationNumbers('[1–999999]').invalid.length, 1);
});

test('citations are matched against bibliography labels, not list length', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Ссылка на источник [2]') + heading('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ') + p('1. Первый источник') + p('3. Третий источник'));
  assert.ok(check(c, 'checkReferencesAndSources', parsed).some(i => i.rule === 'CITATIONS_SEQUENCE' && i.message.includes('Нет соответствующих источников: 2')));
});

test('older upload cannot replace latest report or show stale error', async () => {
  const c = runtime();
  const old = deferred();
  c.showLoading = () => {}; c.showError = () => assert.fail('stale error shown');
  c.readZip = async value => value; c.parseDocx = async token => ({ token });
  c.analyzeDocument = (parsed, file) => ({ file: { name: file.name }, token: parsed.token });
  c.buildAiMarkdown = () => ''; c.renderReport = () => {};
  const pending = c.handleFile({ name: 'A.docx', arrayBuffer: () => old.promise });
  await c.handleFile({ name: 'B.docx', arrayBuffer: async () => 'B' });
  old.resolve('A'); await pending;
  assert.equal(c.stateForTest.report.file.name, 'B.docx');
  assert.equal(c.stateForTest.parsed.token, 'B');
  const failure = deferred();
  const failing = c.handleFile({ name: 'C.docx', arrayBuffer: () => failure.promise });
  await c.handleFile({ name: 'D.docx', arrayBuffer: async () => 'D' });
  failure.reject(new Error('old failure')); await failing;
  assert.equal(c.stateForTest.report.file.name, 'D.docx');
});

test('stale parsed document releases object URLs', async () => {
  const c = runtime(), old = deferred();
  let released;
  c.showLoading = () => {}; c.readZip = async value => value;
  c.parseDocx = async token => token === 'A' ? old.promise : { token };
  c.analyzeDocument = (parsed, file) => ({ file: { name: file.name } });
  c.buildAiMarkdown = () => ''; c.renderReport = () => {};
  c.releaseParsedResources = parsed => { if (parsed?.token === 'A') released = true; };
  const pending = c.handleFile({ name: 'A.docx', arrayBuffer: async () => 'A' });
  await new Promise(resolve => setImmediate(resolve));
  await c.handleFile({ name: 'B.docx', arrayBuffer: async () => 'B' });
  old.resolve({ token: 'A' }); await pending;
  assert.equal(released, true);
  assert.equal(c.stateForTest.report.file.name, 'B.docx');
});

for (const mode of ['optimized', 'placeholder']) test(`changing document during ${mode} export discards stale output`, async () => {
  const c = runtime(), pending = deferred();
  Object.assign(c.stateForTest, { file: { name: 'A.docx', size: 100 }, parsed: { zip: 'A', media: ['A'] }, report: {} });
  c.setOptimizationButtonsDisabled = () => {}; c.showOptimizationStatus = () => {};
  c.downloadBlob = () => assert.fail('stale file downloaded');
  c.optimizeDocxImages = async zip => { assert.equal(zip, 'A'); return pending.promise; };
  c.buildPlaceholderDocxBlob = async zip => { assert.equal(zip, 'A'); return pending.promise; };
  c.buildOptimizedDocxBlob = () => assert.fail('mixed document exported');
  const operation = mode === 'optimized' ? c.exportOptimizedDocx() : c.exportPlaceholderDocx();
  Object.assign(c.stateForTest, { file: { name: 'B.docx', size: 100 }, parsed: { zip: 'B', media: ['B'] }, loadToken: 1 });
  pending.resolve({ replacements: new Map([['A', {}]]), blob: { size: 1 } });
  await operation;
});

test('ZIP round trip preserves every part and reads a DOCX', async () => {
  const c = runtime();
  const parts = zipParts(p('Тестовый документ') + sources(5));
  const blob = await c.writeZip(parts, new Map(), new Map());
  const zip = await c.readZip(await blob.arrayBuffer());
  for (const name of parts.list()) assert.equal(await zip.text(name), await parts.text(name));
  const parsed = await c.parseDocx(zip);
  const report = c.analyzeDocument(parsed, { name: 'test.docx', size: blob.size });
  assert.ok(c.buildAiMarkdown(parsed, report).includes('Тестовый документ'));
  assert.ok(c.buildAiMarkdown(parsed, report, { includeFormattingData: true }).includes('14 пт'));
});

test('ZIP corruption, truncated directory and inflated sizes are rejected', async () => {
  const c = runtime();
  const blob = await c.writeZip({ list: () => ['a.txt'], bytes: async () => new TextEncoder().encode('abc') }, new Map(), new Map());
  const original = new Uint8Array(await blob.arrayBuffer());
  const corrupted = original.slice(); corrupted[35] ^= 1;
  const zip = await c.readZip(corrupted.buffer);
  await assert.rejects(zip.bytes('a.txt'), /контрольная сумма/);
  await assert.rejects(c.readZip(original.slice(0, -1).buffer), /ZIP/);
  const oversized = original.slice();
  const central = new DataView(oversized.buffer).getUint32(oversized.length - 6, true);
  new DataView(oversized.buffer).setUint32(central + 24, 200 * 1024 * 1024, true);
  await assert.rejects(c.readZip(oversized.buffer), /объём/);
});

test('decompression stops at actual output limit even if ZIP lies about size', async () => {
  const c = runtime();
  const packed = zlib.deflateRawSync(Buffer.alloc(100000, 65));
  await assert.rejects(c.inflateRaw(packed, 1000), /размер/);
});

if (process.env.DOC_CHECK_FIXTURES) {
  const folder = process.env.DOC_CHECK_FIXTURES;
  for (const name of fs.readdirSync(folder).filter(name => /\.docx$/i.test(name))) {
    test(`local DOCX fixture: ${name}`, async () => {
      const c = runtime();
      const buffer = fs.readFileSync(path.join(folder, name));
      const zip = await c.readZip(buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength));
      const parsed = await c.parseDocx(zip);
      try {
        assert.ok(parsed.paragraphs.length);
        assert.ok(parsed.paragraphs.every(p => Number.isInteger(p.wordSectionIndex)));
        const report = c.analyzeDocument(parsed, { name, size: buffer.length });
        assert.ok(report.issues.length);
        assert.ok(c.buildAiMarkdown(parsed, report).includes('[DOCX:'));
        assert.ok(c.buildAiMarkdown(parsed, report, { includeFormattingData: true }).includes('Данные оформления'));
      } finally { c.releaseParsedResources(parsed); }
    });
  }
}
