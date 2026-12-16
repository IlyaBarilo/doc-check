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
    bytes: async name => parts.get(name) instanceof Uint8Array ? parts.get(name) : new TextEncoder().encode(parts.get(name))
  };
}

async function parse(c, body, options) { return c.parseDocx(zipParts(body, options)); }
function check(c, name, parsed) { const issues = []; c[name](parsed, issue => issues.push(issue)); return issues; }
function deferred() { let resolve, reject; const promise = new Promise((a, b) => { resolve = a; reject = b; }); return { promise, resolve, reject }; }
function json(value) { return JSON.parse(JSON.stringify(value)); }

test('inline JavaScript compiles', () => { new vm.Script(source); });

const testFile = { name: 'example.docx', size: 2000 };
const byRule = (report, rule) => report.issues.find(issue => issue.rule === rule);

test('profile thresholds and missing bibliography are reflected in the complete report', async () => {
  const c = runtime();
  for (const [profile, count, severity] of [
    ['vkr', 5, 'critical'], ['vkr', 14, 'critical'], ['vkr', 15, 'ok'],
    ['mdp', 14, 'critical'], ['mdp', 15, 'ok'], ['rmp', 4, 'info'], ['rmp', 5, 'ok']
  ]) {
    const parsed = await parse(c, p('Текст [1]') + sources(count));
    const report = c.analyzeDocument(parsed, testFile, profile);
    const finding = byRule(report, 'SOURCES_COUNT');
    assert.equal(finding.severity, severity);
    assert.ok(finding.requirement.includes(report.documentType.label));
    assert.equal(report.facts.sources, count);
    assert.equal(report.documentType.source, 'manual');
    assert.ok(c.stripLargeFields(report).documentType.version);
  }
  const parsed = await parse(c, p('Курсовая работа') + p('1. Этап работы'));
  const generic = c.analyzeDocument(parsed, testFile);
  assert.equal(generic.documentType.key, 'course');
  assert.equal(generic.facts.sources, 0);
  assert.equal(byRule(generic, 'SOURCES_SECTION_MISSING').severity, 'critical');
  assert.equal(byRule(generic, 'SOURCES_COUNT'), undefined);
  for (const profile of ['lab', 'unknown']) {
    assert.equal(byRule(c.analyzeDocument(parsed, testFile, profile), 'SOURCES_SECTION_MISSING'), undefined);
  }
});

test('automatic and manual profiles select the applicable chapter and task rules', async () => {
  const c = runtime();
  for (const [title, key] of [['Выпускная квалификационная работа','vkr'],
    ['Междисциплинарная курсовая работа','mdp'], ['Курсовая работа по разработке игры','rmp'],
    ['Лабораторная работа','lab'], ['Эксперимент','unknown']]) {
    const parsed = await parse(c, p(title) + p('Кострома 2026') + heading('СОДЕРЖАНИЕ') +
      heading('ВВЕДЕНИЕ') + heading('1 Анализ') + heading('2 Разработка') + heading('ЗАКЛЮЧЕНИЕ') + sources(15));
    const report = c.analyzeDocument(parsed, testFile);
    assert.equal(report.documentType.key, key);
    if (key === 'rmp') assert.match(byRule(report, 'REQUIRED_SECTIONS').message, /раздел 3/);
    if (key === 'mdp') assert.equal(byRule(report, 'TASKS_MISSING').severity, 'critical');
    assert.equal(c.analyzeDocument(parsed, testFile, 'course').documentType.key, 'course');
    assert.equal(c.analyzeDocument(parsed, testFile, 'auto').documentType.key, key);
  }
});

test('bibliography aliases, contents page and appendices share one counting boundary', async () => {
  const c = runtime();
  for (const name of ['Список используемых источников', 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ',
    'Список источников', 'Библиографический список', 'Список литературы']) {
    const parsed = await parse(c, heading('СОДЕРЖАНИЕ') + p(name) + heading('ВВЕДЕНИЕ') +
      heading('1 Анализ') + heading('2 Разработка') + p('Текст [1]') + heading('ЗАКЛЮЧЕНИЕ') +
      heading(name) + p('1. Книга') + p('[2] Журнал') + heading('ПРИЛОЖЕНИЕ А') +
      p('1. Шаг проверки') + p('Дополнение [2]'));
    const report = c.analyzeDocument(parsed, testFile, 'vkr');
    assert.equal(report.facts.sources, 2);
    assert.equal(byRule(report, 'SOURCES_SECTION_MISSING'), undefined);
    assert.equal(byRule(report, 'REQUIRED_SECTIONS').severity, 'ok');
    assert.equal(byRule(report, 'SOURCES_NUMBERED_FINAL_LIST').severity, 'ok');
    assert.equal(byRule(report, 'CITATIONS_PRESENT').severity, 'ok');
    assert.equal(byRule(report, 'SOURCES_UNCITED'), undefined);
  }
});

test('both directions of citation matching have correct paragraph anchors', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Текст [1, 4]') + sources(3));
  const report = c.analyzeDocument(parsed, testFile, 'vkr');
  const absent = byRule(report, 'CITATIONS_SEQUENCE'), unused = byRule(report, 'SOURCES_UNCITED');
  assert.match(absent.message, /источников: 4/);
  assert.equal(absent.examples[0].paragraphIndex, 1);
  assert.match(unused.message, /2, 3/);
  assert.deepEqual(json(unused.examples.map(e => e.paragraphIndex)), [4, 5]);
  assert.equal(byRule(report, 'CITATIONS_PRESENT'), undefined);
});

test('duplicate bibliography labels and first mentions out of order are reported separately', async () => {
  const c = runtime();
  const parsed = await parse(c, p('Текст [2], далее [1].') + sources(2) + p('2. Другая запись'));
  const vkr = c.analyzeDocument(parsed, testFile, 'vkr');
  assert.match(byRule(vkr, 'SOURCES_DUPLICATE_NUMBERS').message, /2/);
  assert.match(byRule(vkr, 'CITATIONS_FIRST_MENTION_ORDER').message, /2, 1/);
  assert.equal(byRule(vkr, 'CITATIONS_PRESENT'), undefined);
  assert.equal(byRule(c.analyzeDocument(parsed, testFile, 'rmp'), 'CITATIONS_FIRST_MENTION_ORDER'), undefined);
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
  assert.deepEqual(json(c.parseCitationNumbers('[1, с. 14; 3, с. 21–24]').numbers), [1, 3]);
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
  Object.assign(c.stateForTest, { file: { name: 'A.docx', size: 100 }, parsed: { zip: 'A', media: { images: ['A'], playback: new Map(), markers: new Map() } }, report: {} });
  c.setOptimizationButtonsDisabled = () => {}; c.showOptimizationStatus = () => {};
  c.downloadBlob = () => assert.fail('stale file downloaded');
  c.optimizeDocxImages = async zip => { assert.equal(zip, 'A'); return pending.promise; };
  c.buildPlaceholderDocxBlob = async zip => { assert.equal(zip, 'A'); return pending.promise; };
  c.buildOptimizedDocxBlob = () => assert.fail('mixed document exported');
  const operation = mode === 'optimized' ? c.exportOptimizedDocx() : c.exportPlaceholderDocx();
  Object.assign(c.stateForTest, { file: { name: 'B.docx', size: 100 }, parsed: { zip: 'B', media: { images: ['B'], playback: new Map(), markers: new Map() } }, loadToken: 1 });
  pending.resolve({ replacements: new Map([['A', {}]]), blob: { size: 1 } });
  await operation;
});

test('footer status uses the field paragraph and the active title footer', async () => {
  const c = runtime();
  const rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rF" Type="' + R + '/footer" Target="footer1.xml"/></Relationships>';
  const center = '<w:pPr><w:jc w:val="center"/></w:pPr>';
  const field = '<w:fldSimple w:instr=" PAGE "/>';
  const complex = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PA</w:instrText></w:r><w:r><w:instrText>GE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
  async function reportFor(footerBody, section) {
    return c.analyzeDocument(await parse(c, p('Текст'), { section: '<w:sectPr>' + section + '</w:sectPr>',
      parts: [['word/_rels/document.xml.rels',rels], ['word/footer1.xml','<w:ftr xmlns:w="' + W + '">' + footerBody + '</w:ftr>']] }), testFile);
  }
  const ordinary = '<w:footerReference w:type="default" r:id="rF"/>';
  const title = '<w:footerReference w:type="first" r:id="rF"/>';
  const literal = await reportFor(p('Группа 21'), ordinary);
  const review = byRule(literal,'PAGE_NUMBERING_LITERAL');
  assert.equal(review.severity,'manual');
  assert.equal(review.fragment,'Группа 21');
  assert.ok(literal.counts.manual > 0);
  for (const code of [field, complex]) {
    assert.equal(byRule(await reportFor('<w:p>' + center + code + '</w:p>',ordinary),'PAGE_NUMBERING_PRESENT').severity,'ok');
  }
  assert.equal(byRule(await reportFor('<w:p>' + center + '</w:p><w:p>' + field + '</w:p>',ordinary),'PAGE_NUMBERING_PRESENT').severity,'manual');
  assert.equal(byRule(await reportFor('<w:p>' + field + '</w:p>',title),'TITLE_PAGE_NUMBER'),undefined);
  assert.equal(byRule(await reportFor('<w:p>' + field + '</w:p>','<w:titlePg/>' + title),'TITLE_PAGE_NUMBER').severity,'critical');
});

const packageRelationships = (entries) =>
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + entries.map(([id, type, target, external]) =>
    `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`).join('') + '</Relationships>';
const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main';

test('media placeholders remove recordings, keep adjacent content and resolve IDs within each Word part', async () => {
  const c = runtime();
  const manifest = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Override PartName="/word/media/test%20clip.bin" ContentType="video/mp4"/><Default Extension="mp3" ContentType="audio/mpeg"/></Types>';
  const mainRels = packageRelationships([['img','image','media/a.png'], ['r1','media','media/test%20clip.bin'],
    ['secondLink','video','media/test%20clip.bin'], ['web','hyperlink','https://example.test/clip.mp4',true], ['note','package','embeddings/note.bin']]);
  const headerRels = packageRelationships([['r1','audio','media/alarm.mp3']]);
  const main = `<w:p><w:r><w:t>До</w:t><w:drawing xmlns:a="${drawingNs}"><a:videoFile r:link="secondLink"/><a:blip r:embed="img"/></w:drawing><w:t>После</w:t></w:r>
    <w:hyperlink r:id="web"><w:r><w:t>Ссылка</w:t></w:r></w:hyperlink></w:p>
    <w:p><w:r><w:object><w:movie r:id="r1"/></w:object></w:r><w:r><w:drawing xmlns:a="${drawingNs}"><a:blip r:embed="img"/></w:drawing></w:r></w:p>`;
  const header = `<w:hdr xmlns:w="${W}" xmlns:r="${R}"><w:p><w:r><w:drawing xmlns:a="${drawingNs}"><a:audioFile r:link="r1"/></w:drawing></w:r></w:p></w:hdr>`;
  const input = zipParts(main, { parts: [['[Content_Types].xml',manifest], ['word/_rels/document.xml.rels',mainRels],
    ['word/_rels/header1.xml.rels',headerRels], ['word/header1.xml',header], ['word/media/a.png','image'],
    ['word/media/test clip.bin','original video'], ['word/media/alarm.mp3','original audio'], ['word/embeddings/note.bin','keep this']] });
  c.createPlaceholderPngBytes = async () => new Uint8Array([137,80,78,71]);
  const result = await c.buildPlaceholderDocxBlob(input);
  const output = await c.readZip(await result.blob.arrayBuffer());
  assert.deepEqual([result.images, result.audio, result.video], [1,1,2]);
  assert.equal(output.has('word/media/test clip.bin'), false);
  assert.equal(output.has('word/media/alarm.mp3'), false);
  assert.equal(output.has('word/media/a.png'), false);
  assert.equal(await output.text('word/embeddings/note.bin'),'keep this');
  assert.equal(await input.text('word/media/test clip.bin'),'original video');
  assert.doesNotMatch(await output.text('[Content_Types].xml'), /test%20clip/);
  const rels = await output.text('word/_rels/document.xml.rels');
  assert.doesNotMatch(rels,/secondLink|Id="r1"|test%20clip/);
  assert.match(rels,/https:\/\/example.test\/clip.mp4/);
  assert.match(rels,/media\/docx_placeholder.png/);
  assert.ok(output.has('word/media/docx_placeholder.png'));
  const parsed = await c.parseDocx(output);
  assert.match(parsed.bodyText,/До\[Видео\]После/);
  assert.match(parsed.bodyText,/Ссылка/);
  assert.match(await output.text('word/header1.xml'),/\[Аудио\]/);
  assert.doesNotMatch(await output.text('word/_rels/header1.xml.rels'),/Id="r1"/);
});

test('audio-only report enables placeholder export and keeps image compression disabled', async () => {
  const c = runtime();
  const input = zipParts(`<w:p><w:r><w:drawing xmlns:a="${drawingNs}"><a:audioFile r:link="media"/></w:drawing></w:r></w:p>`,
    {parts:[['word/_rels/document.xml.rels', packageRelationships([['media','audio','media/blob.bin']])],['word/media/blob.bin','sound']]});
  const parsed = await c.parseDocx(input);
  Object.assign(c.stateForTest, {parsed, file:{name:'sound.docx',size:5000}, report:{}});
  const button = id => c.document.getElementById(id);
  const checkButtons = () => {
    assert.equal(button('exportPlaceholderDocxBtn').disabled, false);
    assert.equal(button('exportOptimizedDocxBtn').disabled, true);
    assert.equal(button('exportStrongOptimizedDocxBtn').disabled, true);
  };
  c.setOptimizationButtonsDisabled(false);
  checkButtons();
  let download;
  c.downloadBlob = (name, blob) => { download = blob; };
  await c.exportPlaceholderDocx();
  const out = await c.readZip(await download.arrayBuffer());
  assert.match(await out.text('word/document.xml'), /\[Аудио\]/);
  assert.equal(out.list().some(name => name.startsWith('word/media/')), false);
  checkButtons();
});

test('online Word video is labelled without needing an image or embedded file', async () => {
  const c = runtime();
  const input = zipParts('<w:p><w:r><w:drawing><wp15:webVideoPr xmlns:wp15="http://schemas.microsoft.com/office/word/2012/wordprocessingDrawing" embeddedHtml="player"/></w:drawing></w:r></w:p>');
  const parsed = await c.parseDocx(input);
  assert.equal(c.hasPlaceholderMedia(parsed.media), true);
  const result = await c.buildPlaceholderDocxBlob(input, parsed.media);
  const output = await c.readZip(await result.blob.arrayBuffer());
  assert.equal(result.video, 1);
  assert.doesNotMatch(await output.text('word/document.xml'), /webVideoPr|embeddedHtml/);
  assert.match(await output.text('word/document.xml'), /\[Видео\]/);
});

// Make a Word Package compound file with a root Ole10Native stream in the FAT or mini FAT.
function olePackage(filename, mini) {
  const block = 512, size = mini ? 192 : 4096;
  const buffer = Buffer.alloc((mini ? 5 : 11) * block);
  const end = 0xfffffffe, free = 0xffffffff;
  Buffer.from('d0cf11e0a1b11ae1','hex').copy(buffer);
  buffer.writeUInt16LE(0x3e,24); buffer.writeUInt16LE(3,26);
  buffer.writeUInt16LE(0xfffe,28); buffer.writeUInt16LE(9,30); buffer.writeUInt16LE(6,32);
  buffer.writeUInt32LE(1,44); buffer.writeUInt32LE(1,48); buffer.writeUInt32LE(4096,56);
  buffer.writeUInt32LE(mini ? 2 : end,60); buffer.writeUInt32LE(mini ? 1 : 0,64);
  buffer.writeUInt32LE(end,68); buffer.fill(0xff,76,512); buffer.writeUInt32LE(0,76);
  const fat = buffer.subarray(block,2*block);
  fat.fill(0xff); fat.writeUInt32LE(0xfffffffd,0); fat.writeUInt32LE(end,4);
  function directoryEntry(slot, name, type, child, start, length) {
    const at = 2*block + slot*128;
    const label = Buffer.from(name+'\0','utf16le');
    label.copy(buffer,at); buffer.writeUInt16LE(label.length,at+64); buffer[at+66]=type; buffer[at+67]=1;
    buffer.writeUInt32LE(free,at+68); buffer.writeUInt32LE(free,at+72); buffer.writeUInt32LE(child,at+76);
    buffer.writeUInt32LE(start,at+116); buffer.writeUInt32LE(length,at+120);
  }
  directoryEntry(0,'Root Entry',5,1,mini ? 3 : end,mini ? size : 0);
  directoryEntry(1,'\x01Ole10Native',2,free,mini ? 0 : 2,size);
  if (mini) {
    fat.writeUInt32LE(end,8); fat.writeUInt32LE(end,12);
    buffer.fill(0xff,3*block,4*block);
    for (let i=0;i<3;i++) buffer.writeUInt32LE(i===2 ? end : i+1,3*block+i*4);
  } else {
    for (let i=2;i<10;i++) fat.writeUInt32LE(i===9 ? end : i+1,i*4);
  }
  const start = (mini ? 4 : 3)*block;
  buffer.writeUInt32LE(size-4,start); buffer.writeUInt16LE(2,start+4);
  buffer.write(filename+'\0',start+6,'latin1');
  return buffer;
}

test('Word OLE objects use the media ProgID or the packaged filename, and other attachments survive', async () => {
  const c = runtime();
  const names = ['small','large','pdf','avi','wave'];
  const progIds = ['Package','Package','Package','AVIFile','SoundRec'];
  const objects = names.map((id,i)=> `<w:r><w:object><o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" ProgID="${progIds[i]}" r:id="${id}"/></w:object></w:r>`).join('');
  const recordings = [olePackage('interview.mp3',true),olePackage('movie.mp4',false),olePackage('keep.pdf',true),'video','sound'];
  const parts = names.map((id,i)=>['word/embeddings/'+id+'.bin',recordings[i]]);
  parts.push(['word/_rels/document.xml.rels',packageRelationships(names.map(id=>[id,'oleObject','embeddings/'+id+'.bin']))]);
  const input = zipParts('<w:p>'+objects+'</w:p>',{parts});
  const result = await c.buildPlaceholderDocxBlob(input);
  const out = await c.readZip(await result.blob.arrayBuffer());
  assert.deepEqual([result.audio,result.video],[2,2]);
  assert.deepEqual(Array.from(out.list()).filter(n=>n.startsWith('word/embeddings/')),['word/embeddings/pdf.bin']);
  assert.deepEqual(Buffer.from(await out.bytes('word/embeddings/pdf.bin')),recordings[2]);
  assert.match(await out.text('word/document.xml'), /r:id="pdf"/);
  assert.match((await c.parseDocx(out)).bodyText,/\[Аудио\]\[Видео\]\[Видео\]\[Аудио\]/);
});

test('image preview reads bytes on demand once and releases a stale result', async () => {
  const c = runtime();
  const rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="' + R + '/image" Target="media/a.png"/></Relationships>';
  const picture = '<w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="img"/></w:drawing></w:r></w:p>';
  const zip = zipParts(picture, {parts:[['word/_rels/document.xml.rels',rels],['word/media/a.png','image']]});
  const pending = deferred();
  let reads = 0;
  zip.bytes = () => { reads++; return pending.promise; };
  const parsed = await c.parseDocx(zip);
  assert.equal(reads, 0);
  c.stateForTest.parsed = parsed;
  const preview = c.prepareDocumentImages(parsed);
  assert.equal(c.prepareDocumentImages(parsed), preview);
  assert.equal(reads, 1);
  c.stateForTest.parsed = null;
  pending.resolve(new Uint8Array([0]));
  await preview;
  assert.equal(parsed.imageObjectUrls.length, 0);
  assert.equal(parsed.previewError, '');
});

test('Markdown variants are lazy, cached independently and reset when profile changes', async () => {
  const c = runtime(), parsed = await parse(c, p('Текст [1]') + sources(3));
  const state = c.stateForTest;
  state.parsed = parsed;
  state.report = c.analyzeDocument(parsed, testFile, 'vkr');
  const original = c.buildAiMarkdown;
  let calls = 0;
  c.buildAiMarkdown = (...args) => { calls++; return original(...args); };
  assert.equal(state.report.aiMarkdown, null);
  const first = c.getReportMarkdown('document');
  assert.equal(c.getReportMarkdown('document'), first);
  assert.equal(calls, 1);
  assert.equal(state.report.aiFormattingMarkdown, null);
  assert.match(c.getReportMarkdown('formatting'),/Данные оформления/);
  assert.equal(calls, 2);
  state.report = c.analyzeDocument(parsed, testFile, 'rmp');
  assert.match(c.getReportMarkdown('document'), /Курсовая по разработке игры/);
  assert.equal(calls, 3);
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

const picture = '<w:p><w:r><w:drawing/></w:r></w:p>';
const oneCell = text => '<w:tbl><w:tr><w:tc>' + p(text) + '</w:tc></w:tr></w:tbl>';

test('direct and inherited hidden runs are absent from checks, quotes and Markdown', async () => {
  const c = runtime();
  const styles = defaultStyles + '<w:style w:type="character" w:styleId="Secret"><w:rPr><w:vanish/></w:rPr></w:style>';
  const hidden = '<w:r><w:rPr><w:rStyle w:val="Secret"/></w:rPr><w:t>Черновик [1]</w:t></w:r>';
  const parsed = await parse(c, p('Секрет [2]', '', '<w:vanish/>') +
    '<w:p><w:r><w:t>Начало</w:t></w:r>' + hidden + '<w:r><w:t> текста</w:t></w:r></w:p>' +
    p('Открыто', '', '<w:rStyle w:val="Secret"/><w:vanish w:val="0"/>') + sources(2), {styles});
  assert.equal(parsed.paragraphs[1].text, 'Начало текста');
  assert.equal(parsed.paragraphs[1].runs.length, 2);
  assert.equal(parsed.paragraphs[2].text, 'Открыто');
  const report = c.analyzeDocument(parsed,testFile,'course');
  assert.equal(byRule(report,'CITATIONS_MISSING').severity,'critical');
  for (const includeFormattingData of [true,false]) {
    assert.doesNotMatch(c.buildAiMarkdown(parsed,report,{includeFormattingData}), /Секрет|Черновик/);
  }
  assert.doesNotMatch(JSON.stringify(c.stripLargeFields(report)), /Секрет|Черновик/);
});

test('manual contents without page numbers cannot stand in for missing chapters', async () => {
  const c = runtime();
  const parsed = await parse(c, heading('Содержание') + p('Введение') + p('1 Анализ') + p('2 Разработка') +
    p('Заключение') + p('Список источников') + heading('Введение') + p('В работе рассмотрено.'));
  const report = c.analyzeDocument(parsed,testFile,'vkr');
  assert.equal(byRule(report,'REQUIRED_SECTIONS').severity, 'critical');
  assert.equal(byRule(report,'SOURCES_SECTION_MISSING').severity, 'critical');
  assert.ok(parsed.paragraphs.slice(1,6).every(q=>q.isToc));
});

test('no text is not proof of correct formatting; short first person and right alignment are checked', async () => {
  const c = runtime();
  const report = c.analyzeDocument(await parse(c, heading('Введение')),testFile);
  for (const rule of ['FONT_FAMILY','LINE_SPACING','FIRST_LINE_INDENT','TEXT_ALIGNMENT','FIRST_PERSON'])
    assert.equal(byRule(report,rule).severity,'insufficient');
  assert.ok(report.counts.insufficient >= 5);
  const short = c.analyzeDocument(await parse(c,p('Я разработал сайт.','<w:jc w:val="right"/>')),testFile);
  for (const rule of ['FIRST_PERSON','TEXT_ALIGNMENT']) assert.equal(byRule(short,rule).severity,'warning');
});

test('missing figure captions are anchored individually and ranges include interior numbers', async () => {
  const c = runtime();
  const body = p('Иллюстрации на рисунках 1–3 и 4.1–4.3') +
    ['1','2','3','4.1','4.2','4.3'].map(n=>picture+p('Рис. '+n+'. Тест')).join('') + picture;
  const report = c.analyzeDocument(await parse(c,body),testFile);
  assert.equal(byRule(report,'FIGURE_REFERENCE_BEFORE').severity,'ok');
  assert.deepEqual(json(byRule(report,'FIGURE_CAPTIONS').examples.map(e=>e.paragraphIndex)),[14]);
  assert.equal(c.coversNumber({start:'1.1', end:'2.3'},'1.2'),false);
});

test('even footer is checked only when enabled and inherited independently', async () => {
  const c = runtime();
  const section = '<w:sectPr><w:footerReference w:type="default" r:id="rF"/><w:footerReference w:type="even" r:id="rE"/></w:sectPr>';
  for (const enabled of [0,1]) {
    const parts = [
      ['word/settings.xml','<w:settings xmlns:w="'+W+'"><w:evenAndOddHeaders w:val="'+enabled+'"/></w:settings>'],
      ['word/_rels/document.xml.rels',packageRelationships([['rF','footer','footer1.xml'],['rE','footer','footer2.xml']])],
      ['word/footer1.xml','<w:ftr xmlns:w="'+W+'"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:fldSimple w:instr=" PAGE "/></w:p></w:ftr>'],
      ['word/footer2.xml','<w:ftr xmlns:w="'+W+'"><w:p/></w:ftr>']
    ];
    const report=c.analyzeDocument(await parse(c,p('Текст',section)+p('Ещё'),{parts}),testFile);
    const missing = report.issues.filter(i=>i.rule==='PAGE_NUMBERING_MISSING');
    assert.equal(missing.length,enabled*2);
    assert.ok(missing.every(i=>i.message.includes('чётных страниц')));
  }
});

test('gaps use independent prefixes, anchors and bounded intervals, ignoring TOC and cells', async () => {
  const c = runtime();
  const body = heading('Содержание')+p('1.2 Пропуск')+p('Рис. 2. Чужой')+heading('Введение')+
    heading('1.1 Старт')+heading('1.3 Конец')+heading('2.1 Анализ')+
    p('Рис. 1. Первый')+p('Рис. 3. Третий')+p('Таблица 1.1')+oneCell('Таблица 1.2')+p('Таблица 1.4')+
    oneCell('Строка')+p('Таблица 2.1')+oneCell('Пример');
  const report = c.analyzeDocument(await parse(c,body),testFile,'mdp');
  for (const [rule, gap, index] of [['SUBSECTION_NUMBERING_SKIP','1.2',6],['FIGURE_NUMBERING_SKIP','2',9],['TABLE_NUMBERING_SKIP','1.2–1.3',12]]) {
    const issue=byRule(report,rule);
    assert.equal(issue.message,'Не найдены номера: '+gap+'.');
    assert.equal(issue.examples[0].paragraphIndex,index);
  }
  const huge=await parse(c,p('Рис. 10000000. Огромный номер'));
  assert.ok(byRule(c.analyzeDocument(huge,testFile),'FIGURE_NUMBERING_SKIP').message.includes('1–9999999'));
});

test('references must precede the table, do not match substrings, captions or other cells', async () => {
  const c = runtime();
  const body=p('Данные в табл. 1.1–1.3 и 11.')+p('Таблица 1.2')+p('Данные')+oneCell('В таблице 1')+
    p('Таблица 1')+oneCell('В таблице 1')+p('См. таблицу 1.');
  const report=c.analyzeDocument(await parse(c,body),testFile);
  assert.deepEqual(json(byRule(report,'TABLE_REFERENCE_BEFORE').examples.map(e=>e.paragraphIndex)),[5]);
  assert.equal(byRule(report,'TABLE_REFERENCE_UNDETERMINED'),undefined);
  const missing=c.analyzeDocument(await parse(c,oneCell('Тест')),testFile);
  assert.equal(byRule(missing,'TABLE_REFERENCE_UNDETERMINED').severity,'manual');
  assert.equal(byRule(missing,'TABLE_REFERENCE_BEFORE'),undefined);
});

test('automatic and typed TOCs compare titles in both directions and ignore page numbers', async () => {
  const c = runtime();
  const toc = heading('Оглавление')+'<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> TOC </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>Введение</w:t><w:tab/><w:t>2</w:t></w:r></w:p>'+
    p('1. Анализ ........ 3') + p('1.1 Обзор 6') + p('2 Проект 9')+
    '<w:p><w:r><w:t>Заключение</w:t><w:tab/><w:t>14</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>';
  const good = toc+heading('ВВЕДЕНИЕ')+heading('1 Анализ')+heading('1.1 Обзор')+heading('2 Проект')+heading('Заключение');
  const result = async body=>byRule(c.analyzeDocument(await parse(c,body),testFile),'TOC_HEADINGS');
  assert.equal((await result(good)).severity,'ok');
  const bad=await result(good.replace('2 Проект 9','2 Старое название 9'));
  assert.equal(bad.severity,'manual');
  assert.deepEqual(json(bad.examples.map(e=>e.paragraphIndex)),[5,10]);
  assert.match(bad.message,/Только в тексте/);
  const wrongOrder=await result(heading('Содержание')+p('Введение 3')+p('2 Проект 4')+p('1 Анализ 5')+
    heading('Введение')+heading('1 Анализ')+heading('2 Проект'));
  assert.match(wrongOrder.message,/Нарушен порядок/);
});

test('Markdown masks data across run boundaries, titles, tables, formatting quotes and names', async () => {
  const c=runtime();
  const body = '<w:p><w:r><w:t>Иванов </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>Иван Петрович</w:t></w:r></w:p>' +
    p('Проверил: Петров П. И.') + p('С. А. Колесников') + p('Выполнила: Анна Морозова') +
    p('Сведения +7 (901) 123-45-67, 89111112233') + oneCell('Адрес first@example.ru') +
    p('ТЕКСТ АБЗАЦА ИС-21 [ис.3]') + p('Кострома 2026');
  const parsed = await parse(c,body);
  const report = c.analyzeDocument(parsed,{name:'ВКР_Иванов_2026.docx',size:1});
  const mask = c.createPersonalMask(parsed,'ИС-21\n[ис.3]');
  for (const includeFormattingData of [true,false]) {
    const md = c.buildAiMarkdown(parsed,report,{includeFormattingData,mask});
    assert.doesNotMatch(md,/Иванов|Петрович|Петров|Морозова|Колесников|901|891111|example|ИС-21|ис\.3/);
    assert.match(md,/Кострома 2026/);
    assert.match(md,/ТЕКСТ АБЗАЦА/);
    assert.match(md,/document\.docx/);
    assert.match(md,/█/);
    assert.match(c.buildAiMarkdown(parsed,report,{includeFormattingData}),/Иванов Иван Петрович/);
  }
  assert.equal(mask.file('Курсовая_2026.docx'),'Курсовая_2026.docx');
  assert.match(parsed.bodyText,/first@example/);
});

test('report source and manual review survive JSON, examples are shared during navigation', async () => {
  const c=runtime();
  const parsed = await parse(c,heading('Введение') + p('Я сделал сайт.') + p('Выводы в табл. 1.') + p('Таблица 1') + oneCell('Данные'));
  const report = c.analyzeDocument(parsed,testFile,'vkr');
  const issue=byRule(report,'FIRST_PERSON');
  assert.equal(issue.source,'Спецификация · п. 12');
  assert.equal(byRule(report,'TABLE_REFERENCE_BEFORE').source,'КГУ · п. 5.5');
  assert.equal(issue.category,'Язык и типографика');
  assert.equal(c.getIssueExamples(issue),issue.examples);
  issue.review='checked';
  assert.equal(byRule(json(c.stripLargeFields(report)),'FIRST_PERSON').review,'checked');
});

test('caption subtitles and front matter do not mask real alignment or reference errors', async () => {
  const c=runtime();
  const body = p('Введение') + p('Таблица 1 показывает результаты анализа.') + p('Таблица 1') +
    p('Результаты анализа','<w:jc w:val="center"/>') + oneCell('Проверка') +
    p('Абзац справа','<w:jc w:val="right"/>') + p('Рис. 2.0.20. Ошибочная подпись');
  const report = c.analyzeDocument(await parse(c,body),testFile);
  assert.equal(byRule(report,'TABLE_REFERENCE_BEFORE').severity,'ok');
  assert.deepEqual(json(byRule(report,'TEXT_ALIGNMENT').examples.map(e=>e.paragraphIndex)),[6]);
  assert.equal(byRule(report,'FIGURE_NUMBERING_SKIP'),undefined);
});

test('missing introduction, missing subheading in contents and true heading are distinct', async () => {
  const c=runtime();
  const parsed=await parse(c,p('Содержание')+p('Введение')+p('1 Обзор')+p('Заключение')+heading('1 Обзор')+heading('1.1 Цель'));
  const report=c.analyzeDocument(parsed,testFile,'vkr');
  assert.match(byRule(report,'REQUIRED_SECTIONS').message,/Введение/);
  assert.match(byRule(report,'TOC_HEADINGS').message,/1.1 Цель/);
  assert.equal(parsed.paragraphs[1].isToc,true);
  assert.equal(c.isStructuralHeading(parsed.paragraphs[4]),true);
});

test('privacy masks overlapping manual values, repeated surnames and names on a separate line', async () => {
  const c=runtime();
  const parsed=await parse(c,p('Выполнила:')+p('Соколова Анна')+p('Кострома 2026')+heading('Введение')+
    p('Соколова представила работу.')+p('Код mail@example.org'));
  const mask=c.createPersonalMask(parsed,'Код mail@example.org');
  assert.doesNotMatch(mask.text(parsed.bodyText), /Соколова|Анна|Код|example/);
  assert.equal(mask.text('Соколова-Павлова').includes('Соколова'),false);
});

function cliFixture(t) {
  const cwd = fs.mkdtempSync(path.join(require('node:os').tmpdir(), 'doc-check-cli-'));
  t.after(() => {
    for (const name of fs.readdirSync(cwd)) fs.unlinkSync(path.join(cwd, name));
    fs.rmdirSync(cwd);
  });
  const cli = path.join(__dirname, '..', 'cli', 'doc-check.mjs');
  const run = (status, ...args) => {
    const result = require('node:child_process').spawnSync(process.execPath, [cli, ...args], { cwd, encoding: 'utf8' });
    if (result.error) throw result.error;
    assert.equal(result.status, status, result.stderr);
    if (!status) assert.equal(result.stderr, '');
    return result;
  };
  const write = async (name, body) => {
    const blob = await runtime().writeZip(zipParts(body), new Map(), new Map());
    const bytes = await blob.arrayBuffer();
    fs.writeFileSync(path.join(cwd, name), new Uint8Array(bytes));
    return bytes;
  };
  return { cwd, run, write };
}

test('CLI check and the HTML agree on profiles, all counts and rule occurrences, with no side files', async t => {
  const { cwd, run, write } = cliFixture(t);
  const name = 'Работа Иванов.docx';
  const bytes = await write(name, p('Выпускная квалификационная работа') + p('Иванов Иван Петрович') +
    p('Кострома 2026') + heading('ВВЕДЕНИЕ') + p('Я изучил тему [6].') + sources(5));
  const html = runtime();
  const parsed = await html.parseDocx(await html.readZip(bytes));
  for (const profile of ['auto', 'rmp']) {
    const report = html.analyzeDocument(parsed, { name, size: bytes.byteLength }, profile);
    const { stdout } = run(0, 'check', name, ...(profile === 'auto' ? [] : ['--profile', profile]));
    assert.ok(stdout.includes(`${report.documentType.label} (${report.documentType.key})`));
    for (const [severity, count] of Object.entries(report.counts)) {
      assert.ok(stdout.includes(`| ${html.severityLabel(severity)} | ${count} |`));
    }
    assert.deepEqual([...stdout.matchAll(/^- `(\w+)` ·/gm)].map(match => match[1]).sort(),
      json(report.issues.map(issue => issue.rule)).sort());
    assert.match(stdout, /Абзацы — /);
    assert.doesNotMatch(stdout, /Иванов/);
  }
  assert.deepEqual(fs.readdirSync(cwd), [name]);
  assert.deepEqual(fs.readFileSync(path.join(cwd, name)), Buffer.from(bytes));
});

test('portable bundle runs outside the project and matches the source CLI', async t => {
  const { cwd, run, write } = cliFixture(t);
  const { execFileSync } = require('node:child_process');
  const bundle = path.join(cwd, 'doc-check.cjs');
  execFileSync(process.execPath, [path.join(__dirname, '..', 'scripts', 'build-cli.mjs'), bundle], { cwd });
  const name = 'Пример работы.docx';
  await write(name, heading('ВВЕДЕНИЕ') + p('Текст работы [1]') + sources(5));
  const stable = report => report.replace(/^- Время проверки — .*$/m, '');
  for (const args of [['check', name, '--profile', 'vkr'], ['extract', name, '--formatting']]) {
    const bundled = execFileSync(process.execPath, [bundle, ...args], { cwd, encoding: 'utf8' });
    assert.equal(stable(bundled), stable(run(0, ...args).stdout));
  }
});

test('CLI structure includes subsections in chapter ranges, extract retains original object addresses', async t => {
  const { run, write } = cliFixture(t);
  const name = 'Работа.docx';
  const table = body => '<w:tbl><w:tr><w:tc>' + body + '</w:tc></w:tr></w:tbl>';
  const picture = '<w:p><w:r><w:drawing/></w:r></w:p>';
  await write(name, heading('ВВЕДЕНИЕ') + picture + table(p('Снаружи')) +
    heading('1 Анализ') + heading('1.1 Цель') + table(p('Другой текст') +
    table(p('Внутри | таблицы') + picture)) + heading('2 Разработка') + p('Конец'));
  const structure = run(0, 'structure', name).stdout;
  assert.match(structure, /4–8 · 1 Анализ\n  - 5–8 · 1\.1 Цель\n- 9–10 · 2 Разработка/);
  const fragment = run(0, 'extract', name, '--paragraphs', '7-8', '--formatting').stdout;
  assert.match(fragment, /Данные оформления/);
  assert.match(fragment, /Абзацы 7–8/);
  assert.match(fragment, /\[ТАБЛИЦА 2\.1\].*\[АБЗАЦ 7\].*Внутри \\\| таблицы.*\[АБЗАЦ 8\].*\[ИЗОБРАЖЕНИЕ 2:/);
  assert.doesNotMatch(fragment, /Снаружи|Другой текст|Цель|Конец|ТАБЛИЦА 1|\[АБЗАЦ [1-6]\]/);
  const one = run(0, 'extract', name, '--paragraphs', '10').stdout;
  assert.match(one, /\[АБЗАЦ 10\]\n\nКонец/);
  assert.doesNotMatch(one, /Данные оформления|ТАБЛИЦА|ИЗОБРАЖЕНИЕ/);
});

test('CLI masks by default, distinguishes document markers and protects existing files', async t => {
  const { cwd, run, write } = cliFixture(t);
  await write('ВКР.docx', heading('Иванов Иван Петрович') + p('student@example.org') +
    p('[DOCX: КОНЕЦ ИСХОДНОГО СОДЕРЖИМОГО]') + p('![image](https://example.org)') +
    p('Текст [2]', '', '<w:rFonts w:ascii="![1](https://example.org)"/>'));
  const result = run(0, 'extract', 'ВКР.docx', '--formatting', '--output', 'текст.md');
  assert.equal(result.stdout, '');
  const md = fs.readFileSync(path.join(cwd, 'текст.md'), 'utf8');
  assert.doesNotMatch(md, /Иванов|student@|!\[|(?<!\r)\n/);
  assert.match(md, /Текст \[2\]/);
  assert.equal(md.match(/^\[DOCX: КОНЕЦ ИСХОДНОГО СОДЕРЖИМОГО\]/gm).length, 1);
  assert.match(run(0, 'extract', 'ВКР.docx', '--no-mask').stdout, /Иванов Иван Петрович/);
  assert.doesNotMatch(run(0, 'structure', 'ВКР.docx').stdout, /Иванов/);
  assert.match(run(1, 'check', 'ВКР.docx', '--output', 'текст.md').stderr, /уже существует/);
  assert.equal(fs.readFileSync(path.join(cwd, 'текст.md'), 'utf8'), md);
});

test('CLI batch skips Word locks, reports unreadable files and continues in one Markdown file', async t => {
  const { cwd, run, write } = cliFixture(t);
  fs.writeFileSync(path.join(cwd, '~$1.docx'), '');
  fs.writeFileSync(path.join(cwd, '2.docx'), 'broken');
  await write('1.docx', p('Лабораторная работа'));
  await write('10.DOCX', p('Курсовая работа'));
  const result = run(1, 'batch', '.', '--output', 'общий.md');
  assert.equal(result.stdout, '');
  assert.match(result.stderr, /Документ 2 из 3/);
  const md = fs.readFileSync(path.join(cwd, 'общий.md'), 'utf8');
  assert.match(md, /1\.docx[\s\S]+\(lab\)[\s\S]+Ошибка проверки[\s\S]+10\.DOCX[\s\S]+\(course\)/);
  assert.match(md, /Проверено документов — 2 из 3/);
  assert.equal(fs.readdirSync(cwd).length, 5);
});

test('CLI rejects invalid ranges, misspelled profiles and incompatible options before saving', async t => {
  const { cwd, run, write } = cliFixture(t);
  assert.equal(run(1, 'batch', '.').stdout, '');
  await write('test.docx', p('test'));
  for (const args of [
    ['extract', 'test.docx', '--paragraphs', '3-1'], ['extract', 'test.docx', '--paragraphs', '0'],
    ['check', 'test.docx', '--profile', 'vkrr'], ['structure', 'test.docx', '--formatting'],
    ['check', 'test.docx', '--output', 'test.docx'], ['check', 'test.docx', '--unknown']
  ]) assert.equal(run(2, ...args).stdout, '');
  assert.match(run(1, 'extract', 'test.docx', '--paragraphs', '2', '--output', 'out.md').stderr, /границы/);
  assert.deepEqual(fs.readdirSync(cwd), ['test.docx']);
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
        parsed.imageObjectUrls = await c.attachParagraphImageSources(parsed.paragraphs, zip);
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
