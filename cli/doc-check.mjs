import { open, readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { parseArgs } from 'node:util';
import { core, readDocument } from './engine.mjs';
import { check, extract, literal, structure } from './markdown.mjs';

const profiles = ['auto', ...Object.keys(core.PROFILES)];
const help = `doc-check · локальная проверка DOCX

  doc-check check     <файл.docx> [--profile тип]
  doc-check batch     <папка>     [--profile тип]
  doc-check structure <файл.docx>
  doc-check extract   <файл.docx> [--paragraphs N-M] [--formatting]

check       Полный отчёт по правилам doc-check.
batch       Один отчёт для всех DOCX в папке без подпапок и файлов ~$.
structure   Заголовки и диапазоны абзацев с учётом подразделов.
extract     Текст с адресами абзацев, таблиц и изображений.

--profile      ${profiles.join(', ')}. По умолчанию auto.
--paragraphs   Один номер или диапазон с 1, обе границы включены.
--formatting   Добавить параметры оформления выбранного текста.
--output       Сохранить результат в новый файл .md вместо вывода в консоль.
--no-mask      Отключить маскирование персональных данных.
--help, -h     Показать справку.

Код 0 — обработано, даже если есть замечания. Код 1 — ошибка обработки.
Код 2 — неверные аргументы. Исходные документы не изменяются.
`;

function options(args) {
  const { positionals, values, tokens } = parseArgs({
    args, allowPositionals: true, tokens: true,
    options: {
      help: { type: 'boolean', short: 'h' }, profile: { type: 'string' },
      output: { type: 'string' }, 'no-mask': { type: 'boolean' },
      paragraphs: { type: 'string' }, formatting: { type: 'boolean' }
    }
  });
  if (values.help || !args.length) return null;
  const [command, input] = positionals;
  if (!['check', 'batch', 'extract', 'structure'].includes(command) || positionals.length !== 2 || !input) {
    throw new Error('Укажите команду и один путь.');
  }
  const seen = new Set();
  for (const token of tokens.filter(item => item.kind === 'option')) {
    if (seen.has(token.name)) throw new Error(`Параметр --${token.name} указан дважды.`);
    seen.add(token.name);
  }
  if (values.profile !== undefined && !['check', 'batch'].includes(command)) {
    throw new Error('--profile применим только к check и batch.');
  }
  const profile = values.profile ?? 'auto';
  if (!profiles.includes(profile)) throw new Error(`Допустимые профили — ${profiles.join(', ')}.`);
  if (command !== 'extract' && (values.formatting || values.paragraphs !== undefined)) {
    throw new Error('--paragraphs и --formatting применимы только к extract.');
  }
  let range;
  if (values.paragraphs !== undefined) {
    const match = /^([1-9]\d*)(?:-([1-9]\d*))?$/.exec(values.paragraphs);
    const start = Number(match?.[1]);
    const end = Number(match?.[2] ?? start);
    if (!match || !Number.isSafeInteger(end) || start > end) {
      throw new Error('Для --paragraphs укажите один номер или диапазон, например 5-12.');
    }
    range = { start, end };
  }
  if (values.output !== undefined && !/\.md$/i.test(values.output)) {
    throw new Error('Для --output укажите имя нового файла с расширением .md.');
  }
  return { command, input, profile, range, formatting: values.formatting, output: values.output, mask: !values['no-mask'] };
}

function diagnostic(error) {
  if (error.code === 'EEXIST') return 'Файл отчёта уже существует. Выберите другое имя.';
  if (error.code === 'ENOENT') return 'Файл или папка не найдены.';
  if (error.code === 'ENOTDIR') return 'Укажите папку с документами.';
  if (error.code === 'EACCES' || error.code === 'EPERM') return 'Нет доступа к файлу или папке.';
  if (error.name === 'ParseError' || error.message.startsWith('Ошибка XML')) return 'Повреждён XML документа.';
  return error.message.replace(/\p{Cc}/gu, ' ');
}

async function* results({ command, input, profile, range, formatting, mask }) {
  if (command !== 'batch') {
    const doc = await readDocument(input, mask);
    if (command === 'check') yield check(doc, profile);
    if (command === 'extract') yield extract(doc, range, formatting);
    if (command === 'structure') yield structure(doc);
    return;
  }
  const files = (await readdir(input, { withFileTypes: true }))
    .filter(entry => entry.isFile() && /\.docx$/i.test(entry.name) && !entry.name.startsWith('~$'))
    .map(entry => entry.name).sort((a, b) => a.localeCompare(b, 'ru', { numeric: true }));
  if (!files.length) throw new Error('В папке нет файлов DOCX для проверки.');
  let failed = 0;
  for (const [index, name] of files.entries()) {
    const label = `Документ ${index + 1} из ${files.length}`;
    let report;
    try {
      report = check(await readDocument(join(input, name), mask), profile);
    } catch (error) {
      failed++;
      const message = `${label}${mask ? '' : ' — ' + literal(name)}. ${literal(diagnostic(error))}`;
      console.error(message);
      report = `# Ошибка проверки\n\n${message}\n`;
    }
    yield `${index ? '\n---\n\n' : ''}**${label}**\n\n${report}`;
  }
  if (failed) process.exitCode = 1;
  yield `\n---\n\nПроверено документов — ${files.length - failed} из ${files.length}. Ошибок обработки — ${failed}.\n`;
}

async function main() {
  let config;
  try {
    config = options(process.argv.slice(2));
  } catch (error) {
    console.error(`${diagnostic(error)}\nСправка — doc-check --help`);
    process.exitCode = 2;
    return;
  }
  if (!config) return process.stdout.write(help);
  let file;
  try {
    for await (const markdown of results(config)) {
      if (config.output) {
        file ??= await open(config.output, 'wx');
        await file.writeFile(markdown.replace(/\r?\n/g, '\r\n'), 'utf8');
      } else {
        await new Promise((resolve, reject) => process.stdout.write(markdown, error => error ? reject(error) : resolve()));
      }
    }
  } finally {
    await file?.close();
  }
}

main().catch(error => {
  console.error('doc-check — ' + diagnostic(error));
  process.exitCode = 1;
});
