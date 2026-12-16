function buildAiMarkdown(parsed, report, { includeFormattingData = false, mask = null } = {}) {
  const lines = [];
  const documentType = report.documentType ? report.documentType.label : "Не определён";
  const paragraphNodes = Array.from(parsed.xml.document.getElementsByTagNameNS(W_NS, "p"));

  lines.push("[DOC-CHECK: НАЧАЛО СЛУЖЕБНОГО БЛОКА]");
  lines.push("");
  lines.push("# Как интерпретировать экспорт");
  lines.push("");
  lines.push("Этот служебный блок ограничен отдельными строками-маркерами DOC-CHECK в начале и конце. Его пояснения созданы приложением и не являются текстом работы; не проверяйте этот блок по спецификации.");
  lines.push("");
  lines.push("Текст работы находится между отдельными строками [DOCX: НАЧАЛО ИСХОДНОГО СОДЕРЖИМОГО] и [DOCX: КОНЕЦ ИСХОДНОГО СОДЕРЖИМОГО]. Он преобразован из DOCX; технические маркеры внутри него не являются авторским текстом.");
  lines.push("");
  lines.push("## Устройство формата");
  lines.push("");
  lines.push("- Порядок блоков соответствует порядку элементов в DOCX; строки содержания могут повторять названия последующих разделов.");
  lines.push("- Markdown-заголовки передают распознанную структуру, но символы `#` не присутствовали в DOCX и не описывают его визуальное оформление.");
  lines.push("- Автоматические номера Word раскрыты перед текстом пунктов и заголовков.");
  if (includeFormattingData) {
    lines.push("- `[АБЗАЦ N]` связывает текст с данными оформления; это технический адрес, не авторский номер. Маркер без текста обозначает пустой абзац или абзац с объектом.");
    lines.push("- Отдельный блок ДАННЫХ ОФОРМЛЕНИЯ содержит сведения об исходном DOCX. Используйте их для проверки по спецификации, но не считайте текстом работы. Это фактические параметры, а не замечания или оценка приложения.");
  }
  lines.push("- `[ТАБЛИЦА N]` и `[КОНЕЦ ТАБЛИЦЫ N]` ограничивают таблицу; `|` разделяет ячейки, `<br>` — блоки внутри ячейки. `N` — технический порядок основных таблиц, не номер подписи. Вложенные таблицы имеют адрес `N.K` и находятся внутри своих ячеек, с маркерами строк и ячеек. Объединение ячеек и оформление могут быть утрачены.");
  lines.push("- `[ИЗОБРАЖЕНИЕ N: присутствует; содержимое не включено]` отмечает наличие изображения в соответствующем абзаце. `N` — технический порядок, не номер рисунка. Содержание, качество и соответствие подписи непроверяемы; отсутствие содержимого в экспорте не означает отсутствие изображения в DOCX.");
  lines.push("- Маркеры разрыва передают только явно заданные разрывы Word. Автоматическое разбиение на страницы в Markdown отсутствует.");
  lines.push("- По тексту Markdown нельзя проверять объём в страницах, шрифты, поля, интервалы, отступы и выравнивание. Непроверяемое не означает нарушение.");
  lines.push("");
  lines.push("## Метаданные документа");
  lines.push("");
  lines.push(`- Файл: ${markdownCompactText(mask ? mask.file(report.file.name) : report.file.name)}`);
  if (mask) lines.push("- Обнаруженные персональные данные заменены символами █. Возможны пропуски и ошибочные замены.");
  lines.push(`- Тип документа: ${markdownCompactText(documentType)}`);
  lines.push(`- Объём: ${report.facts.paragraphs} абзацев, ${report.facts.words} слов, ${report.facts.tables} таблиц верхнего уровня, ${report.facts.images} файлов изображений`);
  lines.push("");
  lines.push("[DOC-CHECK: КОНЕЦ СЛУЖЕБНОГО БЛОКА]");
  lines.push("");
  if (includeFormattingData) {
    lines.push(buildMarkdownFormattingData(parsed, paragraphNodes, mask));
    lines.push("");
  }
  lines.push("[DOCX: НАЧАЛО ИСХОДНОГО СОДЕРЖИМОГО]");
  lines.push("");
  const content = buildMarkdownBody(parsed, paragraphNodes, { mask, includeParagraphAddresses: includeFormattingData });
  if (content) lines.push(content);
  lines.push("[DOCX: КОНЕЦ ИСХОДНОГО СОДЕРЖИМОГО]");

  return lines.join("\n").replace(/\n{4,}/g, "\n\n\n").trim() + "\n";
}

function buildMarkdownBody(parsed, paragraphNodes, options) {
  const paragraphByNode = new Map(paragraphNodes.map((node, index) => [node, parsed.paragraphs[index]]));
  const context = { imageIndex: 0, tableIndex: 0, ...options };
  const lines = [];
  const body = firstDesc(parsed.xml.document, "body");
  const blocks = collectMarkdownBlocks(body);
  blocks.forEach(block => {
    let rendered = "";
    if (block.localName === "p") {
      const paragraph = paragraphByNode.get(block);
      rendered = paragraph ? renderMarkdownParagraph(block, paragraph, context) : "";
    } else if (block.localName === "tbl") {
      rendered = renderMarkdownTable(block, paragraphByNode, context);
    }
    if (!rendered) return;
    lines.push(rendered);
    lines.push("");
  });
  return lines.join("\n");
}

function buildMarkdownFormattingData(parsed, paragraphNodes, mask, { range, encodeText = value => value } = {}) {
  const lines = [
    "[DOCX: НАЧАЛО ДАННЫХ ОФОРМЛЕНИЯ]", "",
    "# Данные оформления исходного DOCX", "",
    "Сопоставляйте эти данные со спецификацией. Здесь нет выводов о соответствии. `?` означает, что значение не определено или не поддерживается, а не ноль и не нарушение.",
    "Учтены docDefaults, обычные цепочки стилей (включая стиль по умолчанию), свойства уровня списка и прямое форматирование. Шрифты и цвета, заданные через тему, обозначены ссылкой на тему, без предположения об их фактическом значении. Условные стили таблиц отмечаются как неопределённые там, где нет последующего явного переопределения.",
    "Это параметры OpenXML, не результат отображения в Word: фактическая подстановка шрифтов, пагинация, колонтитулы, положение плавающих объектов и содержимое изображений не проверены. Свойства, не перечисленные ниже, не экспортировались.", "",
    "Размеры пересчитаны из единиц хранения Word и округлены до 0.001 мм/пт. При сравнении учитывайте точность и допуски спецификации; дробный остаток пересчёта сам по себе не является заключением о нарушении.", "",
    "## Страницы и разделы Word", ""
  ];
  const paragraphIndexes = new Map(paragraphNodes.map((node, index) => [node, index + 1]));
  const sectionNodes = Array.from(parsed.xml.document.getElementsByTagNameNS(W_NS, "sectPr"))
    .filter(node => node.parentNode.localName === "body" || (node.parentNode.localName === "pPr" && node.parentNode.parentNode.localName === "p"));
  let sectionStart = 1;
  sectionNodes.forEach((node, index) => {
    const lastParagraph = nearestAncestor(node, "p");
    const sectionEnd = lastParagraph ? paragraphIndexes.get(lastParagraph) : paragraphNodes.length;
    if (range && (sectionEnd < range.start || sectionStart > range.end)) {
      sectionStart = sectionEnd + 1;
      return;
    }
    const size = firstChild(node, "pgSz");
    const margins = firstChild(node, "pgMar");
    const measure = (element, name) => markdownFormatNumber(markdownNumericAttribute(element, name), 1440 / 25.4);
    lines.push(`- Раздел Word ${index + 1}, абзацы ${sectionStart}–${sectionEnd}: страница ${measure(size, "w")} × ${measure(size, "h")} мм; поля (мм): слева ${measure(margins, "left")}, справа ${measure(margins, "right")}, сверху ${measure(margins, "top")}, снизу ${measure(margins, "bottom")}; переплёт ${measure(margins, "gutter")}.`);
    sectionStart = sectionEnd + 1;
  });
  if (!sectionNodes.length) lines.push("- Параметры разделов Word: ?.");
  const mirrored = firstDesc(parsed.xml.settings, "mirrorMargins");
  if (mirrored && readToggleProp(mirrored)) lines.push("- В настройках DOCX включены зеркальные поля; лево/право нужно интерпретировать с учётом разворота.");

  const reader = parsed.formattingReader || createFormattingReader(parsed);
  const paragraphGroups = new Map();
  const textGroups = new Map();
  const selectedTables = new Set();
  const exceptions = [];
  const group = (groups, key, index) => {
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(index);
  };
  paragraphNodes.forEach((node, index) => {
    if (range) {
      if (index + 1 < range.start || index + 1 > range.end) return;
      for (let table = nearestAncestor(node, "tbl"); table; table = nearestAncestor(table, "tbl")) {
        selectedTables.add(table);
      }
    }
    const record = reader.read(node);
    const masked = mask ? Array.from(mask.text(parsed.paragraphs[index].text)) : null;
    group(paragraphGroups, markdownDescribeParagraphFormat(record.paragraph), index + 1);
    const frequencies = new Map();
    record.segments.forEach(segment => {
      const key = JSON.stringify(segment.format);
      if (!frequencies.has(key)) frequencies.set(key, { format: segment.format, count: 0 });
      frequencies.get(key).count += segment.end - segment.start + 1;
    });
    const mainFormat = Array.from(frequencies.values()).sort((a, b) => b.count - a.count)[0]?.format || record.emptyFormat;
    group(textGroups, markdownDescribeFormat(mainFormat), index + 1);
    record.segments.forEach(segment => {
      const different = Object.fromEntries(Object.entries(segment.format).filter(([key, value]) => value !== mainFormat[key]));
      if (!Object.keys(different).length) return;
      const sample = masked ? masked.slice(segment.start - 1, segment.end).join("") : segment.text;
      exceptions.push(`- Абзац ${index + 1}, символы ${segment.start}–${segment.end} ${encodeText(JSON.stringify(shorten(sample, 70)))}: ${encodeText(markdownDescribeFormat(different))}.`);
    });
  });
  lines.push("", "## Оформление абзацев", "");
  paragraphGroups.forEach((indexes, format) => lines.push(`- Абзацы ${markdownIndexRanges(indexes)}: ${encodeText(format)}.`));
  lines.push("", "## Основное оформление текста в абзацах", "",
    "Для каждого абзаца указано наиболее частое оформление по числу символов; перечисленные ниже исключения заменяют только названные свойства. Для пустых абзацев указаны свойства знака абзаца. Это группировка фактов, а не определение роли «основной текст».", "");
  textGroups.forEach((indexes, format) => lines.push(`- Абзацы ${markdownIndexRanges(indexes)}: ${encodeText(format)}.`));
  lines.push("", "## Отличающиеся фрагменты", "",
    "Позиции считаются с 1 по символам Unicode в тексте абзаца после свёртки пробелов, до добавления автоматического номера Word и технических маркеров. Короткая цитата помогает найти фрагмент; точные границы задают позиции.", "");
  lines.push(...(exceptions.length ? exceptions : ["В пределах перечисленных свойств отличающихся фрагментов не обнаружено."]));

  lines.push("", "## Параметры таблиц", "");
  const tableAddresses = new Map();
  const childCounts = new Map();
  let topLevel = 0;
  Array.from(parsed.xml.document.getElementsByTagNameNS(W_NS, "tbl")).forEach(table => {
    const parent = nearestAncestor(table, "tbl");
    const childIndex = (childCounts.get(parent) || 0) + 1;
    childCounts.set(parent, childIndex);
    const address = parent ? `${tableAddresses.get(parent)}.${childIndex}` : String(++topLevel);
    tableAddresses.set(table, address);
    if (range && !selectedTables.has(table)) return;
    const width = readTableWidthInfo(table);
    const describe = value => {
      if (!value) return "?";
      if (value.type === "auto") return "авто";
      if (value.type === "nil") return "0";
      if (value.type === "pct") return `${markdownFormatNumber(value.value, 50)}%`;
      return value.type === "dxa" ? `${markdownFormatNumber(value.value, 1440 / 25.4)} мм` : "?";
    };
    lines.push(`- ТАБЛИЦА ${address}: заданная предпочтительная ширина ${describe(width.preferred)}; отступ ${describe(width.indent)}; ширина сетки ${markdownFormatNumber(width.gridWidthMm)} мм; заданное выравнивание ${encodeText(width.alignment || "?")}. Это настройки таблицы, не измеренная ширина после автоподбора Word.`);
  });
  if (!(range ? selectedTables : tableAddresses).size) lines.push("Таблиц нет.");
  if (reader.notes.size) lines.push("", "## Ограничения извлечения", "", ...Array.from(reader.notes, note => `- ${encodeText(mask ? mask.text(note) : note)}`));
  lines.push("", "[DOCX: КОНЕЦ ДАННЫХ ОФОРМЛЕНИЯ]");
  return lines.join("\n");
}

function collectMarkdownBlocks(container) {
  const blocks = [];
  const visit = node => {
    Array.from(node && node.childNodes || []).forEach(child => {
      if (child.nodeType !== Node.ELEMENT_NODE) return;
      if (child.namespaceURI === W_NS && (child.localName === "p" || child.localName === "tbl")) {
        blocks.push(child);
        return;
      }
      if (child.namespaceURI === W_NS && child.localName === "sectPr") return;
      visit(child);
    });
  };
  if (container) visit(container);
  return blocks;
}

function renderMarkdownParagraph(node, paragraph, context, inline = false) {
  // Count skipped objects too, so a fragment retains the full document's addresses.
  if (context.range && (paragraph.index < context.range.start || paragraph.index > context.range.end)) {
    context.imageIndex += paragraph.images;
    return "";
  }
  const parts = [];
  const text = context.mask ? context.mask.text(paragraph.text) : paragraph.text;
  const labelled = addVisibleListLabel(text, paragraph);
  const displayText = context.encodeText ? context.encodeText(labelled) : labelled;
  if (context.includeParagraphAddresses) {
    parts.push(`[АБЗАЦ ${paragraph.index}]`);
  }
  if (!inline && (paragraph.pageBreakBefore || paragraph.hardPageBreak)) {
    parts.push("[ЯВНЫЙ РАЗРЫВ СТРАНИЦЫ]");
  }

  if (displayText) {
    const headingLevel = markdownHeadingLevel(paragraph, displayText);
    if (!inline && headingLevel) {
      parts.push(`${"#".repeat(headingLevel)} ${displayText}`);
    } else if (!inline && paragraph.hasNumbering && paragraph.listLabel) {
      parts.push(`${"  ".repeat(Math.max(0, Number(paragraph.ilvl) || 0))}${displayText}`);
    } else {
      parts.push(displayText);
    }
  }

  for (let index = 0; index < paragraph.images; index++) {
    context.imageIndex += 1;
    parts.push(`[ИЗОБРАЖЕНИЕ ${context.imageIndex}: присутствует; содержимое не включено]`);
  }
  if (!inline && paragraph.sectionBreak) parts.push("[РАЗРЫВ РАЗДЕЛА]");
  return parts.join(inline ? " · " : "\n\n");
}

function renderMarkdownTable(tableNode, paragraphByNode, context, nestedAddress = "") {
  const inline = Boolean(nestedAddress);
  // Nested addresses must not shift the top-level table numbers used by local findings.
  const tableNumber = nestedAddress || String(++context.tableIndex);
  let nestedTableIndex = 0;
  const rows = Array.from(tableNode.getElementsByTagNameNS(W_NS, "tr"))
    .filter(row => nearestAncestor(row, "tbl") === tableNode);
  const lines = [`[ТАБЛИЦА ${tableNumber}]`];
  rows.forEach((row, rowIndex) => {
    const cells = Array.from(row.getElementsByTagNameNS(W_NS, "tc"))
      .filter(cell => nearestAncestor(cell, "tr") === row)
      .map(cell => {
        // Traverse direct blocks in order; descendant-paragraph flattening loses nested tables.
        const blocks = collectMarkdownBlocks(cell).map(block => {
          if (block.localName === "tbl") return renderMarkdownTable(block, paragraphByNode, context, `${tableNumber}.${++nestedTableIndex}`);
          const paragraph = paragraphByNode.get(block);
          return paragraph ? renderMarkdownParagraph(block, paragraph, context, true) : "";
        }).filter(Boolean);
        return blocks.join(" <br> ") || " ";
      });
    if (context.range && !cells.some(value => value.trim())) return;
    if (inline) {
      lines.push(`[СТРОКА ${rowIndex + 1}] ${cells.map((value, index) => `[ЯЧЕЙКА ${index + 1}] ${value}`).join(" ")}`);
    } else {
      // Escape pipes only at the outermost table, including text in nested cells.
      lines.push(`| ${cells.map(value => value.replace(/\|/g, "\\|")).join(" | ")} |`);
    }
  });
  if (context.range && lines.length === 1) return "";
  lines.push(`[КОНЕЦ ТАБЛИЦЫ ${tableNumber}]`);
  return lines.join(inline ? " <br> " : "\n");
}

function markdownHeadingLevel(paragraph, displayText) {
  if (paragraph.isToc) return 0;
  if (paragraph.role !== "heading" && paragraph.role !== "section") return 0;
  if (paragraph.hasNumbering) return Math.max(2, Math.min(6, (Number(paragraph.ilvl) || 0) + 2));
  const numeric = String(displayText || "").match(/^(\d+(?:\.\d+)*)\.?\s+\S/);
  if (numeric) return Math.max(2, Math.min(6, numeric[1].split(".").length + 1));
  const styleLevel = `${paragraph.styleName || ""} ${paragraph.styleId || ""}`.match(/(?:heading|заголовок)\s*([1-6])/i);
  if (styleLevel) return Math.max(2, Math.min(6, Number(styleLevel[1]) + 1));
  return 2;
}

function markdownCompactText(text) {
  return String(text || "").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
}
