function checkImagesAndTables(parsed, add) {
  const imageParagraphs = parsed.paragraphs.filter(p => p.images > 0);
  const chapter2Images = imageParagraphs.filter(p => p.sectionKey === "chapter-2");
  if (!imageParagraphs.length) {
    add({
      severity: "warning",
      rule: "IMAGES_MISSING",
      title: "В документе не найдены изображения",
      message: "Практико-ориентированная работа обычно содержит скриншоты и иллюстрации.",
      recommendation: "Добавить скриншоты интерфейса, схемы или иллюстрации результата.",
      confidence: "medium"
    });
  } else if (!chapter2Images.length) {
    add({
      severity: "warning",
      rule: "CHAPTER_2_SCREENSHOTS",
      title: "Во 2 главе не найдены изображения",
      message: `Всего изображений в документе: ${imageParagraphs.length}, но по заголовкам они не относятся к разделу 2.`,
      recommendation: "Проверить, есть ли во 2 главе скриншоты разработанного продукта с пояснениями.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "CHAPTER_2_SCREENSHOTS",
      title: "Во 2 главе найдены изображения",
      message: `Изображений во 2 главе: ${chapter2Images.length}.`,
      recommendation: "Проверить наличие подписей и пояснений к каждому рисунку.",
      confidence: "medium"
    });
  }

  const figures = [];
  const unsigned = [];
  let pending = null;
  for (const p of parsed.paragraphs) {
    if (p.isTitlePage || p.isToc || p.inTable) continue;
    if (p.images) {
      if (pending) unsigned.push(pending);
      pending = p;
    }
    if (isCaption(p, "figure")) {
      figures.push({ p, number: captionNumber(p), anchor: pending || p });
      pending = null;
    } else if (pending && p !== pending && p.text) {
      unsigned.push(pending);
      pending = null;
    }
  }
  if (pending) unsigned.push(pending);
  if (unsigned.length) {
    add({
      severity: "warning", rule: "FIGURE_CAPTIONS",
      title: "У части изображений не найдена подпись",
      message: `Абзацев с изображениями без следующей за ними подписи: ${unsigned.length}.`,
      examples: paragraphExamples(unsigned, p => p.text || "[изображение]"),
      recommendation: "Проверьте подпись под рисунком. У группы изображений может быть общая подпись.",
      confidence: "medium"
    });
  }
  checkObjectReferences(parsed, figures, "figure", add);

  if (!parsed.tables.length) {
    add({
      severity: "info",
      rule: "TABLES_MISSING",
      title: "Таблицы в документе не найдены",
      message: "Для работы по разработке может потребоваться таблица сравнения технологий или аналогов.",
      recommendation: "Проверить наличие таблиц сравнения в главе 1.",
      confidence: "medium"
    });
  }

  checkTableReferences(parsed, add);
  checkTableWidths(parsed, add);
}

function checkTableReferences(parsed, add) {
  const numbered = [], unknown = [];
  for (const table of parsed.tables) {
    const anchor = parsed.paragraphs[table.paragraphIndex - 1];
    if (!anchor || anchor.isTitlePage || anchor.isToc) continue;
    let caption, preceding, lines = 0;
    for (let i = (table.paragraphIndexes[0] || table.paragraphIndex) - 2; i >= 0; i--) {
      const p = parsed.paragraphs[i];
      if (p.inTable || p.isToc || p.isTitlePage || isStructuralHeading(p) || p.images) break;
      if (!p.text) continue;
      preceding ||= p;
      if (isCaption(p, "table")) { caption = p; break; }
      if (++lines >= 2) break; // allow one separate line for the title
    }
    if (caption && captionNumber(caption)) {
      numbered.push({ p: caption, number: captionNumber(caption), anchor: caption });
    } else if (!/^продолжение\s+таблицы/iu.test(preceding?.text || "")) {
      unknown.push(anchor);
    }
  }
  if (unknown.length) {
    add({ rule: "TABLE_REFERENCE_UNDETERMINED", severity: "manual", title: "Ссылку на таблицу не удалось проверить",
      message: "Таблиц без распознанного номера перед ними: " + unknown.length + ".",
      recommendation: "Сверьте подпись и ссылку перед таблицей. Учитывайте таблицы, использованные для вёрстки.",
      examples: paragraphExamples(unknown), confidence: "low" });
  }
  checkObjectReferences(parsed, numbered, "table", add);
}

function checkTableWidths(parsed, add) {
  if (!parsed.tables.length) return;

  const checkedTables = parsed.tables
    .map(table => {
      const section = Number.isInteger(table.wordSectionIndex) ? parsed.sections[table.wordSectionIndex]
        : parsed.sections.find(s => table.paragraphIndex >= s.startParagraphIndex && table.paragraphIndex <= s.endParagraphIndex)
          || (parsed.sections.length === 1 ? parsed.sections[0] : null);
      return resolveTableWidthForCheck(table, getPageContentWidthMm(section));
    })
    .filter(item => item.widthMm !== null && Number.isFinite(item.expectedWidthMm) && item.expectedWidthMm > 0);
  const unknownTables = parsed.tables.filter(table =>
    !checkedTables.some(item => item.table.index === table.index)
  );
  const rawBadTables = checkedTables.filter(item =>
    !near(item.widthMm, item.expectedWidthMm, TABLE_WIDTH_TOLERANCE_MM) ||
    !near(item.indentMm, 0, TABLE_WIDTH_TOLERANCE_MM)
  );
  const badTables = dedupeTableWidthIssues(rawBadTables);
  const duplicateTableFragments = rawBadTables.length - badTables.length;

  if (badTables.length) {
    add({
      severity: "critical",
      rule: "TABLE_WIDTH",
      title: "Ширина таблицы не равна рабочей ширине страницы",
      message: [
        `Замечаний по ширине таблиц: ${badTables.length}.`,
        duplicateTableFragments ? `Повторяющихся фрагментов строк с той же шириной скрыто: ${duplicateTableFragments}.` : "",
        `Для первого замечания: сейчас ${fmt(badTables[0].widthMm)} мм, должно быть ${fmt(badTables[0].expectedWidthMm)} мм.`
      ].filter(Boolean).join(" "),
      fragment: sampleFragments(badTables, formatTableWidthFragment),
      paragraphIndex: badTables[0].table.paragraphIndex,
      anchorId: badTables[0].table.anchorId,
      section: badTables[0].table.section,
      examples: badTables.slice(0, 12).map(item => ({
        anchorId: item.table.anchorId,
        paragraphIndex: item.table.paragraphIndex,
        section: item.table.section,
        snippet: formatTableWidthFragment(item)
      })),
      recommendation: "В Word открыть свойства таблицы и задать ширину 100% или ширину, равную ширине страницы минус поля; отступ таблицы слева должен быть 0.",
      confidence: "high"
    });
  } else if (unknownTables.length) {
    add({
      severity: "manual",
      rule: "TABLE_WIDTH_UNDETERMINED",
      title: "Ширину части таблиц не удалось определить",
      message: `Не найдены явные данные о ширине у таблиц: ${unknownTables.map(t => t.index).join(", ")}.`,
      fragment: sampleFragments(unknownTables, table => `Таблица ${table.index}: ${shorten(table.preview, 100)}`),
      paragraphIndex: unknownTables[0].paragraphIndex,
      anchorId: unknownTables[0].anchorId,
      section: unknownTables[0].section,
      examples: unknownTables.slice(0, 12).map(table => ({
        anchorId: table.anchorId,
        paragraphIndex: table.paragraphIndex,
        section: table.section,
        snippet: table.anchorText || table.preview || `Таблица ${table.index}`
      })),
      recommendation: "Проверить в Word, что таблицы занимают всю рабочую ширину страницы.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "TABLE_WIDTH",
      title: "Ширина таблиц соответствует рабочей ширине страницы",
      message: `Проверено таблиц: ${checkedTables.length}. Каждая таблица сопоставлена с рабочей шириной своего раздела Word.`,
      recommendation: "Без действий."
    });
  }
}

function dedupeTableWidthIssues(items) {
  const result = [];
  let previous = null;
  items.forEach(item => {
    if (previous && isDuplicateTableWidthFragment(previous, item)) {
      previous = item;
      return;
    }
    result.push(item);
    previous = item;
  });
  return result;
}

function isDuplicateTableWidthFragment(previous, current) {
  return hasSameTableWidthProblem(previous, current)
    && areTableFragmentsAdjacent(previous.table, current.table);
}

function hasSameTableWidthProblem(a, b) {
  return near(a.widthMm, b.widthMm, 0.2)
    && near(a.expectedWidthMm, b.expectedWidthMm, 0.2)
    && near(a.indentMm, b.indentMm, 0.2);
}

function areTableFragmentsAdjacent(previous, current) {
  const previousIndexes = Array.isArray(previous.paragraphIndexes) ? previous.paragraphIndexes : [];
  const currentIndexes = Array.isArray(current.paragraphIndexes) ? current.paragraphIndexes : [];
  const previousEnd = previousIndexes.length ? Math.max(...previousIndexes) : Number(previous.paragraphIndex);
  const currentStart = currentIndexes.length ? Math.min(...currentIndexes) : Number(current.paragraphIndex);
  if (Number.isFinite(previousEnd) && Number.isFinite(currentStart)) {
    return currentStart >= previousEnd && currentStart - previousEnd <= 2;
  }
  return Math.abs(Number(current.index) - Number(previous.index)) === 1;
}

function getPageContentWidthMm(section) {
  if (!section || !section.pageSize || !section.margins) return null;
  const pageSize = section.pageSize;
  const pageWidthMm = pageSize.orient === "landscape"
    ? Math.max(pageSize.widthMm || 0, pageSize.heightMm || 0)
    : pageSize.widthMm;
  return pageWidthMm - section.margins.leftMm - section.margins.rightMm;
}

function resolveTableWidthForCheck(table, expectedWidthMm) {
  const info = table.widthInfo || {};
  const preferredWidthMm = resolveTableMeasureMm(info.preferred, expectedWidthMm);
  const gridWidthMm = Number.isFinite(info.gridWidthMm) ? info.gridWidthMm : null;
  const rowWidthMm = resolveTableRowWidthMm(info.rowWidths, expectedWidthMm);
  const widthMm = Number.isFinite(preferredWidthMm) && preferredWidthMm > 0
    ? preferredWidthMm
    : (Number.isFinite(gridWidthMm) && gridWidthMm > 0 ? gridWidthMm : rowWidthMm);
  const indentMm = resolveTableMeasureMm(info.indent, expectedWidthMm);

  return {
    table,
    widthMm: Number.isFinite(widthMm) ? widthMm : null,
    expectedWidthMm,
    indentMm: Number.isFinite(indentMm) ? indentMm : 0,
    source: Number.isFinite(preferredWidthMm) && preferredWidthMm > 0
      ? formatTableMeasureSource(info.preferred)
      : (Number.isFinite(gridWidthMm) && gridWidthMm > 0 ? "сетка колонок" : "сумма ячеек строки")
  };
}

function resolveTableMeasureMm(measure, expectedWidthMm) {
  if (!measure || measure.value === undefined) return null;
  if (measure.type === "pct") return expectedWidthMm * measure.value / 5000;
  if (measure.type === "dxa") return twipsToMm(measure.value);
  return null;
}

function resolveTableRowWidthMm(rowWidths, expectedWidthMm) {
  const widths = (Array.isArray(rowWidths) ? rowWidths : [])
    .map(measure => resolveTableMeasureMm(measure, expectedWidthMm))
    .filter(width => Number.isFinite(width) && width > 0);
  return widths.length ? Math.max(...widths) : null;
}

function formatTableMeasureSource(measure) {
  if (!measure) return "";
  if (measure.type === "pct") return `${fmt(measure.value / 50)}%`;
  if (measure.type === "dxa") return "точная ширина";
  return measure.type || "";
}

function formatTableWidthFragment(item) {
  const delta = item.widthMm - item.expectedWidthMm;
  const parts = [
    `Таблица ${item.table.index}: сейчас ${fmt(item.widthMm)} мм, должно быть ${fmt(item.expectedWidthMm)} мм`
  ];
  if (!near(item.widthMm, item.expectedWidthMm, TABLE_WIDTH_TOLERANCE_MM)) {
    const direction = delta > 0 ? "шире" : "уже";
    parts.push(`${direction} на ${fmt(Math.abs(delta))} мм`);
  }
  if (!near(item.indentMm, 0, TABLE_WIDTH_TOLERANCE_MM)) {
    parts.push(`отступ слева ${fmt(item.indentMm)} мм`);
  }
  if (item.source) parts.push(`источник: ${item.source}`);
  if (item.table.preview) parts.push(shorten(item.table.preview, 80));
  return parts.join("; ");
}

function checkObjectReferences(parsed, items, kind, add) {
  const numbered = items.filter(item => item.number);
  if (!numbered.length) return;
  const mentions = [];
  for (const p of parsed.paragraphs) {
    if (p.isToc || p.isTitlePage || p.inTable || p.role !== "body") continue;
    for (const range of objectReferences(p.text, kind)) mentions.push({ ...range, index: p.index });
  }
  const missing = numbered.filter(item => !mentions.some(m => m.index < item.anchor.index && coversNumber(m, item.number)));
  const figure = kind === "figure";
  const label = figure ? "рисунков" : "таблиц";
  add({
    rule: figure ? "FIGURE_REFERENCE_BEFORE" : "TABLE_REFERENCE_BEFORE",
    severity: missing.length ? "warning" : "ok",
    title: missing.length ? (figure ? "Перед рисунком нет ссылки на него в тексте" : "Перед таблицей нет ссылки на неё в тексте")
      : (figure ? "Перед подписанными рисунками есть ссылки" : "Перед нумерованными таблицами есть ссылки"),
    message: `Проверено ${label} с номером: ${numbered.length}. Без ссылки выше по тексту: ${missing.length}.`,
    fragment: sampleFragments(missing, item => item.p.text),
    examples: paragraphExamples(missing),
    recommendation: !missing.length ? "Без действий." : figure
      ? "До рисунка укажите его номер, например «на рис. 1.1»." : "До названия таблицы укажите её номер, например «в таблице 1.1».",
    confidence: "medium"
  });
}

function captionNumber(p) {
  return normalizeCaptionText(p.text).match(/^(?:рис\.?|рисунок|таблица)\s*(\d+(?:\.\d+)*)(?=[.\s:–—-]|$)/i)?.[1] || "";
}

function isCaption(p, kind) {
  return !p.inTable && !p.isTitlePage && !p.isToc && p.role === kind + "Caption";
}

function objectReferences(text, kind) {
  const words = kind === "figure"
    ? /(?<![\p{L}\d_])(?:рис\.|рисун(?:ок|ка|ку|ком|ке|ки|ков|кам|ками|ках))\s*№?\s*(\d+(?:\.\d+)*)/giu
    : /(?<![\p{L}\d_])(?:табл\.|таблиц(?:а|ы|е|у|ей|ах|ам|ами)?)\s*№?\s*(\d+(?:\.\d+)*)/giu;
  const next = /\s*([,;–—-]|и)\s*№?\s*(\d+(?:\.\d+)*)/iy;
  const ranges = [];
  for (const match of text.matchAll(words)) {
    let start = match[1];
    ranges.push({ start });
    next.lastIndex = match.index + match[0].length;
    let part;
    while ((part = next.exec(text))) {
      if (/[-–—]/.test(part[1])) ranges.push({ start, end: part[2] });
      start = part[2];
      ranges.push({ start });
    }
  }
  return ranges;
}

function coversNumber({ start, end }, number) {
  if (number === start) return true;
  if (!end) return false;
  const split = value => value.lastIndexOf(".") + 1;
  const n = split(number);
  const prefix = number.slice(0, n);
  if (start.slice(0, split(start)) !== prefix || end.slice(0, split(end)) !== prefix) return false;
  const [a, b, x] = [start, end, number].map(value => Number(value.slice(n)));
  return [a, b, x].every(Number.isSafeInteger) && a <= x && x <= b;
}
