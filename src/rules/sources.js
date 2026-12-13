function checkReferencesAndSources(parsed, add) {
  const { start, end, content, items } = parsed.bibliography;
  const profile = PROFILES[parsed.documentType?.key || "unknown"];
  const outside = start < 0 ? parsed.paragraphs : [...parsed.paragraphs.slice(0, start), ...parsed.paragraphs.slice(end)];
  const citedAt = new Map();
  const invalidCitations = [];
  for (const p of outside.filter(p => !p.isToc && !p.isTitlePage)) {
    const found = parseCitationNumbers(p.text);
    for (const number of found.numbers) {
      if (!citedAt.has(number)) citedAt.set(number, p);
    }
    found.invalid.forEach(snippet => invalidCitations.push({ paragraphIndex: p.index, snippet }));
  }
  const uniqueCitations = Array.from(citedAt.keys()).sort((a, b) => a - b);
  const sourceNumbers = new Map();
  const duplicates = new Map();
  for (const p of items) {
    const label = p.hasNumbering && p.listLabel ? p.listLabel : p.text;
    const match = label.match(/^\[?(\d+)/);
    if (!match) continue;
    const number = Number(match[1]);
    if (sourceNumbers.has(number)) duplicates.set(number, p);
    else sourceNumbers.set(number, p);
  }

  if (start < 0) {
    add({
      severity: "critical", rule: "SOURCES_SECTION_MISSING", title: "Не найден раздел источников",
      requirement: "В работе должен быть раздел со списком источников.",
      message: "Заголовок библиографии в основном документе не распознан.",
      recommendation: "Проверьте заголовок раздела, например «Список используемых источников»."
    });
  } else {
    const unnumbered = content.filter(p => !isNumericListItem(p));
    add({
      severity: !items.length ? "critical" : unnumbered.length ? "manual" : "ok",
      rule: "SOURCES_NUMBERED_FINAL_LIST",
      title: !items.length ? "Не найдены нумерованные источники" : unnumbered.length
        ? "Проверьте границы записей библиографии" : "Источники оформлены нумерованным списком",
      requirement: "Каждому источнику соответствует нумерованная запись.",
      message: `Нумерованных записей: ${items.length}. Других текстовых абзацев в разделе: ${unnumbered.length}.`,
      paragraphIndex: parsed.paragraphs[start].index,
      examples: paragraphExamples(unnumbered),
      recommendation: unnumbered.length ? "Проверьте, относятся ли эти абзацы к предыдущим записям." :
        items.length ? "Без действий." : "Добавьте записи после заголовка библиографии."
    });
    if (profile.sources) {
      const required = profile.minimumSeverity === "critical";
      add({
        severity: items.length < profile.sources ? profile.minimumSeverity : "ok", rule: "SOURCES_COUNT",
        title: items.length < profile.sources ? "Источников меньше указанного в профиле числа" : "Количество источников соответствует профилю",
        requirement: `${profile.label}: ${required ? "требуется" : "рекомендуется"} не менее ${profile.sources} источников.`,
        message: `Найдено ${items.length} при ${required ? "обязательном" : "рекомендуемом"} минимуме ${profile.sources}.`,
        paragraphIndex: parsed.paragraphs[start].index,
        recommendation: items.length < profile.sources ? "Сверьте список с использованными материалами и требованиями преподавателя." : "Без действий."
      });
    }
  }

  if (duplicates.size) {
    add({ severity: "warning", rule: "SOURCES_DUPLICATE_NUMBERS", title: "Номер источника используется повторно",
      requirement: "Номер ссылки должен указывать на одну запись.",
      message: `Повторяющиеся номера: ${[...duplicates.keys()].join(", ")}.`,
      examples: paragraphExamples([...duplicates.values()]), recommendation: "Исправьте нумерацию записей и связанных с ними ссылок." });
  }
  const unused = [...sourceNumbers.keys()].filter(n => !citedAt.has(n));
  if (unused.length) {
    add({
      severity: invalidCitations.length ? "manual" : parsed.documentType?.key === "rmp" ? "info" : "warning", rule: "SOURCES_UNCITED", title: "Для части источников не найдены ссылки",
      requirement: parsed.documentType?.key === "rmp" ? "В профиле РМП рекомендуется связывать источники с текстом." :
        "Записи библиографии должны быть связаны с текстом работы.",
      message: `Источники без распознанной ссылки: ${unused.join(", ")}.`,
      examples: paragraphExamples(unused.map(n => sourceNumbers.get(n))),
      recommendation: "Проверьте, где использован каждый из перечисленных источников."
    });
  }
  if (invalidCitations.length) {
    add({
      severity: "manual", rule: "CITATIONS_SEQUENCE",
      requirement: "Номер или диапазон в квадратных скобках должен указывать на записи в библиографии.",
      title: "Часть номеров ссылок не удалось разобрать",
      message: "В ссылках обнаружены недопустимые номера или слишком большие диапазоны. Эти ссылки не включены в проверку соответствия источникам.",
      paragraphIndex: invalidCitations[0].paragraphIndex,
      examples: invalidCitations,
      fragment: sampleFragments(invalidCitations, item => item.snippet),
      recommendation: "Проверить числа и диапазоны в квадратных скобках.", confidence: "high"
    });
  }
  if (thesisTypes.includes(parsed.documentType?.key)) {
    const firstMentions = [...citedAt.keys()];
    const outOfOrder = firstMentions.filter((n, i) => i > 0 && n < firstMentions[i - 1]);
    if (outOfOrder.length) {
      add({ severity: "warning", rule: "CITATIONS_FIRST_MENTION_ORDER", title: "Нарушен порядок первого упоминания источников",
        requirement: "Номера присваиваются источникам по порядку первого упоминания.",
        message: `Порядок первого появления: ${firstMentions.join(", ")}.`,
        examples: paragraphExamples(outOfOrder.map(n => citedAt.get(n))), recommendation: "Согласуйте порядок ссылок и нумерацию списка." });
    }
  }
  if (!uniqueCitations.length && !invalidCitations.length) {
    add({
      severity: "critical",
      rule: "CITATIONS_MISSING",
      requirement: "Использованные источники указываются в тексте ссылками в квадратных скобках.",
      title: "Не найдены ссылки на источники вида [n]",
      message: "За пределами библиографии не найдены ссылки в квадратных скобках.",
      recommendation: "Добавить ссылки на источники в формате [1], [2, с. 67] и т. п.",
      confidence: "high"
    });
  } else if (uniqueCitations.length && start >= 0) {
    const outOfRange = uniqueCitations.filter(n => !sourceNumbers.has(n));
    if (outOfRange.length) {
      add({
        severity: "warning",
        rule: "CITATIONS_SEQUENCE",
        title: "Для ссылок в тексте отсутствуют записи в списке",
        requirement: "Каждая ссылка должна указывать на номер в библиографии.",
        message: `Нет соответствующих источников: ${outOfRange.join(", ")}.`,
        examples: paragraphExamples(outOfRange.map(n => citedAt.get(n))),
        recommendation: "Сверить номера ссылок с порядком списка источников.",
        confidence: "medium"
      });
    } else if (!invalidCitations.length && !unused.length && !duplicates.size) {
      add({
        severity: "ok",
        rule: "CITATIONS_PRESENT",
        requirement: "Номера ссылок в тексте и записей в библиографии должны соответствовать друг другу.",
        title: "Ссылки на источники найдены",
        message: `Уникальных ссылок: ${uniqueCitations.length}.`,
        recommendation: "Проверить, что каждая ссылка стоит рядом с заимствованной мыслью.",
        confidence: "medium"
      });
    }
  }
}

function parseCitationNumbers(text) {
  const numbers = new Set();
  const invalid = [];
  for (const match of String(text || "").matchAll(/\[([^\]\n]+)\]/g)) {
    if (!/^\d/.test(match[1])) continue;
    const content = match[1].replace(/[,;]\s*(?:стр|с|c)\.?\s*\d+(?:\s*[-–—]\s*\d+)?/giu, "").trim();
    if (!/^\d+(?:\s*[,;–—-]\s*\d+)*$/u.test(content)) continue;
    const values = new Set();
    let valid = true;
    for (const item of content.split(/[,;]/)) {
      const range = item.trim().split(/\s*[-–—]\s*/).map(Number);
      const [start, end = start] = range;
      if (range.length > 2 || !Number.isSafeInteger(start) || !Number.isSafeInteger(end)
        || start < 1 || end < start || end > 1000000 || end - start > 1000 || values.size + end - start + 1 > 1000) {
        valid = false; break;
      }
      for (let number = start; number <= end; number++) values.add(number);
    }
    if (valid) values.forEach(number => numbers.add(number));
    else invalid.push(match[0]);
  }
  return { numbers: [...numbers], invalid };
}
