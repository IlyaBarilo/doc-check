function checkLists(parsed, add) {
  const sourceIndexes = new Set(parsed.bibliography.content.map(p => p.index));
  const semicolonListIssues = analyzeSemicolonLists(parsed.paragraphs, sourceIndexes);
  const manual = parsed.paragraphs.filter(p => {
    if (sourceIndexes.has(p.index)) return false;
    if (!p.text || p.hasNumbering || !isListMarkerCheckCandidate(p)) return false;
    return /^(\d+[\.\)]|[A-Za-zА-Яа-яЁё][\).]|[-–—•])\s+\S/.test(p.text);
  });

  const invalidMarkers = parsed.paragraphs
    .filter(p => isListMarkerCheckCandidate(p) && !sourceIndexes.has(p.index))
    .map(p => ({ paragraph: p, marker: detectListMarker(p) }))
    .filter(item => item.marker && !item.marker.allowed);

  if (invalidMarkers.length) {
    add({
      severity: "warning",
      rule: "LIST_MARKERS_ALLOWED",
      title: "Недопустимые маркеры списков",
      message: `Найдено списков с недопустимыми маркерами: ${invalidMarkers.length}. Разрешены тире и буквенный формат а), б), в). Цифровая нумерация допустима только в списке источников.`,
      fragment: sampleFragments(invalidMarkers, item => `${item.marker.label}: ${item.paragraph.text}`),
      paragraphIndex: invalidMarkers[0].paragraph.index,
      section: invalidMarkers[0].paragraph.section,
      examples: invalidMarkers.slice(0, 12).map(item => ({
        paragraphIndex: item.paragraph.index,
        section: item.paragraph.section,
        snippet: item.paragraph.text,
        anchorConfidence: "explicit"
      })),
      recommendation: "Заменить маркеры списка на тире или оформить пункты русскими строчными буквами: а), б), в). Цифровую нумерацию оставить только для списка источников.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "LIST_MARKERS_ALLOWED",
      title: "Недопустимые маркеры списков не обнаружены",
      message: "В найденных списках используются допустимые маркеры; цифровая нумерация вне списка источников не обнаружена.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (manual.length) {
    add({
      severity: "info",
      rule: "MANUAL_LISTS",
      title: "Найдены списки, набранные вручную",
      message: `Абзацев с признаками ручного списка: ${manual.length}.`,
      fragment: sampleFragments(manual, p => p.text),
      paragraphIndex: manual[0].index,
      section: manual[0].section,
      examples: manual.slice(0, 12).map(p => ({
        paragraphIndex: p.index,
        section: p.section,
        snippet: p.text,
        anchorConfidence: "explicit"
      })),
      recommendation: "Лучше использовать встроенные списки Word, чтобы нумерация не ломалась при правках.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "MANUAL_LISTS",
      title: "Ручные списки не обнаружены",
      message: "Подозрительных абзацев со списками без Word-нумерации не найдено.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (semicolonListIssues.length) {
    add({
      severity: "warning",
      rule: "SEMICOLON_LIST_STYLE",
      title: "Список с точками с запятой оформлен не полностью",
      message: `Найдено нарушений в списках, где элементы заканчиваются точкой с запятой: ${semicolonListIssues.length}. В таком списке элементы начинаются со строчной буквы, а последний элемент заканчивается точкой.`,
      fragment: sampleFragments(semicolonListIssues, item => `${item.paragraph.text} [${item.problem}]`),
      paragraphIndex: semicolonListIssues[0].paragraph.index,
      section: semicolonListIssues[0].paragraph.section,
      examples: semicolonListIssues.slice(0, 12).map(item => ({
        paragraphIndex: item.paragraph.index,
        section: item.paragraph.section,
        snippet: `${item.paragraph.text} [${item.problem}]`,
        anchorConfidence: "explicit"
      })),
      recommendation: "Если элементы списка разделяются точкой с запятой, начинать каждый элемент со строчной буквы, а последний элемент завершать точкой.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "SEMICOLON_LIST_STYLE",
      title: "Списки с точками с запятой оформлены корректно",
      message: "В списках с точками с запятой не найдено нарушений по строчной букве и завершающей точке.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }
}

function isListMarkerCheckCandidate(p) {
  if (!p.text || p.isToc) return false;
  if (p.inTable) return false;
  if (["heading", "section", "figureCaption", "tableCaption"].includes(p.role)) return false;
  return p.hasNumbering || looksLikeManualList(p.text);
}

function looksLikeManualList(text) {
  return /^(\d+[\.\)]|[A-Za-zА-Яа-яЁё][\).]|[-–—•*+▪◦‒])\s+\S/.test(text || "");
}

function analyzeSemicolonLists(paragraphs, sourceIndexes) {
  const blocks = collectListBlocksForSemicolonRule(paragraphs, sourceIndexes);
  const issues = [];
  blocks.forEach(block => {
    const contents = block.map(p => ({ paragraph: p, content: listItemContentText(p) }));
    if (!contents.some(item => /;\s*$/.test(item.content))) return;

    const last = contents[contents.length - 1];
    if (last && !/\.\s*$/.test(last.content)) {
      issues.push({
        paragraph: last.paragraph,
        problem: "последний элемент списка должен заканчиваться точкой"
      });
    }

    contents.forEach(item => {
      const first = firstLetter(item.content);
      if (first && !isLowercaseLetter(first)) {
        issues.push({
          paragraph: item.paragraph,
          problem: "элемент списка должен начинаться со строчной буквы"
        });
      }
    });
  });
  return uniqueListStyleIssues(issues);
}

function collectListBlocksForSemicolonRule(paragraphs, sourceIndexes) {
  const blocks = [];
  let current = [];
  let currentKey = "";
  const flush = () => {
    if (current.length > 1) blocks.push(current);
    current = [];
    currentKey = "";
  };

  paragraphs.forEach(p => {
    if (!isSemicolonListItemCandidate(p, sourceIndexes)) {
      flush();
      return;
    }
    const key = listItemBlockKey(p);
    if (current.length && key !== currentKey) flush();
    currentKey = key;
    current.push(p);
  });
  flush();
  return blocks;
}

function isSemicolonListItemCandidate(p, sourceIndexes) {
  if (!p || !p.text || p.isToc || p.inTable) return false;
  if (sourceIndexes.has(p.index)) return false;
  if (["heading", "section", "figureCaption", "tableCaption"].includes(p.role)) return false;
  return p.hasNumbering || looksLikeManualList(p.text);
}

function listItemBlockKey(p) {
  if (p.hasNumbering) return `numbering:${p.numId || ""}:${p.ilvl || ""}`;
  return "manual";
}

function listItemContentText(p) {
  const text = normalizeCaptionText(p.text);
  if (p.hasNumbering) return text;
  return text.replace(/^(\d+[\.\)]|[A-Za-zА-Яа-яЁё][\).]|[-–—•*+▪◦‒])\s+/, "").trim();
}

function firstLetter(text) {
  const match = String(text || "").match(/[A-Za-zА-Яа-яЁё]/);
  return match ? match[0] : "";
}

function isLowercaseLetter(letter) {
  return letter === letter.toLowerCase() && letter !== letter.toUpperCase();
}

function uniqueListStyleIssues(issues) {
  const seen = new Set();
  return issues.filter(issue => {
    const key = `${issue.paragraph.index}:${issue.problem}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function detectListMarker(p) {
  if (p.hasNumbering) {
    const info = p.numbering || {};
    const format = (info.format || "").toLowerCase();
    const template = info.text || "";
    const marker = normalizeListMarker(template);
    if (format === "bullet") {
      return {
        allowed: /^[-–—]$/.test(marker),
        label: `автоматический маркер «${marker || template || "bullet"}»`
      };
    }
    if ((format === "lowerletter" || format === "russianlower") && /^%\d\)$/.test(template)) {
      return { allowed: true, label: "автоматический буквенный список а)" };
    }
    if (isDecimalNumbering(p)) {
      return { allowed: false, label: "автоматическая цифровая нумерация вне списка источников" };
    }
    return {
      allowed: false,
      label: `автоматический формат «${[info.format, template].filter(Boolean).join(" ")}»`
    };
  }

  const match = (p.text || "").match(/^(\d+[\.\)]|[A-Za-zА-Яа-яЁё][\).]|[-–—•*+▪◦‒])\s+\S/);
  if (!match) return null;
  const marker = match[1];
  return {
    allowed: /^[-–—]$/.test(marker) || /^[а-яё]\)$/.test(marker),
    label: /^\d+/.test(marker) ? `ручная цифровая нумерация «${marker}» вне списка источников` : `ручной маркер «${marker}»`
  };
}

function normalizeListMarker(marker) {
  return String(marker || "")
    .replace(/\uF0B7/g, "•")
    .replace(/\uF0D8/g, "▪")
    .trim();
}
