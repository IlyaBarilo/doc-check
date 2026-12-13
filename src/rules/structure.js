function checkStructure(parsed, add) {
  const headingsText = parsed.paragraphs.filter(isStructuralHeading).map(paragraphHeadingText).filter(Boolean);
  const has = regex => headingsText.some(h => regex.test(h));
  const required = [
    ["CONTENTS", "Содержание или оглавление", /^(содержание|оглавление)$/i],
    ["INTRO", "Введение", /^введение$/i],
    ["CHAPTER_1", "Глава или раздел 1", /^(?:глава\s+)?1\.?\s+/i],
    ["CHAPTER_2", "Глава или раздел 2", /^(?:глава\s+)?2\.?\s+/i],
    ["CONCLUSION", "Заключение", /^заключение$/i],
    ["SOURCES", "Список источников", SOURCE_HEADING]
  ];
  if (parsed.documentType?.key === "rmp") {
    required.splice(4, 0, ["CHAPTER_3", "Глава или раздел 3", /^(?:глава\s+)?3\.?\s+/i]);
  }
  const missing = required.filter(([, , regex]) => !has(regex));
  if (missing.length) {
    add({
      severity: "critical",
      rule: "REQUIRED_SECTIONS",
      requirement: required.map(([, label]) => label).join(", ") + ".",
      title: "Не найдены обязательные структурные элементы",
      message: `Отсутствуют или нестандартно названы: ${missing.map(m => m[1]).join(", ")}.`,
      recommendation: "Проверить заголовки разделов и привести их к требованиям методички.",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "REQUIRED_SECTIONS",
      requirement: required.map(([, label]) => label).join(", ") + ".",
      title: "Обязательные разделы найдены",
      message: "Содержание, введение, главы, заключение и список источников присутствуют.",
      recommendation: "Без действий."
    });
  }

  const intro = extractSectionText(parsed.paragraphs, /^введение$/i, /^(1\.?\s+|глава\s+1\b)/i);
  const taskAnalysis = analyzeTasks(intro);
  const taskCount = taskAnalysis.count;
  if (taskCount === 0) {
    add({
      severity: "critical",
      rule: "TASKS_MISSING",
      title: "Во введении не удалось найти задачи работы",
      message: "Во введении должен быть отдельный блок задач со списком пунктов после строки «Задачи:».",
      fragment: "Задачи:\n– Проанализировать...\n– Разработать...",
      recommendation: "Добавить во введение блок «Задачи:» и оформить 5-7 задач пунктами списка.",
      confidence: "medium"
    });
  } else if (taskCount < 5 || taskCount > 7) {
    add({
      severity: "critical",
      rule: "TASKS_COUNT",
      title: "Количество задач во введении отличается от 5-7",
      message: `Найдено задач: ${taskCount}.`,
      fragment: sampleFragments(taskAnalysis.examples, item => item.snippet),
      paragraphIndex: taskAnalysis.examples[0] ? taskAnalysis.examples[0].paragraphIndex : null,
      section: taskAnalysis.examples[0] ? taskAnalysis.examples[0].section : "",
      examples: taskAnalysis.examples.map(item => ({
        paragraphIndex: item.paragraphIndex,
        section: item.section,
        snippet: item.snippet,
        anchorConfidence: "explicit"
      })),
      recommendation: "Скорректировать список задач до 5-7 пунктов.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "TASKS_COUNT",
      title: "Количество задач похоже на требуемое",
      message: `Найдено задач: ${taskCount}.`,
      recommendation: "Проверить смысловую связь задач с главами.",
      confidence: "medium"
    });
  }
}

function contentsKey(text) {
  return normalizeHeading(text).replace(/^глава\s+(?=\d)/, "")
    .replace(/^(\d+(?:\.\d+)*)[.:]?\s+/, "$1 ").replace(/[–—]/g, "-");
}

function checkContents(parsed, add) {
  const entries = parsed.paragraphs.filter(p => p.isToc && p.text);
  const hasContents = parsed.paragraphs.some(p => isStructuralHeading(p) && /^(содержание|оглавление)$/.test(paragraphHeadingText(p)));
  if (!entries.length && !hasContents) return;
  const headings = parsed.paragraphs.filter(p => isStructuralHeading(p) && p.text &&
    !/^(содержание|оглавление)$/.test(paragraphHeadingText(p)));
  const recommendation = "В Word обновите оглавление целиком и сверьте названия и порядок разделов. Номера страниц не проверяются.";
  if (!entries.length || !headings.length) {
    add({ rule: "TOC_HEADINGS", severity: "insufficient", title: "Не удалось сопоставить оглавление и текст",
      message: "Строки оглавления или заголовки не распознаны.", recommendation });
    return;
  }
  const byTitle = new Map();
  for (const p of headings) {
    const key = contentsKey(addVisibleListLabel(p.text, p));
    if (!byTitle.has(key)) byTitle.set(key, []);
    byTitle.get(key).push(p);
  }
  const unmatched = [], reordered = [], matched = new Set();
  let previous = 0;
  for (const p of entries) {
    // Preserve digits which belong to a real title. Prefer the full title for ambiguous space separators.
    const title = p.rawText.trim().replace(/(?:\t+|[.…·]{2,}|…)\s*\d+\s*$/, "");
    const key = contentsKey(addVisibleListLabel(title, p));
    const bare = key.replace(/\s+\d{1,4}$/, "");
    const candidates = byTitle.get(key) || byTitle.get(bare);
    const heading = candidates?.shift();
    if (!heading) { unmatched.push(p); continue; }
    matched.add(heading);
    if (heading.index < previous) reordered.push(p);
    previous = heading.index;
  }
  // The local rules (§3.2) include subsections. A mismatch still needs human review.
  const absent = headings.filter(p => !matched.has(p));
  const problems = [...unmatched, ...absent, ...reordered];
  const details = [];
  for (const [label, rows] of [["Только в оглавлении", unmatched], ["Только в тексте", absent], ["Нарушен порядок", reordered]]) {
    if (rows.length) details.push(label + " (" + rows.length + "): " + rows.slice(0, 4)
      .map(p => "«" + shorten(addVisibleListLabel(p.text, p), 100) + "»").join(", ") + ".");
  }
  add({ rule: "TOC_HEADINGS", severity: problems.length ? "manual" : "ok",
    title: problems.length ? "Сверьте оглавление с заголовками" : "Распознанные строки оглавления совпадают с заголовками",
    message: details.join(" ") || "Сопоставлено строк: " + matched.size + ". Номера страниц не проверялись.",
    examples: paragraphExamples(problems), recommendation: problems.length ? recommendation : "Без действий.", confidence: "medium" });
}

function checkSequenceGaps(items, rule, label, add) {
  const groups = new Map();
  for (const { p, number } of items) {
    const pos = number.lastIndexOf(".") + 1;
    const prefix = number.slice(0, pos);
    const suffix = Number(number.slice(pos));
    if (!Number.isSafeInteger(suffix) || suffix < 1 || /(?:^|\.)0\./.test(prefix)) continue;
    if (!groups.has(prefix)) groups.set(prefix, new Map());
    groups.get(prefix).set(suffix, p);
  }
  const gaps = [], examples = [];
  for (const [prefix, group] of groups) {
    let next = 1;
    for (const n of [...group.keys()].sort((a,b) => a - b)) {
      if (n > next) {
        gaps.push(prefix + next + (n > next + 1 ? "–" + prefix + (n - 1) : ""));
        examples.push(group.get(n));
      }
      next = n + 1;
    }
  }
  if (!gaps.length) return;
  add({ severity: "warning", rule, title: "Пропуски в нумерации " + label,
    message: "Не найдены номера: " + gaps.slice(0, 100).join(", ") + (gaps.length > 100 ? "…" : "."),
    examples: paragraphExamples(examples), fragment: sampleFragments(examples, p => p.text),
    recommendation: "Проверьте элемент после каждого пропуска и обновите автоматическую нумерацию.", confidence: "medium" });
}

function checkNumbering(parsed, add) {
  const numericHeadings = parsed.paragraphs
    .filter(isStructuralHeading)
    .map(p => ({ p, match: paragraphHeadingText(p).match(/^(?:глава\s+)?(\d+(?:\.\d+)*)\.?\s+\S/) }))
    .filter(item => item.match)
    .map(item => ({ p: item.p, number: item.match[1], parts: item.match[1].split(".").map(Number) }));

  const top = numericHeadings.filter(h => h.parts.length === 1).map(h => h.parts[0]);
  const skippedTop = findSkippedNumbers(Array.from(new Set(top)));
  if (skippedTop.length) {
    add({
      severity: "warning",
      rule: "SECTION_NUMBERING_SKIP",
      title: "В нумерации разделов есть пропуски",
      message: `Номера верхнего уровня: ${Array.from(new Set(top)).join(", ")}. Пропущены: ${skippedTop.join(", ")}.`,
      recommendation: "Проверить номера разделов и заголовки в оглавлении.",
      confidence: "high"
    });
  }

  const duplicates = findDuplicateStrings(numericHeadings.map(h => h.number));
  if (duplicates.length) {
    add({
      severity: "warning",
      rule: "SECTION_NUMBERING_DUPLICATES",
      title: "Есть повторяющиеся номера разделов или подразделов",
      message: `Повторяются номера: ${duplicates.join(", ")}.`,
      examples: paragraphExamples(numericHeadings.filter(item => duplicates.includes(item.number))),
      recommendation: "Проверить нумерацию заголовков.",
      confidence: "high"
    });
  }

  checkSequenceGaps(numericHeadings.filter(h => h.parts.length > 1), "SUBSECTION_NUMBERING_SKIP", "подразделов", add);
  for (const [kind, rule, label] of [["figure", "FIGURE_NUMBERING", "рисунков"], ["table", "TABLE_NUMBERING", "таблиц"]]) {
    const items = parsed.paragraphs.filter(p => isCaption(p, kind))
      .map(p => ({ p, number: captionNumber(p) })).filter(item => item.number);
    checkSequenceGaps(items, rule + "_SKIP", label, add);
    const duplicates = new Set(findDuplicateStrings(items.map(i => i.number)));
    if (!duplicates.size) continue;
    const repeated = items.filter(i => duplicates.has(i.number));
    add({ severity: "warning", rule, title: "Повторяются номера " + label,
      message: "Повторяющиеся номера: " + [...duplicates].join(", ") + ".",
      fragment: sampleFragments(repeated, i => i.p.text), examples: paragraphExamples(repeated),
      recommendation: "Проверьте подписи и ссылки в тексте.", confidence: "high" });
  }
}

function extractSectionText(paragraphs, startRe, endRe) {
  const start = paragraphs.findIndex(p => isStructuralHeading(p) && startRe.test(paragraphHeadingText(p)));
  if (start < 0) return [];
  let end = paragraphs.length;
  for (let i = start + 1; i < paragraphs.length; i++) {
    if (isStructuralHeading(paragraphs[i]) && endRe.test(paragraphHeadingText(paragraphs[i]))) {
      end = i;
      break;
    }
  }
  return paragraphs.slice(start + 1, end);
}

function analyzeTasks(paragraphs) {
  if (!paragraphs.length) return { count: 0, examples: [] };
  const start = paragraphs.findIndex(isTaskIntroParagraph);
  if (start < 0) return { count: 0, examples: [] };

  const inlineExamples = collectInlineTaskListExamples(paragraphs[start]);
  const listItems = collectFirstListBlock(paragraphs.slice(start + 1, start + 31));
  const examples = [
    ...inlineExamples,
    ...listItems.map(p => ({
      paragraphIndex: p.index,
      section: p.section,
      snippet: p.text
    }))
  ];
  return {
    count: examples.length,
    examples
  };
}

function countTasks(paragraphs) {
  return analyzeTasks(paragraphs).count;
}

function collectFirstListBlock(paragraphs) {
  const items = [];
  let listFormat = "";
  for (let index = 0; index < paragraphs.length; index++) {
    const p = paragraphs[index];
    if (isTaskListPageBreakBoundary(paragraphs, index) || (p.hardPageBreak && !p.text)) break;
    if (!p.text) {
      if (items.length) break;
      continue;
    }
    if (isTaskListStopParagraph(p)) break;

    const itemFormat = taskListItemFormat(p);
    if (itemFormat && (!listFormat || itemFormat === listFormat)) {
      listFormat = listFormat || itemFormat;
      items.push(p);
      continue;
    }
    if (items.length) break;
  }
  return items;
}

function isTaskListPageBreakBoundary(paragraphs, index) {
  const p = paragraphs[index];
  const prev = index > 0 ? paragraphs[index - 1] : null;
  return Boolean((p && p.pageBreakBefore) || (prev && prev.hardPageBreak));
}

function isTaskListStopParagraph(p) {
  return ["heading", "section"].includes(p.role) || isCenteredUppercaseText(p);
}

function isTaskIntroParagraph(p) {
  return Boolean(p && taskIntroLabelMatch(p.text));
}

function taskIntroLabelMatch(text) {
  return String(text || "").match(/(?:задач[аи]?\s*:|решить\s+следующие\s+задачи\s*:|поставлены\s+следующие\s+задачи\s*:|решить\s+следующие\s+задачи|поставлены\s+следующие\s+задачи)/i);
}

function collectInlineTaskListExamples(paragraph) {
  if (!paragraph || !paragraph.text) return [];
  const label = taskIntroLabelMatch(paragraph.text);
  if (!label) return [];

  const tail = paragraph.text.slice(label.index + label[0].length).trim();
  if (!tail) return [];

  const markerRe = /(?:^|\s)(\d+[\.\)]|[A-Za-zА-Яа-яЁё]\)|[-–—•])\s+/g;
  const markers = [];
  let match;
  while ((match = markerRe.exec(tail))) {
    const markerOffset = match.index + (match[0].startsWith(" ") ? 1 : 0);
    markers.push({
      marker: match[1],
      markerOffset,
      start: match.index + match[0].length
    });
  }
  if (!markers.length) return [];

  return markers.map((marker, index) => {
    const next = markers[index + 1];
    const end = next ? next.markerOffset : tail.length;
    const text = tail.slice(marker.start, end).replace(/\s+/g, " ").trim();
    return {
      paragraphIndex: paragraph.index,
      section: paragraph.section,
      snippet: `${marker.marker} ${text}`.trim()
    };
  }).filter(item => item.snippet.length > 2);
}

function isTaskListItem(p) {
  if (!p || !p.text) return false;
  if (p.hasNumbering) return true;
  return /^(\d+[\.\)]|[A-Za-zА-Яа-яЁё]\)|[-–—•])\s+\S/.test(p.text);
}

function taskListItemFormat(p) {
  if (!isTaskListItem(p) || isTaskListStopParagraph(p)) return "";
  if (p.hasNumbering) return `numbering:${p.numId || ""}:${p.ilvl || ""}`;
  const marker = p.text.match(/^(\d+[\.\)]|[A-Za-zА-Яа-яЁё]\)|[-–—•])\s+\S/);
  if (!marker) return "";
  if (/[-–—]/.test(marker[1])) return "manual:dash";
  if (marker[1] === "•") return "manual:bullet";
  return "manual:ordered";
}
