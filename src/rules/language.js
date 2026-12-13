function checkAcademicStyle(parsed, emit) {
  const sourceRows = new Set(parsed.bibliography.content);
  const body = parsed.paragraphs.filter(p => isMainTextParagraph(p) && !sourceRows.has(p));
  const add = requireSample(emit, { FIRST_PERSON: body.length });
  const firstPerson = [];
  const re = /(?<![\p{L}\p{N}_])(я|мною|мне|меня|мой|моя|моё|мои|мы|нами|нам|нас|наш|наша|наше|наши|считаю|считаем)(?![\p{L}\p{N}_])/giu;
  body.forEach(p => {
    if (re.test(p.text)) firstPerson.push(p);
    re.lastIndex = 0;
  });
  if (firstPerson.length) {
    add({
      severity: "warning",
      rule: "FIRST_PERSON",
      title: "Найдены местоимения или формы первого лица",
      message: `Подозрительных абзацев: ${firstPerson.length}.`,
      fragment: sampleFragments(firstPerson, p => p.text),
      paragraphIndex: firstPerson[0].index,
      examples: paragraphExamples(firstPerson),
      section: firstPerson[0].section,
      recommendation: "Заменить «я/мы» на обезличенные формулировки: «в работе рассмотрено», «было разработано».",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "FIRST_PERSON",
      title: "Первое лицо в основном тексте не обнаружено",
      message: "Явных «я», «мы», «считаю» в основном тексте не найдено.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }
}

function checkTextSpacingAndDashes(parsed, add) {
  const paragraphs = parsed.paragraphs.filter(p => rawParagraphText(p).trim());
  const doubleSpaces = paragraphs.filter(p => hasSuspiciousDoubleSpaces(rawParagraphText(p)));
  const hyphenAsDash = paragraphs.filter(p => /[^\s][ \t]+[-\u2212][ \t]+[^\s]/.test(textForInlineChecks(p)));
  const dashInsideWord = paragraphs.filter(p => findDashInsideWordExamples(textForInlineChecks(p)).length);
  const englishQuotedWords = paragraphs
    .map(p => ({
      paragraph: p,
      examples: findQuotedEnglishWordExamples(textForInlineChecks(p))
    }))
    .filter(item => item.examples.length);
  const dashTypes = collectDashTypeStats(paragraphs);

  if (doubleSpaces.length) {
    add({
      severity: "warning",
      rule: "DOUBLE_SPACES",
      title: "Найдены двойные пробелы",
      message: `Абзацев с 2-4 пробелами подряд: ${doubleSpaces.length}. Группы из 5 и более пробелов не учитываются, так как могут использоваться для ручного выравнивания.`,
      fragment: sampleFragments(doubleSpaces, p => showDoubleSpaces(p)),
      paragraphIndex: doubleSpaces[0].index,
      section: doubleSpaces[0].section,
      examples: doubleSpaces.slice(0, 12).map(p => ({
        paragraphIndex: p.index,
        section: p.section,
        snippet: rawParagraphText(p),
        anchorConfidence: "explicit"
      })),
      recommendation: "Заменить двойные пробелы на одинарные. В Word удобно использовать поиск и замену: два пробела заменить на один.",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "DOUBLE_SPACES",
      title: "Двойные пробелы не обнаружены",
      message: "В тексте не найдено групп из 2-4 пробелов подряд. Группы из 5 и более пробелов этой проверкой не считаются ошибкой.",
      recommendation: "Без действий."
    });
  }

  if (hyphenAsDash.length) {
    add({
      severity: "warning",
      rule: "HYPHEN_AS_DASH",
      title: "Найден дефис или минус вместо тире",
      message: `Абзацев, где символ «-» использован как тире с пробелами вокруг: ${hyphenAsDash.length}. Дефис внутри слов, например «из-за», этой проверкой не считается ошибкой.`,
      fragment: sampleFragments(hyphenAsDash, p => rawParagraphText(p)),
      paragraphIndex: hyphenAsDash[0].index,
      section: hyphenAsDash[0].section,
      examples: hyphenAsDash.slice(0, 12).map(p => ({
        paragraphIndex: p.index,
        section: p.section,
        snippet: rawParagraphText(p),
        anchorConfidence: "explicit"
      })),
      recommendation: "Заменить конструкцию с « - » на тире: « — ». Дефис оставлять только внутри сложных слов.",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "HYPHEN_AS_DASH",
      title: "Дефис вместо тире не обнаружен",
      message: "Конструкции вида «слово - слово» не найдены.",
      recommendation: "Без действий."
    });
  }

  if (dashTypes.emDashCount && dashTypes.enDashCount) {
    const examples = uniqueParagraphs([...dashTypes.emDashParagraphs, ...dashTypes.enDashParagraphs]);
    add({
      severity: "warning",
      rule: "MIXED_DASH_TYPES",
      title: "В тексте смешаны разные виды тире",
      message: `В документе найдены оба вида тире: «—» — ${dashTypes.emDashCount}, «–» — ${dashTypes.enDashCount}. Нужно использовать один вид тире по всему тексту.`,
      fragment: sampleFragments(examples, p => showDashTypesInParagraph(p)),
      paragraphIndex: examples[0] ? examples[0].index : null,
      section: examples[0] ? examples[0].section : "",
      examples: examples.slice(0, 12).map(p => ({
        paragraphIndex: p.index,
        section: p.section,
        snippet: rawParagraphText(p),
        anchorConfidence: "explicit"
      })),
      recommendation: "Привести тире к одному виду во всем документе. Рекомендуемый вариант для тире в предложениях: длинное тире «—».",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "MIXED_DASH_TYPES",
      title: "Используется один вид тире",
      message: "Смешивание длинного тире «—» и короткого тире «–» не обнаружено.",
      recommendation: "Без действий."
    });
  }

  if (dashInsideWord.length) {
    add({
      severity: "warning",
      rule: "DASH_INSIDE_WORD",
      title: "Найдено тире внутри слова вместо дефиса",
      message: `Абзацев, где тире стоит между буквами: ${dashInsideWord.length}. Например, нужно писать «из-за», а не «из–за».`,
      fragment: sampleFragments(dashInsideWord, p => showDashInsideWord(p)),
      paragraphIndex: dashInsideWord[0].index,
      section: dashInsideWord[0].section,
      examples: dashInsideWord.slice(0, 12).map(p => ({
        paragraphIndex: p.index,
        section: p.section,
        snippet: rawParagraphText(p),
        anchorConfidence: "explicit"
      })),
      recommendation: "Заменить тире внутри слов на обычный дефис «-».",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "DASH_INSIDE_WORD",
      title: "Тире внутри слов не обнаружено",
      message: "Случаи вида «из–за» не найдены.",
      recommendation: "Без действий."
    });
  }

  if (englishQuotedWords.length) {
    add({
      severity: "warning",
      rule: "ENGLISH_WORDS_IN_QUOTES",
      title: "Английские слова взяты в кавычки",
      message: `Абзацев с английскими словами или короткими английскими фразами в кавычках: ${englishQuotedWords.length}.`,
      fragment: sampleFragments(englishQuotedWords, item => `${item.examples.join("; ")} [абзац: ${shorten(rawParagraphText(item.paragraph), 140)}]`),
      paragraphIndex: englishQuotedWords[0].paragraph.index,
      section: englishQuotedWords[0].paragraph.section,
      examples: englishQuotedWords.slice(0, 12).map(item => ({
        paragraphIndex: item.paragraph.index,
        section: item.paragraph.section,
        snippet: item.examples[0],
        anchorConfidence: "explicit"
      })),
      recommendation: "Убрать кавычки вокруг английского термина или заменить его русским эквивалентом, если это уместно.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "ENGLISH_WORDS_IN_QUOTES",
      title: "Английские слова в кавычках не обнаружены",
      message: "Фрагменты вида «frontend» или \"framework\" не найдены.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }
}

function rawParagraphText(p) {
  return String(p && p.rawText !== undefined ? p.rawText : (p && p.text) || "").replace(/\u00a0/g, " ");
}

function textForInlineChecks(p) {
  const runText = p && Array.isArray(p.runs) ? p.runs.map(run => run.text || "").join("") : "";
  const variants = [rawParagraphText(p), runText, p && p.text ? p.text : ""]
    .map(text => String(text || "").replace(/\s+/g, " ").trim())
    .filter(Boolean);
  return Array.from(new Set(variants)).join("\n");
}

function showDoubleSpaces(p) {
  return rawParagraphText(p)
    .replace(/[\r\n\t]+/g, " ")
    .replace(/(^|[^ ])( {2,4})(?! )/g, "$1 [двойной пробел] ")
    .trim();
}

function hasSuspiciousDoubleSpaces(text) {
  return /(^|[^ ]) {2,4}(?! )/.test(String(text || ""));
}

function collectDashTypeStats(paragraphs) {
  const stats = {
    emDashCount: 0,
    enDashCount: 0,
    emDashParagraphs: [],
    enDashParagraphs: []
  };
  paragraphs.forEach(p => {
    const text = rawParagraphText(p);
    const emCount = countChar(text, "\u2014");
    const enCount = countChar(text, "\u2013");
    if (emCount) {
      stats.emDashCount += emCount;
      stats.emDashParagraphs.push(p);
    }
    if (enCount) {
      stats.enDashCount += enCount;
      stats.enDashParagraphs.push(p);
    }
  });
  return stats;
}

function showDashTypesInParagraph(p) {
  const text = rawParagraphText(p);
  return `${text} [—: ${countChar(text, "\u2014")}, –: ${countChar(text, "\u2013")}]`;
}

function findDashInsideWordExamples(text) {
  const source = String(text || "").replace(/[\u00a0\u200B-\u200F\u202A-\u202E\u2060\uFEFF]/g, "");
  const found = [];
  const seen = new Set();
  for (let i = 0; i < source.length; i++) {
    if (!isWordDash(source[i])) continue;
    const before = source[i - 1] || "";
    const after = source[i + 1] || "";
    if (!isLetterChar(before) || !isLetterChar(after)) continue;
    let start = i - 1;
    while (start > 0 && isWordPartChar(source[start - 1])) start--;
    let end = i + 2;
    while (end < source.length && isWordPartChar(source[end])) end++;
    const example = source.slice(start, end).replace(/\s+/g, " ").trim();
    if (seen.has(example)) continue;
    seen.add(example);
    found.push(example);
    if (found.length >= 4) break;
  }
  return found;
}

function showDashInsideWord(p) {
  const examples = findDashInsideWordExamples(textForInlineChecks(p));
  if (examples.length) return `${rawParagraphText(p)} [фрагменты: ${examples.join("; ")}]`;
  return rawParagraphText(p);
}

function findQuotedEnglishWordExamples(text) {
  const source = String(text || "").replace(/\u00a0/g, " ");
  const quotePatterns = [
    { regex: /«([^»]{1,120})»/g, left: "«", right: "»" },
    { regex: /"([^"]{1,120})"/g, left: "\"", right: "\"" },
    { regex: /“([^”]{1,120})”/g, left: "“", right: "”" },
    { regex: /„([^“]{1,120})“/g, left: "„", right: "“" }
  ];
  const found = [];
  const seen = new Set();

  quotePatterns.forEach(pattern => {
    let match;
    pattern.regex.lastIndex = 0;
    while ((match = pattern.regex.exec(source))) {
      const content = normalizeQuotedEnglishContent(match[1]);
      if (!isQuotedEnglishWordContent(content)) continue;
      const example = `${pattern.left}${content}${pattern.right}`;
      const key = example.toLowerCase();
      if (seen.has(key)) continue;
      seen.add(key);
      found.push(example);
      if (found.length >= 4) break;
    }
  });

  return found;
}

function normalizeQuotedEnglishContent(text) {
  return String(text || "")
    .replace(/[\r\n\t]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isQuotedEnglishWordContent(text) {
  const content = normalizeQuotedEnglishContent(text);
  const body = content.replace(/[.!?;,]+$/g, "").trim();
  if (body.length < 2 || body.length > 80) return false;
  if (!/[A-Za-z]/.test(body)) return false;
  if (/[А-Яа-яЁё]/.test(body)) return false;
  if (/https?:\/\/|www\.|@|\\|\/|[<>{}\[\]=]|_/.test(body)) return false;
  return /^[A-Za-z0-9+#]+(?:[ -][A-Za-z0-9+#]+)*$/.test(body);
}

function isWordDash(char) {
  return /[\u2010\u2011\u2012\u2013\u2014\u2015\u2212]/.test(char || "");
}

function isLetterChar(char) {
  return /[A-Za-z\u0400-\u04FF]/.test(char || "");
}

function isWordPartChar(char) {
  return isLetterChar(char) || char === "-" || isWordDash(char);
}

function countChar(text, char) {
  return Array.from(String(text || "")).filter(item => item === char).length;
}

function uniqueParagraphs(paragraphs) {
  const seen = new Set();
  return paragraphs.filter(p => {
    const key = p && p.index !== undefined ? p.index : rawParagraphText(p);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
