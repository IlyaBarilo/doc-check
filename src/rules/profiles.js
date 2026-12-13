const MAIN_SECTIONS = /^(введение|заключение|оглавление|содержание)$/i;
const SOURCE_HEADING = /^(список (?:использованных |используемых )?источников|библиографический список|список литературы)$/iu;
const PROFILES = {
  vkr: { label: "ВКР", sources: 15, minimumSeverity: "critical" },
  mdp: { label: "Междисциплинарная курсовая (МДП)", sources: 15, minimumSeverity: "critical" },
  rmp: { label: "Курсовая по разработке игры (РМП)", sources: 5, minimumSeverity: "info" },
  course: { label: "Курсовая — общая проверка" },
  lab: { label: "Лабораторная" },
  unknown: { label: "Универсальная проверка" }
};
const thesisTypes = ["vkr", "mdp"];
const bibliographyTypes = ["vkr", "mdp", "rmp", "course"];
const RULE_DOCUMENT_TYPES = new Map([
  ["REQUIRED_SECTIONS", ["vkr", "mdp", "rmp"]],
  ["TASKS_MISSING", thesisTypes],
  ["TASKS_COUNT", thesisTypes],
  ["SOURCES_SECTION_MISSING", bibliographyTypes],
  ["SOURCES_NUMBERED_FINAL_LIST", bibliographyTypes],
  ["SOURCES_COUNT", ["vkr", "mdp", "rmp"]],
  ["CITATIONS_MISSING", bibliographyTypes],
  ["CITATIONS_SEQUENCE", bibliographyTypes],
  ["SOURCES_UNCITED", bibliographyTypes],
  ["SOURCES_DUPLICATE_NUMBERS", bibliographyTypes],
  ["CITATIONS_FIRST_MENTION_ORDER", thesisTypes],
  ["CITATIONS_PRESENT", bibliographyTypes],
  ["SECTION_NUMBERING_SKIP", thesisTypes],
  ["SECTION_NUMBERING_DUPLICATES", thesisTypes],
  ["IMAGES_MISSING", thesisTypes],
  ["CHAPTER_2_SCREENSHOTS", thesisTypes],
  ["TABLES_MISSING", thesisTypes]
]);

const RULE_REQUIREMENTS = new Map([
  ["PAGE_MARGINS PAGE_MARGINS_MISSING", "Поля страницы: слева 30 мм, справа 10 мм, сверху и снизу 20 мм."],
  ["PAGE_SIZE_MISSING PAGE_SIZE_A4", "Формат страницы — A4."],
  ["FONT_FAMILY FONT_FAMILY_INHERITED", "Для основного текста используется Times New Roman."],
  ["FONT_SIZE FONT_SIZE_UNDETERMINED", "Основной текст — 14 пт, текст таблиц — 12 или 14 пт."],
  ["TEXT_COLOR_BLACK", "Цвет текста — чёрный или автоматический."],
  ["INLINE_BOLD_TEXT ITALIC_TEXT", "В обычном тексте используется прямое начертание без полужирного выделения."],
  ["UNDERLINED_TEXT", "Подчёркивание обычного текста требует проверки."],
  ["LINE_SPACING LINE_SPACING_INHERITED", "Межстрочный интервал основного текста — 1,5."],
  ["PARAGRAPH_SPACING_ZERO PARAGRAPH_SPACING_UNDETERMINED", "Интервалы до и после абзаца — 0 пт."],
  ["FIRST_LINE_INDENT", "Отступ первой строки основного текста — 1,25 см."],
  ["CENTERED_TEXT_NO_INDENT", "У центрированного абзаца отсутствует отступ первой строки."],
  ["CENTERED_UPPERCASE_HEADING_BOLD", "Для центрированного заголовка прописными буквами проверяется полужирное начертание."],
  ["TEXT_ALIGNMENT", "Обычные текстовые абзацы выравниваются по ширине."],
  ["FIGURE_CAPTIONS FIGURE_CAPTION_LABEL", "Подпись рисунка содержит обозначение, номер и название, например «Рис. 1. Название»."],
  ["FIGURE_CAPTION_FORMATTING", "Подпись рисунка выравнивается по центру без абзацного отступа."],
  ["TITLE_TRAILING_DOT", "В конце заголовка не ставится точка."],
  ["TASKS_COUNT TASKS_MISSING", "Во введении формулируются от 5 до 7 задач."],
  ["SECTION_NUMBERING_SKIP SECTION_NUMBERING_DUPLICATES", "Номера разделов следуют по порядку и не повторяются."],
  ["FIGURE_NUMBERING TABLE_NUMBERING", "Номера подписей одного вида не повторяются."],
  ["LIST_MARKERS_ALLOWED", "Для перечислений используются тире или строчные буквы со скобкой. Цифровые маркеры используются в библиографии."],
  ["MANUAL_LISTS", "Для редактируемых перечней рекомендуются списки Word."],
  ["SEMICOLON_LIST_STYLE", "Пункты перечисления с точкой с запятой начинаются со строчной буквы, последний заканчивается точкой."],
  ["IMAGES_MISSING CHAPTER_2_SCREENSHOTS", "Результат разработки во второй главе иллюстрируется скриншотами."],
  ["TABLES_MISSING", "Наличие сравнительной таблицы сверяется с заданием."],
  ["TABLE_WIDTH TABLE_WIDTH_UNDETERMINED", "Таблица занимает рабочую ширину страницы своего раздела без отступа слева."],
  ["TOC_HEADINGS", "Названия, номера и порядок разделов в оглавлении совпадают с заголовками в тексте."],
  ["SUBSECTION_NUMBERING_SKIP FIGURE_NUMBERING_SKIP TABLE_NUMBERING_SKIP", "Нумерация внутри каждого уровня должна идти без пропусков."],
  ["TABLE_REFERENCE_BEFORE TABLE_REFERENCE_UNDETERMINED", "Ссылка на таблицу размещается до её названия и самой таблицы."],
  ["FIGURE_REFERENCE_BEFORE", "Ссылка на рисунок размещается в тексте до него."],
  ["FIRST_PERSON", "Для учебного текста рекомендуется нейтральное изложение."],
  ["DOUBLE_SPACES", "Слова в обычном тексте разделяются одним пробелом."],
  ["HYPHEN_AS_DASH MIXED_DASH_TYPES DASH_INSIDE_WORD", "Внутри сложного слова используется дефис, в предложении — тире с единообразным начертанием."],
  ["ENGLISH_WORDS_IN_QUOTES", "Уместность кавычек вокруг англоязычного термина проверяется по контексту."]
].flatMap(([rules, text]) => rules.split(" ").map(rule => [rule, text])));

function detectDocumentType(parsed, selected = "auto") {
  const title = parsed.paragraphs.filter(p => p.isTitlePage && p.text);
  const paragraphs = title.length ? title : parsed.paragraphs.filter(p => p.text).slice(0, 40);
  const text = normalizeDocumentTypeText(paragraphs.map(p => p.text).join(" "));
  let key = "unknown";
  if (/выпускн[а-яё]*\s+квалификационн[а-яё]*\s+работ[а-яё]*|(?:^|\s)вкр(?:\s|$)/iu.test(text)) key = "vkr";
  else if (/междисциплинарн[а-яё]*\s+(?:курсов[а-яё]*|проект)|(?:^|\s)мдп(?:\s|$)/iu.test(text)) key = "mdp";
  else if (/курсов(?:ая|ой)/iu.test(text)) {
    key = /разработк[аеиу]\s+(?:компьютерной\s+)?игры|(?:^|\s)рмп(?:\s|$)/iu.test(text) ? "rmp" : "course";
  } else if (/лабораторная/iu.test(text)) key = "lab";
  let source = title.length ? "title-page" : "opening-text";
  if (Object.hasOwn(PROFILES, selected)) { key = selected; source = "manual"; }
  const note = source === "manual" ? "Выбран вручную" : key === "unknown" ? "Тип работы не распознан"
    : source === "title-page" ? "Определён по титульному листу" : "Определён по началу документа";
  return { key, label: PROFILES[key].label, version: PROFILE_VERSION, source, note };
}

function normalizeDocumentTypeText(text) {
  return String(text || "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function getRuleDocumentTypes(rule) {
  return RULE_DOCUMENT_TYPES.get(rule) || [];
}

function ruleAppliesToDocumentType(documentTypes, currentType) {
  return !documentTypes.length || documentTypes.includes(currentType);
}

function formatRuleDocumentTypes(documentTypes) {
  return documentTypes.map(type => PROFILES[type]?.label || type).join(", ");
}

function issueCategory(rule) {
  if (/^(SOURCES_|CITATIONS_)/.test(rule)) return "Источники и ссылки";
  if (/^(TABLE|FIGURE|IMAGES_|CHAPTER_)/.test(rule)) return "Рисунки и таблицы";
  if (/^(TASKS_|REQUIRED_|SECTION_|SUBSECTION_|TOC_)/.test(rule)) return "Структура";
  if (/^(FIRST_PERSON|DOUBLE_SPACES|HYPHEN_|MIXED_DASH|DASH_|ENGLISH_)/.test(rule)) return "Язык и типографика";
  if (/^(DOCX_|FILE_)/.test(rule)) return "Файл";
  return "Оформление";
}

function requirementSource(rule, profile) {
  const thesis = thesisTypes.includes(profile);
  let clause;
  if (rule === "REQUIRED_SECTIONS") clause = "6";
  else if (thesis && rule.startsWith("TASKS_")) clause = "7.3";
  else if (thesis && /^(IMAGES_|CHAPTER_)/.test(rule)) clause = "9";
  else if (thesis && rule === "TABLES_MISSING") clause = "8.3";
  else if (thesis && rule === "FIRST_PERSON") clause = "12";
  else if (profile === "rmp" && rule === "FIRST_PERSON") clause = "13";
  else if (/^(SOURCES_|CITATIONS_)/.test(rule)) {
    if (profile === "rmp") clause = "12";
    else if (thesis) clause = rule.startsWith("CITATIONS_") ? "11.2" : "11";
  }
  if (clause) return "Спецификация · п. " + clause;
  if (rule === "TOC_HEADINGS") return "КГУ · п. 3.2";
  if (/^(PAGE_|TITLE_PAGE_|FONT_|TEXT_COLOR|LINE_SPACING)/.test(rule)) return "КГУ · п. 5.1";
  if (/^(SECTION_|SUBSECTION_|TITLE_TRAILING|CENTERED_UPPERCASE)/.test(rule)) return "КГУ · п. 5.2";
  if (/^(LIST_MARKERS|SEMICOLON_LIST)/.test(rule)) return "КГУ · п. 5.3";
  if (rule.startsWith("FIGURE_")) return "КГУ · п. 5.4";
  if (/^TABLE_(REFERENCE|NUMBERING)/.test(rule)) return "КГУ · п. 5.5";
  if (rule.startsWith("SOURCES_")) return "КГУ · п. 5.7";
  if (rule.startsWith("CITATIONS_")) return "КГУ · п. 5.8";
  return "Правило doc-check";
}
