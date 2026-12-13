function checkLayout(parsed, add) {
  if (!parsed.sections.length) return checkSectionLayout(null, add);
  parsed.sections.forEach((section, index) => checkSectionLayout(section, issue => add({
    ...issue,
    section: `Раздел Word ${index + 1}`,
    paragraphIndex: section.startParagraphIndex || null,
    message: `Раздел Word ${index + 1}. ${issue.message}`
  })));
}

function checkSectionLayout(firstSection, add) {
  if (!firstSection || !firstSection.margins) {
    add({
      severity: "critical",
      rule: "PAGE_MARGINS_MISSING",
      title: "Не найдены поля страницы",
      message: "В section properties нет данных о полях страницы.",
      recommendation: "Проверить разметку страницы в Word.",
      confidence: "high"
    });
    return;
  }

  const margins = firstSection.margins;
  const expected = [
    ["левое", "leftMm", 30],
    ["правое", "rightMm", 10],
    ["верхнее", "topMm", 20],
    ["нижнее", "bottomMm", 20]
  ];
  const bad = expected.filter(([, key, value]) => !near(margins[key], value, 1));
  if (bad.length) {
    add({
      severity: "critical",
      rule: "PAGE_MARGINS",
      title: "Поля страницы отличаются от правил КГУ",
      message: `Ожидается: левое 30 мм, правое 10 мм, верхнее 20 мм, нижнее 20 мм. Найдено: левое ${fmt(margins.leftMm)} мм, правое ${fmt(margins.rightMm)} мм, верхнее ${fmt(margins.topMm)} мм, нижнее ${fmt(margins.bottomMm)} мм.`,
      recommendation: "В Word открыть Макет -> Поля -> Настраиваемые поля и выставить требуемые значения."
    });
  } else {
    add({
      severity: "ok",
      rule: "PAGE_MARGINS",
      title: "Поля страницы соответствуют требованиям",
      message: "Левое 30 мм, правое 10 мм, верхнее и нижнее 20 мм.",
      recommendation: "Без действий."
    });
  }

  if (!firstSection.pageSize) {
    add({
      severity: "warning",
      rule: "PAGE_SIZE_MISSING",
      title: "Не найден формат страницы",
      message: "В section properties нет w:pgSz.",
      recommendation: "Проверить, что документ оформлен на листе A4."
    });
  } else {
    const w = firstSection.pageSize.widthMm;
    const h = firstSection.pageSize.heightMm;
    const isA4 = (near(w, 210, 3) && near(h, 297, 3)) || (near(w, 297, 3) && near(h, 210, 3));
    add({
      severity: isA4 ? "ok" : "critical",
      rule: "PAGE_SIZE_A4",
      title: isA4 ? "Формат страницы похож на A4" : "Формат страницы отличается от A4",
      message: `Найден размер примерно ${fmt(w)} x ${fmt(h)} мм.`,
      recommendation: isA4 ? "Без действий." : "Выбрать формат A4 в параметрах страницы."
    });
  }
}

function hasPageNumberField(paragraph) {
  const isPage = code => /^\s*PAGE(?:\s|\\|$)/i.test(code);
  const fields = [];
  for (const element of Array.from(paragraph.getElementsByTagNameNS(W_NS, "*"))) {
    if (element.localName === "fldSimple" && isPage(attr(element, "instr"))) return true;
    if (element.localName === "fldChar") {
      const type = attr(element, "fldCharType");
      if (type === "begin") fields.push("");
      if (type === "separate" && fields.length && isPage(fields.at(-1))) return true;
      if (type === "end" && isPage(fields.pop() || "")) return true;
    } else if (element.localName === "instrText" && fields.length) {
      fields[fields.length - 1] += element.textContent;
    }
  }
  return false;
}

function checkPageNumbering(parsed, add) {
  const requirement = "После титульного листа номер страницы должен находиться внизу по центру.";
  if (!parsed.sections.length) {
    add({ severity: "manual", rule: "PAGE_NUMBERING_UNDETERMINED", title: "Проверьте нумерацию страниц",
      requirement, message: "Параметры разделов Word не найдены.", recommendation: "Откройте нижние колонтитулы в Word." });
    return;
  }
  const splitEven = readToggleProp(firstDesc(parsed.xml.settings, "evenAndOddHeaders")) === true;
  const inherited = new Map();
  for (const section of parsed.sections) {
    for (const ref of section.footerRefs) inherited.set(ref.type, ref);
    if (parsed.sections.length > 1 && section.endParagraphIndex > 0 &&
        parsed.paragraphs[section.endParagraphIndex - 1]?.isTitlePage) continue;
    const checkFooter = (type, label) => {
      const footer = inherited.get(type);
      const location = `Раздел Word ${section.index}, ${label}.`;
      const base = { requirement, paragraphIndex: section.startParagraphIndex, section: `Раздел Word ${section.index}` };
      if (footer?.pageAlignments.length) {
        const centered = footer.pageAlignments.every(align => align === "center");
        add({ ...base, severity: centered ? "ok" : "manual", rule: "PAGE_NUMBERING_PRESENT",
          title: centered ? "Найден номер страницы по центру" : "Проверьте положение номера страницы",
          message: `${location} Обнаружено поле PAGE.`,
          recommendation: centered ? "Без действий." : "Проверьте положение абзаца с полем PAGE, включая табуляцию." });
      } else if (footer?.literalText) {
        add({ ...base, severity: "manual", rule: "PAGE_NUMBERING_LITERAL", title: "Число в колонтитуле требует проверки",
          message: `${location} Найдено число, поле PAGE отсутствует.`, fragment: footer.literalText,
          recommendation: "Проверьте назначение числа. Для автоматической нумерации вставьте поле номера страницы." });
      } else {
        add({ ...base, severity: type === "default" ? "critical" : "manual", rule: "PAGE_NUMBERING_MISSING",
          title: "Не найден номер страницы", message: `${location} Поле PAGE и числовой текст не найдены.`,
          recommendation: "Проверьте, где используется этот колонтитул, и при необходимости вставьте номер страницы." });
      }
    };
    checkFooter("default", splitEven ? "нижний колонтитул нечётных страниц" : "обычный нижний колонтитул");
    if (splitEven) checkFooter("even", "нижний колонтитул чётных страниц");
    if (section.index > 1 && section.titlePageDifferentFirst) checkFooter("first", "нижний колонтитул первой страницы раздела");
  }

  const first = parsed.sections[0];
  const firstFooter = first.footerRefs.find(f => f.type === "first");
  const titleRequirement = "На титульном листе номер страницы не печатается.";
  if (!first.titlePageDifferentFirst) {
    add({ severity: "warning", rule: "TITLE_PAGE_DIFFERENT_FIRST", title: "Проверьте колонтитул титульного листа",
      requirement: titleRequirement, message: "В первом разделе не включён особый колонтитул первой страницы.",
      recommendation: "Проверьте титульный лист в Word.", confidence: "medium" });
  } else if (firstFooter?.pageAlignments.length) {
    add({ severity: "critical", rule: "TITLE_PAGE_NUMBER", title: "На титульном листе найден номер страницы",
      requirement: titleRequirement, message: "В действующем колонтитуле первой страницы найдено поле PAGE.",
      recommendation: "Удалите номер из колонтитула титульного листа." });
  } else if (firstFooter?.literalText) {
    add({ severity: "manual", rule: "TITLE_PAGE_NUMBER_LITERAL", title: "Проверьте число на титульном листе",
      requirement: titleRequirement, message: "В колонтитуле титульного листа найден числовой текст.", fragment: firstFooter.literalText,
      recommendation: "Проверьте назначение числа в Word." });
  } else {
    add({ severity: "ok", rule: "TITLE_PAGE_NUMBER_ABSENT", title: "Номер на титульном листе не обнаружен",
      requirement: titleRequirement, message: "В особом нижнем колонтитуле первой страницы номер не найден.", recommendation: "Без действий." });
  }
}
