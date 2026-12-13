function requireSample(add, counts) {
  return issue => {
    if (issue.severity === "ok" && counts[issue.rule] === 0) {
      const topic = {
        FONT_FAMILY: "Гарнитура шрифта", INLINE_BOLD_TEXT: "Полужирный текст", UNDERLINED_TEXT: "Подчёркивание",
        ITALIC_TEXT: "Курсив", TEXT_COLOR_BLACK: "Цвет текста", LINE_SPACING: "Межстрочный интервал",
        FIRST_LINE_INDENT: "Отступ первой строки", TEXT_ALIGNMENT: "Выравнивание", FIRST_PERSON: "Первое лицо",
        PARAGRAPH_SPACING_ZERO: "Интервалы между абзацами"
      };
      add({ ...issue, severity: "insufficient", confidence: "low",
        title: (topic[issue.rule] || "Проверка") + " — недостаточно данных",
        message: "Подходящих для этого правила фрагментов в документе не найдено.",
        recommendation: "Убедитесь, что нужный текст распознан, или проверьте его в Word." });
    } else add(issue);
  };
}

function checkTypography(parsed, emit) {
  const allRuns = parsed.paragraphs
    .flatMap(p => p.runs.map((r, runIndex) => ({ p, r, runIndex })))
    .filter(({ r }) => r.text.trim().length > 0);
  const mainRuns = parsed.paragraphs
    .filter(isMainTextParagraph)
    .flatMap(p => p.runs.map((r, runIndex) => ({ p, r, runIndex })))
    .filter(({ r }) => r.text.trim().length > 1);
  const fontSizeRuns = parsed.paragraphs
    .filter(isFontSizeCheckParagraph)
    .flatMap(p => p.runs.map((r, runIndex) => ({ p, r, runIndex })))
    .filter(({ r }) => r.text.trim().length > 1);

  const add = requireSample(emit, {
    FONT_FAMILY: mainRuns.length, INLINE_BOLD_TEXT: mainRuns.length, UNDERLINED_TEXT: mainRuns.length,
    ITALIC_TEXT: mainRuns.length, TEXT_COLOR_BLACK: allRuns.length
  });
  const badFonts = mainRuns.filter(({ r }) => {
    const fonts = r.props.fontFamilies || (r.props.font ? [r.props.font] : []);
    return fonts.some(font => !/^times new roman$/i.test(font) && !/symbol|wingdings|cambria math/i.test(font));
  });
  const missingFonts = mainRuns.filter(({ r }) => !r.props.font || r.props.fontUnknown);
  const missingSizes = fontSizeRuns.filter(({ r }) => !isReliableFontSizeForCheck(r));
  const badSizes = fontSizeRuns.filter(({ p, r }) => {
    const size = r.props.sizePt;
    return isReliableFontSizeForCheck(r) && size !== undefined && !isAllowedFontSizeForParagraph(p, size);
  });
  const boldRuns = mainRuns.filter(({ p, r }) => r.props.bold === true && !isInlineBoldAllowedParagraph(p));
  const underlineRuns = mainRuns.filter(item => item.r.props.underline === true && !isUnderlineIntentionalWithUnderscore(item));
  const italicRuns = mainRuns.filter(({ r }) => r.props.italic === true);
  const coloredRuns = allRuns.filter(({ r }) => !isAllowedTextColor(r.props.color));

  if (badFonts.length) {
    add({
      severity: "critical",
      rule: "FONT_FAMILY",
      title: "В основном тексте найден шрифт не Times New Roman",
      message: `Фрагментов с другим шрифтом: ${badFonts.length}.`,
      fragment: sampleFragments(badFonts, item => `${item.r.text.trim()} [${item.r.props.font}]`),
      paragraphIndex: badFonts[0].p.index,
      examples: paragraphExamples(badFonts, item => item.r.text),
      section: badFonts[0].p.section,
      recommendation: "Выделить основной текст и применить Times New Roman.",
      confidence: "high"
    });
  } else if (missingFonts.length) {
    add({
      severity: "manual",
      rule: "FONT_FAMILY_INHERITED",
      title: "Шрифт части текста не удалось определить",
      message: "Часть значений не разрешена после обработки стилей или задана через тему Word. Соответствие этих фрагментов не проверено.",
      recommendation: "Если визуально шрифт отличается, очистить форматирование и применить стиль основного текста.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "FONT_FAMILY",
      title: "Основной текст набран Times New Roman",
      message: "Явных отклонений по гарнитуре в основном тексте не найдено.",
      recommendation: "Без действий."
    });
  }

  if (badSizes.length) {
    add({
      severity: "info",
      rule: "FONT_SIZE",
      title: "Найден размер шрифта вне допустимых значений",
      message: `Фрагментов с недопустимым размером: ${badSizes.length}.`,
      fragment: sampleFragments(badSizes, formatFontSizeFragment),
      paragraphIndex: badSizes[0].p.index,
      examples: paragraphExamples(badSizes, item => item.r.text),
      section: badSizes[0].p.section,
      recommendation: "Для основного текста установить размер 14 пт. В таблицах допустим размер 12 или 14 пт.",
      confidence: "high"
    });
  } else if (missingSizes.length || !fontSizeRuns.length) {
    add({
      severity: "manual", rule: "FONT_SIZE_UNDETERMINED",
      title: "Размер части текста не удалось проверить",
      message: `Фрагментов с неопределённым размером: ${missingSizes.length}. Проверяемых фрагментов: ${fontSizeRuns.length - missingSizes.length}.`,
      recommendation: "Проверить размер текста в Word.", confidence: "low"
    });
  } else {
    add({
      severity: "ok",
      rule: "FONT_SIZE",
      title: "Размер основного текста и таблиц допустимый",
      message: "Отклонений по размеру основного текста и текста в таблицах не найдено.",
      recommendation: "Без действий."
    });
  }

  if (coloredRuns.length) {
    add({
      severity: "warning",
      rule: "TEXT_COLOR_BLACK",
      title: "В тексте есть цвет, отличный от черного",
      message: `Фрагментов с явно заданным цветом не черного цвета: ${coloredRuns.length}.`,
      fragment: sampleFragments(coloredRuns, item => `${item.r.text.trim()} [цвет=${formatRunColor(item.r.props.color)}]`),
      paragraphIndex: coloredRuns[0].p.index,
      section: coloredRuns[0].p.section,
      examples: coloredRuns.slice(0, 12).map(item => ({
        paragraphIndex: item.p.index,
        section: item.p.section,
        snippet: `${item.r.text.trim()} [цвет=${formatRunColor(item.r.props.color)}]`,
        anchorConfidence: "explicit"
      })),
      recommendation: "Установить для текста автоматический или черный цвет шрифта.",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "TEXT_COLOR_BLACK",
      title: "Цветной текст не обнаружен",
      message: "Явно заданных цветов текста, отличных от черного, не найдено.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (boldRuns.length) {
    add({
      severity: "warning",
      rule: "INLINE_BOLD_TEXT",
      title: "В обычном тексте есть полужирные фрагменты",
      message: `Полужирных фрагментов в обычном тексте: ${boldRuns.length}. Отдельные слова и символы не должны выделяться полужирным. Заголовки и центрированные строки заглавными буквами игнорируются.`,
      fragment: sampleFragments(boldRuns, item => `${item.r.text.trim()} [абзац: ${shorten(item.p.text, 120)}]`),
      paragraphIndex: boldRuns[0].p.index,
      examples: paragraphExamples(boldRuns, item => item.r.text),
      section: boldRuns[0].p.section,
      recommendation: "Убрать полужирное начертание у отдельных слов и символов в обычном тексте. Полужирный оставить только там, где он требуется правилами оформления.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "INLINE_BOLD_TEXT",
      title: "Полужирные фрагменты в обычном тексте не обнаружены",
      message: "Обычный текст не содержит отдельных слов или символов с полужирным начертанием.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (underlineRuns.length) {
    add({
      severity: "warning",
      rule: "UNDERLINED_TEXT",
      title: "В обычном тексте есть подчёркнутые фрагменты",
      message: `Подчёркнутых фрагментов без соседнего символа «_»: ${underlineRuns.length}. Подчёркивание в обычном тексте не допускается.`,
      fragment: sampleFragments(underlineRuns, item => `${item.r.text.trim()} [абзац: ${shorten(item.p.text, 120)}]`),
      paragraphIndex: underlineRuns[0].p.index,
      examples: paragraphExamples(underlineRuns, item => item.r.text),
      section: underlineRuns[0].p.section,
      recommendation: "Убрать подчёркивание. Если подчёркивание используется как специальное оформление с символами «_», убедиться, что рядом с фрагментом есть подчёркивания.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "UNDERLINED_TEXT",
      title: "Подчёркнутый обычный текст не обнаружен",
      message: "Подчёркнутых фрагментов без соседних символов «_» в обычном тексте не найдено.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (italicRuns.length) {
    add({
      severity: "warning",
      rule: "ITALIC_TEXT",
      title: "В обычном тексте есть курсив",
      message: `Фрагментов курсивом в обычном тексте: ${italicRuns.length}. Наклонный текст не допускается.`,
      fragment: sampleFragments(italicRuns, item => `${item.r.text.trim()} [абзац: ${shorten(item.p.text, 120)}]`),
      paragraphIndex: italicRuns[0].p.index,
      examples: paragraphExamples(italicRuns, item => item.r.text),
      section: italicRuns[0].p.section,
      recommendation: "Убрать курсивное начертание в обычном тексте.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "ITALIC_TEXT",
      title: "Курсив в обычном тексте не обнаружен",
      message: "Фрагментов с наклонным начертанием в обычном тексте не найдено.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }
}

function checkParagraphFormatting(parsed, emit) {
  const main = parsed.paragraphs.filter(isMainTextParagraph);
  const allContentParagraphs = parsed.paragraphs.filter(p => p.text || p.images);
  const badLine = main.filter(p => p.props.line && !isOneAndHalf(p.props));
  const missingLine = main.filter(p => !p.props.line);
  const badIndent = main.filter(p => p.text.length > 80 && Number.isFinite(p.props.firstLineMm) && !near(p.props.firstLineMm, 12.5, 1.5));
  const missingIndent = main.filter(p => p.text.length > 80 && p.props.firstLineMm === undefined && !p.hasNumbering && !isLikelyCenteredTableSubtitle(p));
  const alignCandidates = parsed.paragraphs.filter(isJustifyAlignmentCheckCandidate);
  const badAlign = alignCandidates.filter(p => p.props.align !== null && p.props.align !== "both");
  const unknownAlign = alignCandidates.filter(p => p.props.align === null);
  const unknownParagraphSpacing = allContentParagraphs.filter(p => !isParagraphSpacingKnown(p.props));
  const badParagraphSpacing = allContentParagraphs.filter(p => isParagraphSpacingKnown(p.props) && !hasZeroParagraphSpacing(p.props));
  const figureCaptions = parsed.paragraphs.filter(p => isCaption(p, "figure"));
  const badFigureCaptionNames = figureCaptions.filter(p => !isValidFigureCaptionText(p.text));
  const badFigureCaptionFormatting = figureCaptions.filter(p => !isCenteredAlignment(p.props.align) || hasParagraphFirstLineIndent(p.props));
  const titleTrailingDots = allContentParagraphs.filter(hasForbiddenTitleTrailingDot);
  const centeredWithIndent = allContentParagraphs.filter(p =>
    p.role !== "figureCaption" && isCenteredAlignment(p.props.align) && hasParagraphFirstLineIndent(p.props)
  );
  const uppercaseCenteredPlain = allContentParagraphs.filter(p =>
    isLikelyCenteredUppercaseHeading(p) && !isParagraphBold(p)
  );

  const add = requireSample(emit, {
    LINE_SPACING: main.length, TEXT_ALIGNMENT: alignCandidates.length,
    FIRST_LINE_INDENT: main.filter(p => p.text.length > 80 && Number.isFinite(p.props.firstLineMm)).length,
    PARAGRAPH_SPACING_ZERO: allContentParagraphs.length
  });

  if (badLine.length) {
    add({
      severity: "warning",
      rule: "LINE_SPACING",
      title: "Межстрочный интервал основного текста отличается от 1,5",
      message: `Абзацев с другим интервалом: ${badLine.length}.`,
      fragment: sampleFragments(badLine, p => `${p.text} [line=${p.props.line}, rule=${p.props.lineRule || ""}]`),
      paragraphIndex: badLine[0].index,
      examples: paragraphExamples(badLine),
      section: badLine[0].section,
      recommendation: "Для основного текста установить полуторный межстрочный интервал.",
      confidence: "high"
    });
  } else if (missingLine.length > main.length * 0.6) {
    add({
      severity: "manual",
      rule: "LINE_SPACING_INHERITED",
      title: "Интервал в основном тексте в основном задан наследованием",
      message: "В XML мало прямых значений межстрочного интервала; возможно они заданы стилями или шаблоном.",
      recommendation: "Проверить стиль основного текста в Word.",
      confidence: "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "LINE_SPACING",
      title: "Явных отклонений межстрочного интервала не найдено",
      message: "Основной текст выглядит настроенным на полуторный интервал.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (badParagraphSpacing.length) {
    add({
      severity: "warning",
      rule: "PARAGRAPH_SPACING_ZERO",
      title: "Найдены интервалы до или после абзаца",
      message: `Абзацев с ненулевым интервалом до/после: ${badParagraphSpacing.length}. Требование применяется ко всему документу: интервал до и после любого абзаца должен быть 0 пт.`,
      fragment: sampleFragments(badParagraphSpacing, p => `${p.text || "[объект без текста]"} [до=${formatParagraphSpacing(p.props, "before")}, после=${formatParagraphSpacing(p.props, "after")}]`),
      paragraphIndex: badParagraphSpacing[0].index,
      examples: paragraphExamples(badParagraphSpacing),
      section: badParagraphSpacing[0].section,
      recommendation: "В настройках абзаца установить «Интервал перед: 0 пт» и «Интервал после: 0 пт».",
      confidence: "high"
    });
  } else if (unknownParagraphSpacing.length) {
    add({
      severity: "manual", rule: "PARAGRAPH_SPACING_UNDETERMINED",
      title: "Интервалы части абзацев не удалось проверить",
      message: `Абзацев с неопределёнными интервалами: ${unknownParagraphSpacing.length}.`,
      examples: paragraphExamples(unknownParagraphSpacing),
      recommendation: "Проверить интервалы перед и после абзацев в Word.", confidence: "low"
    });
  } else {
    add({
      severity: "ok",
      rule: "PARAGRAPH_SPACING_ZERO",
      title: "Интервалы до и после абзаца равны 0",
      message: "Во всём документе не найдено ненулевых интервалов перед или после абзаца.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (badIndent.length || missingIndent.length) {
    const first = badIndent[0] || missingIndent[0];
    add({
      severity: "warning",
      rule: "FIRST_LINE_INDENT",
      title: "Абзацный отступ требует проверки",
      message: `Отклонений по явному отступу: ${badIndent.length}; абзацев без явного отступа: ${missingIndent.length}. Требование правил: 1,25 см.`,
      fragment: sampleFragments([first], p => `${p.text} [отступ=${p.props.firstLineMm === undefined ? "не указан" : fmt(p.props.firstLineMm) + " мм"}]`),
      paragraphIndex: first.index,
      examples: paragraphExamples([...badIndent, ...missingIndent]),
      section: first.section,
      recommendation: "Убедиться, что для основного текста задан отступ первой строки 1,25 см.",
      confidence: badIndent.length ? "high" : "medium"
    });
  } else {
    add({
      severity: "ok",
      rule: "FIRST_LINE_INDENT",
      title: "Абзацный отступ основного текста выглядит корректно",
      message: "Явных отклонений от 1,25 см не найдено.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (centeredWithIndent.length) {
    add({
      severity: "warning",
      rule: "CENTERED_TEXT_NO_INDENT",
      title: "У центрированного текста есть абзацный отступ",
      message: `Абзацев с выравниванием по центру и отступом первой строки: ${centeredWithIndent.length}. Отступ визуально смещает центрированный текст.`,
      fragment: sampleFragments(centeredWithIndent, p => `${p.text || "[объект без текста]"} [отступ=${formatFirstLineIndent(p.props)}]`),
      paragraphIndex: centeredWithIndent[0].index,
      examples: paragraphExamples(centeredWithIndent),
      section: centeredWithIndent[0].section,
      recommendation: "Для центрированных абзацев убрать отступ первой строки.",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "CENTERED_TEXT_NO_INDENT",
      title: "У центрированного текста нет абзацного отступа",
      message: "Центрированные абзацы с отступом первой строки не найдены.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (uppercaseCenteredPlain.length) {
    add({
      severity: "info",
      rule: "CENTERED_UPPERCASE_HEADING_BOLD",
      title: "Центрированный текст заглавными буквами не полужирный",
      message: `Найдено вероятных заголовков без полужирного начертания: ${uppercaseCenteredPlain.length}. Если центрированная строка полностью набрана заглавными буквами, вероятно, это заголовок.`,
      fragment: sampleFragments(uppercaseCenteredPlain, p => p.text),
      paragraphIndex: uppercaseCenteredPlain[0].index,
      section: uppercaseCenteredPlain[0].section,
      recommendation: "Проверить эти строки вручную. Если это заголовки, сделать их полужирными.",
      confidence: "medium"
    });
  }

  if (badAlign.length) {
    add({
      severity: "warning",
      rule: "TEXT_ALIGNMENT",
      title: "Обычный текст не выровнен по ширине",
      message: `Абзацев без выравнивания по ширине: ${badAlign.length}. Проверка не применяется к титульному листу, оглавлению, заголовкам и подписям рисунков/таблиц.`,
      fragment: sampleFragments(badAlign, p => `${p.text} [align=${formatAlignment(p.props.align)}]`),
      paragraphIndex: badAlign[0].index,
      examples: paragraphExamples(badAlign),
      section: badAlign[0].section,
      recommendation: "Для обычного текста установить выравнивание по ширине.",
      confidence: "medium"
    });
  } else if (unknownAlign.length) {
    add({ severity: "manual", rule: "TEXT_ALIGNMENT", title: "Выравнивание части абзацев не определено",
      message: "Стиль абзаца не удалось разрешить полностью.", examples: paragraphExamples(unknownAlign),
      recommendation: "Проверьте выравнивание в Word." });
  } else {
    add({
      severity: "ok",
      rule: "TEXT_ALIGNMENT",
      title: "Обычный текст выровнен по ширине",
      message: "Проверенные абзацы выровнены по ширине.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (badFigureCaptionNames.length) {
    add({
      severity: "warning",
      rule: "FIGURE_CAPTION_LABEL",
      title: "Неверный формат подписи рисунка",
      message: `Подписей рисунков с неверным форматом: ${badFigureCaptionNames.length}. Требуется формат «Рис. 1. Название рисунка» или «Рис. 1.1. Название рисунка»: пробел после «Рис.» и точки после цифр.`,
      fragment: sampleFragments(badFigureCaptionNames, p => `${p.text} [${figureCaptionFormatReason(p.text)}]`),
      paragraphIndex: badFigureCaptionNames[0].index,
      examples: paragraphExamples(badFigureCaptionNames),
      section: badFigureCaptionNames[0].section,
      recommendation: "Оформить подпись по шаблону «Рис. 1. Название рисунка» или «Рис. 1.1. Название рисунка».",
      confidence: "high"
    });
  } else if (figureCaptions.length) {
    add({
      severity: "ok",
      rule: "FIGURE_CAPTION_LABEL",
      title: "Подписи рисунков оформлены в нужном формате",
      message: "Подписи рисунков соответствуют шаблону «Рис. 1. Название рисунка» или «Рис. 1.1. Название рисунка».",
      recommendation: "Без действий.",
      confidence: "high"
    });
  }

  if (badFigureCaptionFormatting.length) {
    add({
      severity: "warning",
      rule: "FIGURE_CAPTION_FORMATTING",
      title: "Подписи рисунков должны быть по центру без абзацного отступа",
      message: `Подписей рисунков с неверным выравниванием или отступом: ${badFigureCaptionFormatting.length}. Абзацный отступ визуально смещает подпись относительно центра.`,
      fragment: sampleFragments(badFigureCaptionFormatting, p => `${p.text} [align=${formatAlignment(p.props.align)}, отступ=${formatFirstLineIndent(p.props)}]`),
      paragraphIndex: badFigureCaptionFormatting[0].index,
      examples: paragraphExamples(badFigureCaptionFormatting),
      section: badFigureCaptionFormatting[0].section,
      recommendation: "Для подписи рисунка установить выравнивание по центру и убрать отступ первой строки.",
      confidence: "medium"
    });
  } else if (figureCaptions.length) {
    add({
      severity: "ok",
      rule: "FIGURE_CAPTION_FORMATTING",
      title: "Подписи рисунков выровнены по центру без абзацного отступа",
      message: "Подписей рисунков с дополнительным отступом или другим выравниванием не найдено.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }

  if (titleTrailingDots.length) {
    add({
      severity: "warning",
      rule: "TITLE_TRAILING_DOT",
      title: "В конце заголовка или подписи стоит точка",
      message: `Заголовков глав/параграфов или подписей рисунков с точкой в конце: ${titleTrailingDots.length}. В обычных абзацах точка нужна, но в конце заголовков и подписей рисунков она не ставится.`,
      fragment: sampleFragments(titleTrailingDots, p => p.text),
      paragraphIndex: titleTrailingDots[0].index,
      section: titleTrailingDots[0].section,
      examples: titleTrailingDots.slice(0, 12).map(p => ({
        paragraphIndex: p.index,
        section: p.section,
        snippet: p.text,
        anchorConfidence: "explicit"
      })),
      recommendation: "Убрать точку в конце заголовка главы/параграфа или подписи рисунка.",
      confidence: "high"
    });
  } else {
    add({
      severity: "ok",
      rule: "TITLE_TRAILING_DOT",
      title: "Точки в конце заголовков и подписей не обнаружены",
      message: "В заголовках глав/параграфов и подписях рисунков точки в конце не найдены.",
      recommendation: "Без действий.",
      confidence: "medium"
    });
  }
}

function isMainTextParagraph(p) {
  if (!p.text || p.text.length < 2) return false;
  if (p.isTitlePage || p.isToc || p.inTable) return false;
  if (["heading", "section", "figureCaption", "tableCaption", "tableSubtitle", "tableText"].includes(p.role)) return false;
  if (/^(таблица|рис\.?|рисунок|приложение)(?:\s|$)/iu.test(p.text)) return false;
  return true;
}

function isFontSizeCheckParagraph(p) {
  return isMainTextParagraph(p) || isTableTextParagraph(p);
}

function isTableTextParagraph(p) {
  if (!p || !p.text || p.text.length < 2) return false;
  if (p.isTitlePage || p.isToc) return false;
  return p.inTable || p.role === "tableText";
}

function isAllowedFontSizeForParagraph(p, size) {
  if (isTableTextParagraph(p)) return near(size, 14, 0.15) || near(size, 12, 0.15);
  return near(size, 14, 0.15);
}

function formatFontSizeFragment(item) {
  const tableSuffix = isTableTextParagraph(item.p) ? ", таблица" : "";
  return `${item.r.text.trim()} [${fmt(item.r.props.sizePt)} пт${tableSuffix}]`;
}

function isReliableFontSizeForCheck(run) {
  return Number.isFinite(run && run.props && run.props.sizePt);
}

function isJustifyAlignmentCheckCandidate(p) {
  if (!p.text || !p.text.trim()) return false;
  if (p.isTitlePage || p.isToc || isLikelyCenteredUppercaseHeading(p)) return false;
  if (p.inTable) return false;
  if (["heading", "section", "figureCaption", "tableCaption", "tableSubtitle"].includes(p.role)) return false;
  return true;
}

function isCenteredAlignment(value) {
  return value === "center";
}

function hasParagraphFirstLineIndent(props) {
  return Number.isFinite(props.firstLineMm) && !near(props.firstLineMm, 0, 0.5);
}

function formatAlignment(value) {
  return value || "не указано, по умолчанию влево";
}

function formatFirstLineIndent(props) {
  return props.firstLineMm === undefined ? "не указан" : `${fmt(props.firstLineMm)} мм`;
}

function isValidFigureCaptionText(text) {
  const caption = normalizeCaptionText(text);
  return /^рис\. \d+(?:\.\d+)?\. \S.*$/i.test(caption);
}

function figureCaptionFormatReason(text) {
  const caption = normalizeCaptionText(text);
  if (/^рисунок(?:\s|$)/iu.test(caption)) return "нужно «Рис.», а не «Рисунок»";
  if (!/^рис\./i.test(caption)) return "подпись должна начинаться с «Рис.»";
  if (!/^рис\. /i.test(caption)) return "после «Рис.» нужен пробел";
  if (!/^рис\. \d+(?:\.\d+)?\./i.test(caption)) return "после номера рисунка нужна точка: «Рис. 1.» или «Рис. 1.1.»";
  if (!/^рис\. \d+(?:\.\d+)?\. \S/i.test(caption)) return "после точки номера нужен пробел и название";
  return "ожидается формат «Рис. 1. Название рисунка» или «Рис. 1.1. Название рисунка»";
}

function normalizeCaptionText(text) {
  return String(text || "").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
}

function hasForbiddenTitleTrailingDot(p) {
  if (!p || !p.text || p.isTitlePage || p.isToc || p.inTable) return false;
  if (p.role === "figureCaption" || p.role === "section") return /\.$/.test(normalizeCaptionText(p.text));
  if (p.role !== "heading" || !isLikelyHeadingForTrailingDotCheck(p)) return false;
  return /\.$/.test(normalizeCaptionText(p.text));
}

function isLikelyHeadingForTrailingDotCheck(p) {
  const style = `${p.styleName || ""} ${p.styleId || ""}`;
  if (/heading|заголовок/i.test(style)) return true;
  return !p.hasNumbering && /^\d+(?:\.\d+)*\.?\s+\S/.test(normalizeCaptionText(p.text));
}

function isLikelyCenteredUppercaseHeading(p) {
  if (!isCenteredUppercaseText(p)) return false;
  if (p.isTitlePage) return false;
  if (p.inTable || p.role === "figureCaption" || p.role === "tableCaption") return false;
  return true;
}

function isLikelyCenteredTableSubtitle(p) {
  if (!p.text || !isCenteredAlignment(p.props.align)) return false;
  if (p.inTable || p.role === "figureCaption" || p.role === "tableCaption") return false;
  if (isCenteredUppercaseText(p)) return false;
  return /^[\s"«(]*[A-Z\u0410-\u042F\u0401]/u.test(p.text);
}

function isParagraphBold(p) {
  const textRuns = p.runs.filter(run => run.text && run.text.trim());
  if (!textRuns.length) return false;
  return textRuns.every(run => run.props.bold === true);
}

function isInlineBoldAllowedParagraph(p) {
  return ["heading", "section"].includes(p.role) || isCenteredUppercaseText(p);
}

function isCenteredUppercaseText(p) {
  if (!p.text || !isCenteredAlignment(p.props.align)) return false;
  const letters = (p.text.match(/[А-Яа-яЁёA-Za-z]/g) || []).join("");
  if (letters.length < 4) return false;
  return letters === letters.toUpperCase() && /[А-ЯЁA-Z]/.test(letters);
}

function isUnderlineIntentionalWithUnderscore(item) {
  const run = item.r;
  if (/_/.test(run.text || "")) return true;
  const prev = item.p.runs[item.runIndex - 1];
  const next = item.p.runs[item.runIndex + 1];
  const around = `${prev ? prev.text.slice(-3) : ""}${run.text || ""}${next ? next.text.slice(0, 3) : ""}`;
  return /_/.test(around);
}

function isAllowedTextColor(color) {
  const normalized = normalizeRunColor(color);
  return !normalized || normalized === "auto" || normalized === "black" || normalized === "000000";
}

function normalizeRunColor(color) {
  const value = String(color || "").trim().replace(/^#/, "").toLowerCase();
  if (/^[0-9a-f]{3}$/.test(value)) {
    return value.split("").map(ch => ch + ch).join("");
  }
  return value;
}

function formatRunColor(color) {
  const normalized = normalizeRunColor(color);
  if (!normalized) return "не указан";
  if (normalized === "auto") return "auto";
  return normalized.startsWith("#") ? normalized : `#${normalized}`;
}

function isOneAndHalf(props) {
  return (props.lineRule === "auto" || props.lineRule === undefined) && near(props.line, 360, 10);
}

function isZeroParagraphSpacing(value) {
  return value === undefined || (value !== null && near(Number(value), 0, 0.05));
}

function isParagraphSpacingKnown(props) {
  return ["beforePt", "afterPt", "beforeLines", "afterLines", "beforeAutoSpacing", "afterAutoSpacing"].every(key => props[key] !== null);
}

function hasZeroParagraphSpacing(props) {
  return isZeroParagraphSpacing(props.beforeLines === undefined ? props.beforePt : props.beforeLines)
    && isZeroParagraphSpacing(props.afterLines === undefined ? props.afterPt : props.afterLines)
    && !isAutoParagraphSpacing(props.beforeAutoSpacing)
    && !isAutoParagraphSpacing(props.afterAutoSpacing);
}

function isAutoParagraphSpacing(value) {
  return value === "1" || value === "true" || value === "on";
}

function formatParagraphSpacing(props, side) {
  const auto = side === "before" ? props.beforeAutoSpacing : props.afterAutoSpacing;
  const value = side === "before" ? props.beforePt : props.afterPt;
  const lines = props[`${side}Lines`];
  if (isAutoParagraphSpacing(auto)) return "авто";
  if (lines !== undefined) return `${fmt(lines / 100)} строки`;
  return `${fmt(value || 0)} пт`;
}
