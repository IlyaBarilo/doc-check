function analyzeDocument(parsed, file, selectedProfile = "auto") {
  const issues = [];
  const documentType = detectDocumentType(parsed, selectedProfile);
  parsed.documentType = documentType;
  const add = issue => {
    const documentTypes = getRuleDocumentTypes(issue.rule);
    if (!ruleAppliesToDocumentType(documentTypes, documentType.key)) return;
    issues.push({
      id: `${issue.rule}-${issues.length + 1}`,
      category: issueCategory(issue.rule),
      source: requirementSource(issue.rule, documentType.key),
      review: "",
      confidence: issue.confidence || "high",
      requirement: RULE_REQUIREMENTS.get(issue.rule) || "",
      documentTypes,
      documentTypeLabels: formatRuleDocumentTypes(documentTypes),
      fragment: issue.fragment || "",
      paragraphIndex: issue.paragraphIndex || null,
      section: issue.section || "",
      ...issue
    });
  };

  addDocumentBasics(parsed, file, add);
  checkLayout(parsed, add);
  checkPageNumbering(parsed, add);
  checkTypography(parsed, add);
  checkParagraphFormatting(parsed, add);
  checkTextSpacingAndDashes(parsed, add);
  checkStructure(parsed, add);
  checkContents(parsed, add);
  checkReferencesAndSources(parsed, add);
  checkNumbering(parsed, add);
  checkLists(parsed, add);
  checkImagesAndTables(parsed, add);
  checkAcademicStyle(parsed, add);
  attachIssueAnchors(parsed, issues);

  const counts = countIssues(issues);
  const okCount = issues.filter(i => i.severity === "ok").length;
  const facts = collectFacts(parsed, file);

  return {
    file: {
      name: file.name,
      size: file.size,
      checkedAt: new Date().toISOString()
    },
    documentType,
    counts,
    okCount,
    facts,
    issues,
    aiMarkdown: null,
    aiFormattingMarkdown: null
  };
}

function attachIssueAnchors(parsed, issues) {
  const paragraphByIndex = new Map(parsed.paragraphs.map(p => [p.index, p]));
  const paragraphByAnchor = new Map(parsed.paragraphs.map(p => [p.anchorId, p]));
  issues.forEach(issue => {
    const examples = findIssueExamples(issue, paragraphByIndex, paragraphByAnchor);
    issue.examples = examples;
    if (!examples.length) return;

    const first = examples[0];
    issue.anchorId = first.anchorId;
    issue.paragraphIndex = first.paragraphIndex;
    if (!issue.section) issue.section = first.section || "";
  });
}

function findIssueExamples(issue, paragraphByIndex, paragraphByAnchor) {
  if (!issue || issue.severity === "ok") return [];

  const examples = [];
  const seen = new Set();
  if (Array.isArray(issue.examples)) {
    issue.examples.forEach(example => {
      const paragraph = findParagraphForExactExample(example, paragraphByIndex, paragraphByAnchor);
      if (!paragraph) return;
      addIssueExample(examples, seen, issue, paragraph, example.snippet || paragraph.text || "", example.anchorConfidence || "explicit");
    });
    if (examples.length) return examples;
  }

  const snippets = issueFragmentSnippets(issue.fragment);
  const currentIndex = Number(issue.paragraphIndex);
  const currentParagraph = currentIndex ? paragraphByIndex.get(currentIndex) : null;
  if (currentParagraph && !examples.length) {
    addIssueExample(examples, seen, issue, currentParagraph, snippets[0] || "", "explicit");
  }

  return examples;
}

function findParagraphForExactExample(example, paragraphByIndex, paragraphByAnchor) {
  if (!example) return null;
  const anchorId = String(example.anchorId || "");
  if (anchorId && paragraphByAnchor.has(anchorId)) return paragraphByAnchor.get(anchorId);
  const index = Number(example.paragraphIndex);
  return Number.isFinite(index) ? paragraphByIndex.get(index) || null : null;
}

function addIssueExample(examples, seen, issue, paragraph, snippet, anchorConfidence) {
  const cleanSnippet = cleanIssueSnippet(snippet);
  const key = `${paragraph.anchorId || paragraph.index}:${normalizeIssueSearchText(cleanSnippet).slice(0, 120) || examples.length}`;
  if (seen.has(key)) return;
  seen.add(key);
  examples.push({
    index: examples.length,
    anchorId: paragraph.anchorId || `p-${paragraph.index}`,
    paragraphIndex: paragraph.index,
    section: paragraph.section || issue.section || "",
    snippet: cleanSnippet,
    anchorConfidence: "explicit"
  });
}

function issueFragmentSnippets(fragment) {
  return String(fragment || "")
    .split(/\n+/)
    .map(cleanIssueSnippet)
    .filter(text => text.length >= 4)
    .slice(0, 8);
}

function cleanIssueSnippet(text) {
  return String(text || "")
    .replace(/^•\s*/, "")
    .replace(/\[[^\]]+\]/g, " ")
    .replace(/\s+/g, " ")
    .replace(/…/g, " ")
    .trim();
}

function normalizeIssueSearchText(text) {
  return String(text || "")
    .replace(/\u00a0/g, " ")
    .replace(/\[[^\]]+\]/g, " ")
    .replace(/[•…]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function addDocumentBasics(parsed, file, add) {
  add({
    severity: "ok",
    rule: "DOCX_READABLE",
    title: "DOCX успешно разобран",
    message: `Прочитано XML-файлов: ${Object.keys(parsed.xmlText).filter(k => parsed.xmlText[k]).length}; абзацев: ${parsed.paragraphs.length}.`,
    recommendation: "Можно использовать отчёт и XML для дальнейшего анализа."
  });

  if (file.size > 45 * 1024 * 1024) {
    add({
      severity: "info",
      rule: "FILE_SIZE",
      title: "Очень большой файл",
      message: "Большой объём часто связан с несжатыми изображениями и затрудняет проверку и отправку.",
      recommendation: "Использовать кнопки «Сжать DOCX...» и передавать облегчённую копию для проверки.",
      confidence: "medium"
    });
  }
}

function collectFacts(parsed, file) {
  const sourceCount = parsed.bibliography.items.length;
  return {
    fileName: file.name,
    fileSize: formatBytes(file.size),
    documentType: parsed.documentType ? parsed.documentType.label : "",
    documentTypeKey: parsed.documentType ? parsed.documentType.key : "unknown",
    paragraphs: parsed.paragraphs.length,
    textParagraphs: parsed.paragraphs.filter(p => p.text).length,
    runs: parsed.paragraphs.reduce((sum, p) => sum + p.runs.length, 0),
    sections: parsed.sections.length,
    headings: parsed.headings.length,
    tables: parsed.tables.length,
    images: parsed.media.images.length,
    imageParagraphs: parsed.paragraphs.filter(p => p.images).length,
    sources: sourceCount,
    chars: parsed.bodyText.length,
    words: (parsed.bodyText.match(/[А-Яа-яA-Za-z0-9ёЁ-]+/g) || []).length
  };
}
