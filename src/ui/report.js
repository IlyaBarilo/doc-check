const REVIEW_LABELS = { "": "Без отметки", fixed: "Исправлено", checked: "Проверено", na: "Не применимо" };

function reviewKey(issue) {
  return state.report.documentType.key + "/" + issue.id;
}

function describeRequirement(issue, profile) {
  const clause = issue.source.split("п. ")[1];
  if (issue.source.startsWith("КГУ")) {
    const topics = {
      "3.2": "В оглавлении перечисляют структурные элементы, в том числе подразделы. Программа сравнивает заголовки без номеров страниц.",
      "5.1": "Общие требования к формату листа, полям, шрифту и нумерации страниц.",
      "5.2": "Рубрикация. Заголовки и последовательная нумерация разделов и подразделов.",
      "5.3": "Оформление текста и перечислений.",
      "5.4": "Иллюстрацию помещают после первого упоминания. Возможна нумерация по разделам или по всей работе.",
      "5.5": "Таблицу помещают после первого упоминания или на следующей странице. Над заголовком указывают номер.",
      "5.7": "Оформление списка использованных источников.",
      "5.8": "Оформление библиографических ссылок."
    };
    return "«Правила оформления текстовых документов», КГУ, 2017. " + topics[clause];
  }
  if (issue.source.startsWith("Спецификация")) {
    const name = profile.key === "rmp" ? "kursovaya-rmp" : profile.key;
    return "Профиль «" + profile.label + "». Полный текст пункта доступен в файле specs/spec-" + name + "-check.md из полного архива.";
  }
  return "Локальная проверка doc-check. Применимость рекомендации уточните у преподавателя.";
}

function requirementLink(issue) {
  return '<a href="#requirementDialog" aria-haspopup="dialog" data-requirement="' + escapeAttr(issue.id) + '">' +
    escapeHtml(issue.source) + '</a>';
}

function renderReport() {
  const { report } = state;
  els.emptyState.classList.add("hidden");
  els.results.classList.remove("hidden");
  els.exportMarkdownBtn.disabled = false;
  els.exportFormattingMarkdownBtn.disabled = false;
  els.exportReportBtn.disabled = false;
  setOptimizationButtonsDisabled(false);
  els.fileMeta.innerHTML = `
    <div><strong>${escapeHtml(report.file.name)}</strong></div>
    <div>${formatBytes(report.file.size)}</div>
    <div style="color: var(--ok);">Проверка завершена</div>
    <div id="optimizeStatus"></div>
  `;
  renderSummary();
  switchTab(state.activeTab);
}

function renderSummary() {
  const c = state.report.counts;
  const facts = state.report.facts;
  const profile = state.report.documentType;
  els.documentTypeBanner.textContent = `${profile.label} · Версия правил ${profile.version}. ${profile.note}.`;
  const metrics = [
    ["Критично", c.critical, "critical"],
    ["Исправить", c.warning, "warning"],
    ["Проверить вручную", c.manual, "manual"],
    ["Недостаточно данных", c.insufficient, "insufficient"],
    ["Рекомендации", c.info, "info"],
    ["OK", c.ok, "ok"],
    ["Абзацев", facts.paragraphs, ""]
  ];
  els.printTitle.textContent = "Самопроверка · " + state.report.file.name + " · " + new Date(state.report.file.checkedAt).toLocaleDateString("ru-RU");
  els.summaryGrid.innerHTML = metrics.map(([label, value, cls]) => {
    const tag = cls ? "button" : "div";
    const attrs = cls ? `type="button" data-severity="${cls}"` : "";
    return `<${tag} class="metric ${cls}" ${attrs}><span>${label}</span><strong>${value}</strong></${tag}>`;
  }).join("");
}

function updateIssueStatus() {
  const items = state.report.issues;
  const count = els.issueList.querySelectorAll(".issue").length;
  const marked = items.filter(i => i.review).length;
  const total = items.filter(i => i.severity !== "ok").length;
  els.issueStatus.textContent = `Показано результатов: ${count} из ${items.length}. Обработано замечаний: ${marked} из ${total}.`;
}

function renderIssues() {
  const { report } = state;
  if (!report) return;
  for (const button of els.results.querySelectorAll("button[data-severity]")) {
    button.setAttribute("aria-pressed", String(button.dataset.severity === state.activeSeverity));
  }
  const filtered = sortIssuesBySeverity(report.issues.filter(issue => {
    const review = els.reviewFilter.value;
    if (review && (issue.severity === "ok" || review !== (issue.review || "open"))) return false;
    if (state.activeSeverity === "remarks" && issue.severity === "ok") return false;
    if (!["remarks", "all", issue.severity].includes(state.activeSeverity)) return false;
    return matchesIssueSearch(issue);
  }));
  const groups = new Map();
  for (const issue of filtered) {
    const key = els.issueGroup.value === "category" ? issue.category : "";
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(issue);
  }
  els.issueList.innerHTML = [...groups].map(([label, items]) =>
    (label ? `<h3 class="issue-category">${escapeHtml(label)} <span>${items.length}</span></h3>` : "") +
    items.map(renderIssueCard).join("")).join("") || '<p class="status-line">По выбранным условиям результатов нет.</p>';
  updateIssueStatus();
}

function matchesIssueSearch(issue) {
  if (!state.search) return true;
  const hay = `${issue.category} ${issue.source} ${issue.title} ${issue.requirement || ""} ${issue.message} ${issue.recommendation} ${issue.fragment} ${issue.rule} ${issue.section} ${issue.documentTypeLabels || ""}`.toLowerCase();
  return hay.includes(state.search);
}

function renderIssueCard(issue) {
  const typeBadge = renderIssueDocumentTypeBadge(issue);
  if (issue.severity === "ok") {
    return `
      <details class="issue issue-collapsible ok">
        <summary>
          <span class="issue-summary-title">
            <span class="issue-toggle" aria-hidden="true">›</span>
            <span class="issue-title">${escapeHtml(issue.title)}</span>
          </span>
          <span class="issue-badges">${typeBadge}<span class="badge ok">OK</span></span>
        </summary>
        <div class="issue-details">
          <div class="issue-meta">
            <span>${escapeHtml(issue.rule)}</span> ${requirementLink(issue)}
            <span>уверенность: ${confidenceLabel(issue.confidence)}</span>
            ${issue.paragraphIndex ? `<span>абзац ${issue.paragraphIndex}</span>` : ""}
            ${issue.section ? `<span>${escapeHtml(shorten(issue.section, 80))}</span>` : ""}
          </div>
          ${issue.requirement ? `<p><strong>Требование</strong> · ${escapeHtml(issue.requirement)}</p>` : ""}
          <p>${escapeHtml(issue.message)}</p>
          ${issue.fragment ? `<div class="fragment">${escapeHtml(issue.fragment)}</div>` : ""}
          <div class="issue-recommendation">
            <p><strong>Как исправить:</strong> ${escapeHtml(issue.recommendation)}</p>
            ${renderIssueActions(issue)}
          </div>
        </div>
      </details>
    `;
  }

  return `
    <article class="issue ${issue.severity}">
      <div class="issue-head">
        <h3 class="issue-title">${escapeHtml(issue.title)}</h3>
        <span class="issue-badges">${typeBadge}<span class="badge ${issue.severity}">${severityLabel(issue.severity)}</span></span>
      </div>
      <div class="issue-meta">
        <span>${escapeHtml(issue.rule)}</span> ${requirementLink(issue)}
        <span>уверенность: ${confidenceLabel(issue.confidence)}</span>
        ${issue.paragraphIndex ? `<span>абзац ${issue.paragraphIndex}</span>` : ""}
        ${issue.section ? `<span>${escapeHtml(shorten(issue.section, 80))}</span>` : ""}
      </div>
      ${issue.requirement ? `<p><strong>Требование</strong> · ${escapeHtml(issue.requirement)}</p>` : ""}
      <p>${escapeHtml(issue.message)}</p>
      ${issue.fragment ? `<div class="fragment">${escapeHtml(issue.fragment)}</div>` : ""}
      <div class="issue-recommendation">
        <p><strong>Как исправить:</strong> ${escapeHtml(issue.recommendation)}</p>
        ${renderIssueActions(issue)}
      </div>
    </article>
  `;
}

function renderIssueActions(issue) {
  if (issue.severity === "ok") return "";
  const id = escapeAttr(issue.id);
  const options = Object.entries(REVIEW_LABELS).map(([key, label]) =>
    `<option value="${key}"${issue.review === key ? " selected" : ""}>${label}</option>`).join("");
  return `<div class="issue-actions">
    <select data-review="${id}" ${issue.review ? "data-marked" : ""} aria-label="Отметка: ${escapeAttr(issue.title)}">${options}</select>
    <span class="print-only">${REVIEW_LABELS[issue.review]}</span>
    ${isNavigableIssue(issue) ? `<button class="go-to-issue" type="button" data-go-issue="${id}">Перейти</button>` : ""}
  </div>`;
}

function renderIssueExampleNav(issue, cursor, count, extraClass = "") {
  return `
    <div class="example-nav ${extraClass}" aria-label="Переход между местами замечания">
      <button
        class="example-arrow"
        type="button"
        data-issue-id="${escapeAttr(issue.id)}"
        data-issue-example-nav="-1"
        title="Предыдущее место"
        ${cursor <= 0 ? "disabled" : ""}
      >←</button>
      <span class="example-position">${cursor + 1} из ${count}</span>
      <button
        class="example-arrow"
        type="button"
        data-issue-id="${escapeAttr(issue.id)}"
        data-issue-example-nav="1"
        title="Следующее место"
        ${cursor >= count - 1 ? "disabled" : ""}
      >→</button>
    </div>
  `;
}

function renderIssueDocumentTypeBadge(issue) {
  if (!issue.documentTypeLabels) return "";
  return `<span class="badge type" title="${escapeAttr(issue.documentTypeLabels)}">${escapeHtml(state.report.documentType.label)}</span>`;
}

function renderStructure() {
  const paragraphs = state.parsed.paragraphs.filter(p => !p.isToc && (isStructuralHeading(p) || p.images || p.inTable));
  els.structureRows.innerHTML = paragraphs.map(p => `
    <tr>
      <td>${escapeHtml(shorten(p.section, 70))}</td>
      <td>${p.index}</td>
      <td>${escapeHtml(p.styleName || p.styleId || "-")}</td>
      <td>${escapeHtml(shorten(addVisibleListLabel(p.text, p) || (p.images ? "[изображение]" : ""), 160))}</td>
    </tr>
  `).join("");

  const facts = state.report.facts;
  els.documentFacts.innerHTML = `
    <div class="file-meta" style="margin-top: 0;">
      <div><strong>Файл:</strong> ${escapeHtml(facts.fileName)}</div>
      <div><strong>Тип документа:</strong> ${escapeHtml(facts.documentType || "Тип документа не определен")}</div>
      <div><strong>Размер:</strong> ${escapeHtml(facts.fileSize)}</div>
      <div><strong>Абзацы:</strong> ${facts.paragraphs}</div>
      <div><strong>Слова:</strong> ${facts.words}</div>
      <div><strong>Заголовки:</strong> ${facts.headings}</div>
      <div><strong>Таблицы:</strong> ${facts.tables}</div>
      <div><strong>Изображения в архиве:</strong> ${facts.images}</div>
      <div><strong>Позиции источников:</strong> ${facts.sources}</div>
    </div>
  `;
}

function resetMarkdownPrivacy() {
  if (!state.report) return;
  state.report.aiMarkdown = state.report.aiFormattingMarkdown = null;
  state.mask = null;
  els.aiMarkdown.value = "";
  if (state.activeTab === "markdown") renderMarkdown();
}

function markdownMask() {
  if (!els.maskPersonal.checked) return null;
  return state.mask ||= createPersonalMask(state.parsed, els.privateTerms.value);
}

function markdownBaseName() {
  const mask = markdownMask();
  return safeBaseName(mask ? mask.file(state.file.name) : state.file.name);
}

function getReportMarkdown(variant) {
  const withFormatting = variant === "formatting";
  const field = withFormatting ? "aiFormattingMarkdown" : "aiMarkdown";
  if (state.report[field] == null) {
    state.report[field] = buildAiMarkdown(state.parsed, state.report, { includeFormattingData: withFormatting, mask: markdownMask() });
  }
  return state.report[field];
}

function renderMarkdown() {
  if (state.report) els.aiMarkdown.value = getReportMarkdown(els.markdownVariantSelect.value);
}

function renderRawXml() {
  const names = [
    ["word/document.xml", state.parsed.xmlText.document],
    ["word/styles.xml", state.parsed.xmlText.styles],
    ["word/numbering.xml", state.parsed.xmlText.numbering],
    ["word/settings.xml", state.parsed.xmlText.settings],
    ["word/_rels/document.xml.rels", state.parsed.xmlText.rels]
  ].filter(([, text]) => text);
  state.rawXmlCache = Object.fromEntries(names);
  els.rawXmlSelect.innerHTML = names.map(([name]) => `<option value="${escapeAttr(name)}">${escapeHtml(name)}</option>`).join("");
  els.rawXml.value = names[0] ? names[0][1] : "";
}

function switchTab(name) {
  state.activeTab = name;
  document.querySelectorAll(".tab").forEach(tab => {
    tab.setAttribute("aria-selected", String(tab.dataset.tab === name));
  });
  document.querySelectorAll(".tab-panel").forEach(panel => panel.classList.add("hidden"));
  document.getElementById(`tab-${name}`).classList.remove("hidden");
  if (!state.report) return;
  const render = { issues: renderIssues, document: renderDocumentView, structure: renderStructure, markdown: renderMarkdown, raw: renderRawXml };
  render[name]();
}
