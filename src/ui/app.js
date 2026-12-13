const state = {
  loadToken: 0,
  file: null,
  parsed: null,
  report: null,
  activeTab: "issues",
  activeSeverity: "remarks",
  activeIssueId: null,
  reviewMarks: new Map(),
  viewer: null,
  issueExampleCursors: {},
  documentJumpToken: 0,
  search: "",
  rawXmlCache: {}
};

const els = {
  dropZone: document.getElementById("dropZone"),
  fileInput: document.getElementById("fileInput"),
  fileMeta: document.getElementById("fileMeta"),
  emptyState: document.getElementById("emptyState"),
  results: document.getElementById("results"),
  profileSelect: document.getElementById("profileSelect"),
  documentTypeBanner: document.getElementById("documentTypeBanner"),
  summaryGrid: document.getElementById("summaryGrid"),
  issueList: document.getElementById("issueList"),
  issueGroup: document.getElementById("issueGroup"),
  reviewFilter: document.getElementById("reviewFilter"),
  printTitle: document.getElementById("printTitle"),
  issueStatus: document.getElementById("issueStatus"),
  issueSearch: document.getElementById("issueSearch"),
  severityFilters: document.getElementById("severityFilters"),
  documentStatus: document.getElementById("documentStatus"),
  documentViewer: document.getElementById("documentViewer"),
  documentInspector: document.getElementById("documentInspector"),
  structureRows: document.getElementById("structureRows"),
  documentFacts: document.getElementById("documentFacts"),
  aiMarkdown: document.getElementById("aiMarkdown"),
  markdownVariantSelect: document.getElementById("markdownVariantSelect"),
  maskPersonal: document.getElementById("maskPersonal"),
  privateTerms: document.getElementById("privateTerms"),
  rawXmlSelect: document.getElementById("rawXmlSelect"),
  rawXml: document.getElementById("rawXml"),
  exportMarkdownBtn: document.getElementById("exportMarkdownBtn"),
  exportFormattingMarkdownBtn: document.getElementById("exportFormattingMarkdownBtn"),
  exportReportBtn: document.getElementById("exportReportBtn"),
  exportOptimizedDocxBtn: document.getElementById("exportOptimizedDocxBtn"),
  exportStrongOptimizedDocxBtn: document.getElementById("exportStrongOptimizedDocxBtn"),
  exportPlaceholderDocxBtn: document.getElementById("exportPlaceholderDocxBtn"),
  copyMarkdownBtn: document.getElementById("copyMarkdownBtn")
};

function applyAppHeader() {
  document.title = "Самопроверка оформления DOCX";
  document.getElementById("appTitle").textContent = "Самопроверка оформления DOCX";
  document.getElementById("appSubtitle").textContent = "Локальная проверка по OpenXML: разметка, структура, ссылки и экспорт для ИИ";
}

function setupUi() {
  els.profileSelect.innerHTML = '<option value="auto">Определить автоматически</option>' +
    Object.entries(PROFILES).map(([key, profile]) => `<option value="${key}">${escapeHtml(profile.label)}</option>`).join("");
  els.profileSelect.addEventListener("change", () => {
    if (!state.parsed) return;
    state.activeIssueId = null;
    state.issueExampleCursors = {};
    state.documentJumpToken++;
    state.viewer = null;
    state.report = analyzeDocument(state.parsed, state.file, els.profileSelect.value);
    for (const issue of state.report.issues) {
      const mark = state.reviewMarks.get(reviewKey(issue));
      if (mark) issue.review = mark;
    }
    renderSummary();
    switchTab(state.activeTab);
  });
  els.fileInput.addEventListener("change", event => {
    const file = event.target.files && event.target.files[0];
    event.target.value = "";
    if (file) handleFile(file);
  });

  ["dragenter", "dragover"].forEach(type => {
    els.dropZone.addEventListener(type, event => {
      event.preventDefault();
      els.dropZone.classList.add("dragover");
    });
  });

  ["dragleave", "drop"].forEach(type => {
    els.dropZone.addEventListener(type, event => {
      event.preventDefault();
      els.dropZone.classList.remove("dragover");
    });
  });

  els.dropZone.addEventListener("drop", event => {
    const file = event.dataTransfer.files && event.dataTransfer.files[0];
    if (file) handleFile(file);
  });

  document.querySelectorAll(".tab").forEach(tab => {
    tab.addEventListener("click", () => switchTab(tab.dataset.tab));
  });

  for (const container of [els.summaryGrid, els.severityFilters]) {
    container.addEventListener("click", event => {
      const button = event.target.closest("button[data-severity]");
      if (!button) return;
      state.activeSeverity = button.dataset.severity;
      if (container === els.summaryGrid) {
        state.search = els.issueSearch.value = els.reviewFilter.value = "";
        switchTab("issues");
      } else renderIssues();
    });
  }
  els.reviewFilter.addEventListener("change", renderIssues);
  els.issueGroup.addEventListener("change", renderIssues);
  document.getElementById("printReport").addEventListener("click", () => window.print());
  let openedForPrint = [];
  window.addEventListener("beforeprint", () => {
    for (const item of els.issueList.querySelectorAll("details:not([open])")) {
      item.open = true;
      openedForPrint.push(item);
    }
  });
  window.addEventListener("afterprint", () => {
    for (const item of openedForPrint) item.open = false;
    openedForPrint = [];
  });
  els.issueList.addEventListener("change", event => {
    const input = event.target.closest("[data-review]");
    if (!input) return;
    const issue = getIssueById(input.dataset.review);
    if (!issue) return;
    issue.review = input.value;
    state.reviewMarks.set(reviewKey(issue), issue.review);
    if (els.reviewFilter.value) renderIssues();
    else {
      input.toggleAttribute("data-marked", issue.review !== "");
      input.nextElementSibling.textContent = REVIEW_LABELS[issue.review];
      updateIssueStatus();
    }
  });
  els.results.addEventListener("click", event => {
    const link = event.target.closest("[data-requirement]");
    if (!link) return;
    event.preventDefault();
    const issue = getIssueById(link.dataset.requirement);
    if (!issue) return;
    document.getElementById("requirementTitle").textContent = issue.source;
    document.getElementById("requirementSource").textContent = describeRequirement(issue, state.report.documentType);
    document.getElementById("requirementText").textContent = issue.requirement || issue.message;
    document.getElementById("requirementDialog").showModal();
  });

  els.issueSearch.addEventListener("input", () => {
    state.search = els.issueSearch.value.trim().toLowerCase();
    renderIssues();
  });

  els.issueList.addEventListener("click", event => {
    const button = event.target.closest("button[data-go-issue]");
    if (!button) return;
    event.preventDefault();
    goToIssue(button.dataset.goIssue);
  });

  els.documentViewer.addEventListener("click", event => {
    const navButton = event.target.closest("button[data-issue-example-nav]");
    if (navButton) {
      event.preventDefault();
      moveIssueExample(navButton.dataset.issueId, Number(navButton.dataset.issueExampleNav));
      return;
    }

    const issueButton = event.target.closest("button[data-document-issue-id]");
    if (issueButton) {
      setActiveIssue(issueButton.dataset.documentIssueId, Number(issueButton.dataset.documentExampleIndex));
      return;
    }
  });

  els.exportMarkdownBtn.addEventListener("click", () => {
    if (!state.report) return;
    downloadText(markdownBaseName() + "_ai.md", getReportMarkdown("document"), "text/markdown;charset=utf-8");
  });

  els.exportFormattingMarkdownBtn.addEventListener("click", () => {
    if (!state.report) return;
    downloadText(markdownBaseName() + "_ai_formatting.md", getReportMarkdown("formatting"), "text/markdown;charset=utf-8");
  });

  els.markdownVariantSelect.addEventListener("change", renderMarkdown);
  els.maskPersonal.addEventListener("change", resetMarkdownPrivacy);
  els.privateTerms.addEventListener("input", () => {
    els.maskPersonal.checked = true;
    resetMarkdownPrivacy();
  });

  els.exportReportBtn.addEventListener("click", () => {
    if (!state.report) return;
    const json = JSON.stringify(stripLargeFields(state.report), null, 2);
    downloadText(safeBaseName(state.file.name) + "_report.json", json, "application/json;charset=utf-8");
  });

  els.exportOptimizedDocxBtn.addEventListener("click", () => exportOptimizedDocx("normal"));
  els.exportStrongOptimizedDocxBtn.addEventListener("click", () => exportOptimizedDocx("strong"));
  els.exportPlaceholderDocxBtn.addEventListener("click", exportPlaceholderDocx);

  els.copyMarkdownBtn.addEventListener("click", async () => {
    if (!state.report) return;
    await navigator.clipboard.writeText(els.aiMarkdown.value);
    els.copyMarkdownBtn.textContent = "Скопировано";
    setTimeout(() => els.copyMarkdownBtn.textContent = "Копировать Markdown", 1400);
  });

  els.rawXmlSelect.addEventListener("change", () => {
    els.rawXml.value = state.rawXmlCache[els.rawXmlSelect.value] || "";
  });
}

async function handleFile(file) {
  const token = ++state.loadToken;
  releaseParsedResources(state.parsed);
  state.file = file;
  state.reviewMarks.clear();
  state.mask = null;
  els.privateTerms.value = "";
  els.maskPersonal.checked = true;
  document.getElementById("privacyOptions").open = false;
  state.viewer = null;
  state.activeSeverity = "remarks";
  state.search = els.issueSearch.value = els.reviewFilter.value = "";
  els.profileSelect.value = "auto";
  state.activeTab = "issues";
  els.aiMarkdown.value = "";
  els.rawXml.value = "";
  for (const pane of [els.documentViewer, els.documentInspector, els.structureRows, els.issueList]) pane.textContent = "";
  state.documentJumpToken++;
  state.parsed = null;
  state.report = null;
  state.activeIssueId = null;
  state.issueExampleCursors = {};
  state.rawXmlCache = {};
  showLoading(file);
  let parsedForCleanup = null;
  try {
    if (!file.name.toLowerCase().endsWith(".docx")) {
      throw new Error("Нужен файл в формате .docx.");
    }
    if (!("DecompressionStream" in window)) {
      throw new Error("В этом браузере нет DecompressionStream. Откройте файл в актуальном Chrome, Edge или Chromium.");
    }

    if (file.size > ZIP_LIMITS.fileBytes) throw new Error(`Файл слишком большой. Максимальный размер: ${formatBytes(ZIP_LIMITS.fileBytes)}.`);
    const arrayBuffer = await file.arrayBuffer();
    if (token !== state.loadToken) return;
    const zip = await readZip(arrayBuffer);
    if (token !== state.loadToken) return;
    const parsed = await parseDocx(zip);
    parsedForCleanup = parsed;
    if (token !== state.loadToken) {
      releaseParsedResources(parsedForCleanup);
      return;
    }
    const report = analyzeDocument(parsed, file);
    state.parsed = parsed;
    parsedForCleanup = null;
    state.report = report;
    renderReport();
  } catch (error) {
    releaseParsedResources(parsedForCleanup);
    if (token === state.loadToken) showError(file, error);
  }
}

function releaseParsedResources(parsed) {
  parsed?.previewObserver?.disconnect();
  if (!parsed || !Array.isArray(parsed.imageObjectUrls)) return;
  parsed.imageObjectUrls.forEach(url => URL.revokeObjectURL(url));
  parsed.imageObjectUrls = [];
}

function showLoading(file) {
  els.exportOptimizedDocxBtn.textContent = "Сжать DOCX";
  els.exportStrongOptimizedDocxBtn.textContent = "Сжать сильно DOCX";
  els.exportPlaceholderDocxBtn.textContent = "DOCX с заглушками";
  els.fileMeta.innerHTML = `
    <div><strong>${escapeHtml(file.name)}</strong></div>
    <div>${formatBytes(file.size)}</div>
    <div><span class="loader"></span>Разбираю DOCX и XML...</div>
  `;
  els.emptyState.classList.remove("hidden");
  els.emptyState.innerHTML = `<div><h2 style="margin: 0 0 8px; font-size: 18px;"><span class="loader"></span>Идёт проверка</h2><p style="margin: 0;">Большие ВКР с изображениями могут обрабатываться несколько секунд.</p></div>`;
  els.results.classList.add("hidden");
  els.exportMarkdownBtn.disabled = true;
  els.exportFormattingMarkdownBtn.disabled = true;
  els.exportReportBtn.disabled = true;
  els.exportOptimizedDocxBtn.disabled = true;
  els.exportStrongOptimizedDocxBtn.disabled = true;
  els.exportPlaceholderDocxBtn.disabled = true;
}

function showError(file, error) {
  els.fileMeta.innerHTML = `
    <div><strong>${escapeHtml(file.name)}</strong></div>
    <div>${formatBytes(file.size)}</div>
    <div style="color: var(--critical);">${escapeHtml(error.message)}</div>
  `;
  els.emptyState.classList.remove("hidden");
  els.emptyState.innerHTML = `<div><h2 style="margin: 0 0 8px; font-size: 18px;">Не удалось проверить файл</h2><p style="margin: 0;">${escapeHtml(error.message)}</p></div>`;
  els.results.classList.add("hidden");
  els.exportMarkdownBtn.disabled = true;
  els.exportFormattingMarkdownBtn.disabled = true;
  els.exportReportBtn.disabled = true;
  els.exportOptimizedDocxBtn.disabled = true;
  els.exportStrongOptimizedDocxBtn.disabled = true;
  els.exportPlaceholderDocxBtn.disabled = true;
}

applyAppHeader();
setupUi();
