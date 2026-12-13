async function attachParagraphImageSources(paragraphs, zip, urlByName = new Map()) {
  const objectUrls = [];
  const added = [];
  try {
    for (const paragraph of paragraphs) {
      const images = [];
      for (const ref of paragraph.imageRefs || []) {
        if (!zip.has(ref.target)) continue;
        const mime = imageMimeFromName(ref.target);
        if (!mime) continue;
        let src = urlByName.get(ref.target);
        if (!src) {
          const bytes = await zip.bytes(ref.target);
          src = URL.createObjectURL(new Blob([bytes], { type: mime }));
          urlByName.set(ref.target, src);
          added.push(ref.target);
          objectUrls.push(src);
        }
        images.push({ id: ref.id, name: ref.target, src, mime });
      }
      paragraph.imageObjects = images;
    }
    return objectUrls;
  } catch (error) {
    added.forEach(key => urlByName.delete(key));
    objectUrls.forEach(url => URL.revokeObjectURL(url));
    throw error;
  }
}

function isNavigableIssue(issue) {
  return getIssueExamples(issue).length > 0;
}

function getIssueExamples(issue) {
  // attachIssueAnchors validates and indexes these once, when the report is built.
  return issue?.examples || [];
}

function getIssueExampleCursor(issue) {
  const examples = getIssueExamples(issue);
  if (!examples.length) return 0;
  const stored = Number(state.issueExampleCursors[issue.id]);
  if (Number.isFinite(stored)) return Math.min(Math.max(stored, 0), examples.length - 1);
  return 0;
}

function setIssueExampleCursor(issue, index) {
  const examples = getIssueExamples(issue);
  if (!examples.length) return 0;
  const next = Math.min(Math.max(Number(index) || 0, 0), examples.length - 1);
  state.issueExampleCursors[issue.id] = next;
  return next;
}

function getActiveIssueExample(issue) {
  const examples = getIssueExamples(issue);
  if (!examples.length) return null;
  return examples[getIssueExampleCursor(issue)] || examples[0];
}

function getIssueById(issueId) {
  if (!state.report) return null;
  return state.report.issues.find(issue => issue.id === issueId) || null;
}

function getDocumentIssues() {
  if (!state.report) return [];
  return sortIssuesBySeverity(
    state.report.issues.filter(issue => issue.severity !== "ok" && isNavigableIssue(issue))
  );
}

function getDocumentIssueEntries() {
  return getDocumentIssues().flatMap(issue =>
    getIssueExamples(issue).map((example, exampleIndex) => ({ issue, example, exampleIndex }))
  );
}

function getDocumentIssueMap() {
  const map = new Map();
  getDocumentIssueEntries().forEach(entry => {
    const index = Number(entry.example.paragraphIndex);
    if (!map.has(index)) map.set(index, []);
    map.get(index).push(entry);
  });
  return map;
}

function sortIssuesBySeverity(issues) {
  return issues.slice().sort((a, b) => {
    const severityDiff = severityRank(b.severity) - severityRank(a.severity);
    if (severityDiff) return severityDiff;
    return String(a.rule || "").localeCompare(String(b.rule || ""), "ru");
  });
}

function severityRank(severity) {
  return { critical: 4, warning: 3, manual: 2, insufficient: 1.5, info: 1, ok: 0 }[severity] || 0;
}

function sortIssueEntriesBySeverity(entries) {
  return entries.slice().sort((a, b) => {
    const severityDiff = severityRank(b.issue.severity) - severityRank(a.issue.severity);
    if (severityDiff) return severityDiff;
    return String(a.issue.rule || "").localeCompare(String(b.issue.rule || ""), "ru");
  });
}

function moveIssueExample(issueId, delta) {
  const issue = getIssueById(issueId);
  if (!issue || !isNavigableIssue(issue)) return;
  const cursor = getIssueExampleCursor(issue);
  setIssueExampleCursor(issue, cursor + delta);
  goToIssue(issue.id);
}

function goToIssue(issueId) {
  const issue = getIssueById(issueId);
  if (!issue || !isNavigableIssue(issue)) return;
  const example = getActiveIssueExample(issue);
  if (!example) return;
  state.activeIssueId = issue.id;
  switchTab("document");
  scheduleDocumentTargetJump(example);
}

function scheduleDocumentTargetJump(example) {
  const token = ++state.documentJumpToken;
  const jump = highlight => {
    if (token !== state.documentJumpToken) return;
    const target = findDocumentTargetElement(example);
    if (!target) return;
    scrollDocumentViewerToTarget(target);
    if (highlight) {
      target.classList.add("jump");
      setTimeout(() => target.classList.remove("jump"), 1300);
    }
  };

  requestAnimationFrame(() => {
    requestAnimationFrame(() => {
      jump(true);
      setTimeout(() => jump(false), 90);
      setTimeout(() => jump(false), 260);
    });
  });
}

function findDocumentTargetElement(example) {
  if (!example) return null;
  if (example.anchorId) {
    const byAnchor = els.documentViewer.querySelector(`[data-document-anchor="${escapeSelectorValue(example.anchorId)}"]`);
    if (byAnchor) return byAnchor;
  }
  const paragraphIndex = Number(example.paragraphIndex);
  return Number.isFinite(paragraphIndex)
    ? els.documentViewer.querySelector(`[data-document-paragraph="${paragraphIndex}"]`)
    : null;
}

function scrollDocumentViewerToTarget(target) {
  const viewer = els.documentViewer;
  if (!viewer || !target) return;

  if (viewer.scrollHeight <= viewer.clientHeight) {
    target.scrollIntoView({ behavior: "auto", block: "center" });
    return;
  }
  const viewerRect = viewer.getBoundingClientRect();
  const targetRect = target.getBoundingClientRect();
  const targetTop = viewer.scrollTop + targetRect.top - viewerRect.top;
  const targetHeight = targetRect.height || target.offsetHeight || 0;
  const visibleTargetHeight = Math.min(targetHeight, viewer.clientHeight);
  const centeredTop = targetTop - Math.max(24, (viewer.clientHeight - visibleTargetHeight) / 2);
  const maxTop = Math.max(0, viewer.scrollHeight - viewer.clientHeight);
  const nextTop = Math.min(Math.max(0, centeredTop), maxTop);

  viewer.scrollTo({ top: nextTop, behavior: "auto" });
  if (viewerRect.top < 76 || viewerRect.bottom > window.innerHeight - 16) {
    viewer.scrollIntoView({ behavior: "auto", block: "nearest" });
  }
}

function setActiveIssue(issueId, exampleIndex = null) {
  const issue = getIssueById(issueId);
  if (!issue || !isNavigableIssue(issue)) return;
  state.documentJumpToken++;
  if (exampleIndex !== null && Number.isFinite(exampleIndex)) {
    setIssueExampleCursor(issue, exampleIndex);
  }
  state.activeIssueId = issue.id;
  renderDocumentView();
}

function renderDocumentView() {
  if (!state.parsed || !state.report) return;

  const view = state.viewer;
  if (view?.report === state.report) {
    const active = getActiveIssueExample(getIssueById(state.activeIssueId));
    if (active === view.active) return;
    for (const index of new Set([view.active?.paragraphIndex, active?.paragraphIndex])) {
      if (!index) continue;
      const previous = view.nodes.get(index);
      if (!previous) continue;
      const slot = previous.querySelector("[data-preview-paragraph]");
      if (slot) state.parsed.previewObserver?.unobserve(slot);
      const template = document.createElement("template");
      template.innerHTML = renderDocumentParagraph(state.parsed.paragraphs[index - 1], view.issueMap.get(index) || []).trim();
      const replacement = template.content.firstElementChild;
      previous.replaceWith(replacement);
      view.nodes.set(index, replacement);
      const newSlot = replacement.querySelector("[data-preview-paragraph]");
      if (newSlot) state.parsed.previewObserver?.observe(newSlot);
    }
    view.active = active;
    renderDocumentInspector();
    return;
  }

  const issueMap = getDocumentIssueMap();
  const documentEntries = Array.from(issueMap.values()).flat();
  const documentIssues = getDocumentIssues();
  const paragraphsWithIssues = issueMap.size;
  const unanchoredIssues = state.report.issues.filter(issue => issue.severity !== "ok" && !isNavigableIssue(issue)).length;

  if (state.activeIssueId && !documentIssues.some(issue => issue.id === state.activeIssueId)) {
    state.activeIssueId = null;
  }
  if (!state.activeIssueId && documentIssues.length) {
    state.activeIssueId = documentIssues[0].id;
  }

  const pages = buildDocumentPages(state.parsed.paragraphs, issueMap);
  els.documentStatus.textContent =
    `Подсвечено ${documentEntries.length} мест по ${documentIssues.length} замечаниям в ${paragraphsWithIssues} абзацах. ` +
    `Явные разрывы DOCX показаны отдельными листами. Без точной привязки: ${unanchoredIssues}.`;

  els.documentViewer.innerHTML = pages.map(page => renderDocumentPage(page, issueMap)).join("");
  const nodes = new Map();
  for (const node of els.documentViewer.querySelectorAll("[data-document-paragraph]")) {
    nodes.set(Number(node.dataset.documentParagraph), node);
  }
  state.viewer = { report: state.report, issueMap, nodes, active: getActiveIssueExample(getIssueById(state.activeIssueId)) };
  renderDocumentInspector();
  if (state.parsed.previewError) els.documentStatus.textContent += " " + state.parsed.previewError;
  prepareDocumentImages(state.parsed);
}

function prepareDocumentImages(parsed) {
  if (!parsed.media.images.length) return;
  const showError = error => {
    if (state.parsed !== parsed || parsed.previewError) return;
    parsed.previewError = "Не удалось показать часть изображений: " + error.message;
    els.documentStatus.textContent += " " + parsed.previewError;
  };
  if (typeof IntersectionObserver !== "undefined") {
    parsed.previewObserver?.disconnect();
    parsed.previewObserver = new IntersectionObserver((entries, observer) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const slot = entry.target;
        observer.unobserve(slot);
        const index = Number(slot.dataset.previewParagraph);
        const p = parsed.paragraphs[index - 1];
        if (p.imageObjects.length) continue;
        // Serialize reads so repeated blips share one URL and large files stay bounded.
        parsed.previewPromise = (parsed.previewPromise || Promise.resolve()).then(async () => {
          if (parsed !== state.parsed || !slot.isConnected || p.imageObjects.length) return;
          const urls = await attachParagraphImageSources([p], parsed.zip, parsed.previewUrls);
          if (parsed !== state.parsed) {
            urls.forEach(url => URL.revokeObjectURL(url));
            return;
          }
          parsed.imageObjectUrls.push(...urls);
          const current = state.viewer?.nodes.get(index)?.querySelector("[data-preview-paragraph]");
          if (current) current.innerHTML = renderDocumentImages(p);
        }).catch(showError);
      }
    }, { rootMargin: "600px 0px" });
    els.documentViewer.querySelectorAll("[data-preview-paragraph]").forEach(slot => parsed.previewObserver.observe(slot));
    return;
  }
  if (parsed.previewPromise) return parsed.previewPromise;
  parsed.previewPromise = attachParagraphImageSources(parsed.paragraphs, parsed.zip).then(urls => {
    parsed.imageObjectUrls = urls;
    if (state.parsed !== parsed) return releaseParsedResources(parsed);
    els.documentViewer.querySelectorAll("[data-preview-paragraph]").forEach(slot => {
      const paragraph = parsed.paragraphs[Number(slot.dataset.previewParagraph) - 1];
      slot.innerHTML = renderDocumentImages(paragraph);
    });
  }).catch(showError);
  return parsed.previewPromise;
}

function buildDocumentPages(paragraphs, issueMap) {
  const pages = [];
  let current = [];
  let lastActionWasBreak = false;

  const startNewPage = () => {
    if (current.length) {
      pages.push(current);
      current = [];
    } else if (pages.length && !lastActionWasBreak) {
      pages.push([]);
    }
    lastActionWasBreak = true;
  };

  (paragraphs || []).forEach(paragraph => {
    if (paragraph.pageBreakBefore && (current.length || pages.length)) {
      startNewPage();
    }

    if (shouldRenderDocumentParagraph(paragraph, issueMap)) {
      current.push(paragraph);
      lastActionWasBreak = false;
    }

    if (paragraph.hardPageBreak && (current.length || pages.length)) {
      startNewPage();
    }
  });

  if (current.length || !pages.length) pages.push(current);
  return pages.map((pageParagraphs, index) => ({
    number: index + 1,
    paragraphs: pageParagraphs
  }));
}

function shouldRenderDocumentParagraph(paragraph, issueMap) {
  return Boolean(
    paragraph
    && (
      paragraph.text
      || paragraph.images
      || (paragraph.imageObjects && paragraph.imageObjects.length)
      || issueMap.has(paragraph.index)
    )
  );
}

function renderDocumentPage(page, issueMap) {
  return `
    <article class="document-page" data-document-page="${page.number}">
      ${page.paragraphs.length
        ? page.paragraphs.map(p => renderDocumentParagraph(p, issueMap.get(p.index) || [])).join("")
        : `<div class="document-empty">Пустой лист по явному разрыву</div>`}
    </article>
  `;
}

function renderDocumentParagraph(paragraph, entries) {
  const sortedEntries = sortIssueEntriesBySeverity(entries);
  const topSeverity = sortedEntries[0] ? sortedEntries[0].issue.severity : "";
  const activeEntry = sortedEntries.find(entry =>
    entry.issue.id === state.activeIssueId && entry.exampleIndex === getIssueExampleCursor(entry.issue)
  );
  const active = Boolean(activeEntry);
  const classes = [
    "document-paragraph",
    paragraph.role ? `role-${paragraph.role}` : "",
    paragraph.inTable ? "in-table" : "",
    paragraph.isTitlePage ? "title-page" : "",
    sortedEntries.length ? "has-issue" : "",
    topSeverity,
    active ? "active" : ""
  ].filter(Boolean).join(" ");

  return `
    <div class="${classes}" data-document-paragraph="${paragraph.index}" data-document-anchor="${escapeAttr(paragraph.anchorId)}">
      <div class="document-paragraph-number">${paragraph.index}</div>
      <div class="document-paragraph-body">
        ${renderParagraphTextBlock(paragraph, sortedEntries)}
        ${paragraph.imageRefs.length ? `<div data-preview-paragraph="${paragraph.index}">${renderDocumentImages(paragraph)}</div>` : renderDocumentImages(paragraph)}
        ${sortedEntries.length ? `<div class="document-issue-chips">${sortedEntries.map(entry => renderDocumentIssueChip(entry, activeEntry)).join("")}</div>` : ""}
      </div>
    </div>
  `;
}

function renderDocumentExampleNav(entry) {
  const examples = getIssueExamples(entry.issue);
  if (examples.length < 2) return "";
  return renderIssueExampleNav(entry.issue, getIssueExampleCursor(entry.issue), examples.length, "document-example-nav");
}

function renderParagraphTextBlock(paragraph, entries) {
  const text = renderParagraphText(paragraph, entries);
  return text ? `<p class="document-text">${text}</p>` : "";
}

function renderParagraphText(paragraph, entries) {
  const hasRenderedImages = paragraph.imageRefs.length > 0;
  const text = (rawParagraphText(paragraph).trim() || paragraph.text || (hasRenderedImages ? "" : (paragraph.images ? "[изображение]" : "[пустой абзац]")));
  if (!text) return "";
  const activeEntry = entries.find(entry =>
    entry.issue.id === state.activeIssueId && entry.exampleIndex === getIssueExampleCursor(entry.issue)
  );
  const match = activeEntry ? findIssueTextMatch(text, activeEntry.issue, activeEntry.example) : null;
  if (!match) return escapeHtml(text);

  return [
    escapeHtml(text.slice(0, match.start)),
    `<mark class="document-inline-highlight">${escapeHtml(text.slice(match.start, match.end))}</mark>`,
    escapeHtml(text.slice(match.end))
  ].join("");
}

function findIssueTextMatch(text, issue, example = null) {
  const source = String(text || "");
  const lowerSource = source.toLowerCase();
  const minCandidateLength = example && example.anchorConfidence === "explicit" ? 4 : 18;
  const snippets = [
    example && example.snippet,
    ...issueFragmentSnippets(issue.fragment)
  ].filter(Boolean);
  for (const snippet of snippets) {
    const candidate = snippet.trim();
    if (candidate.length < minCandidateLength) continue;
    const directRange = findTextMatchRange(source, candidate);
    if (directRange) return directRange;

    const words = candidate
      .split(/\s+/)
      .filter(word => word.length > 3)
      .slice(0, 10)
      .join(" ");
    if (words.length < 18) continue;
    const wordIndex = lowerSource.indexOf(words.toLowerCase());
    if (wordIndex >= 0) {
      return { start: wordIndex, end: wordIndex + words.length };
    }
  }
  if (shouldHighlightWholeExplicitExample(issue, example, source)) {
    return { start: 0, end: source.length };
  }
  return null;
}

function findTextMatchRange(source, candidate) {
  const directIndex = source.toLowerCase().indexOf(candidate.toLowerCase());
  if (directIndex >= 0) {
    return { start: directIndex, end: directIndex + candidate.length };
  }

  const sourceIndex = buildNormalizedSearchIndex(source);
  const candidateText = buildNormalizedSearchIndex(candidate).text;
  if (candidateText.length < 4) return null;
  const normalizedIndex = sourceIndex.text.indexOf(candidateText);
  if (normalizedIndex < 0) return null;

  const start = sourceIndex.map[normalizedIndex];
  const endMapIndex = normalizedIndex + candidateText.length - 1;
  const end = sourceIndex.map[endMapIndex] + 1;
  return Number.isFinite(start) && Number.isFinite(end) && end > start ? { start, end } : null;
}

function buildNormalizedSearchIndex(text) {
  const source = String(text || "").replace(/\u00a0/g, " ");
  const chars = [];
  const map = [];
  let lastWasSpace = false;

  for (let i = 0; i < source.length; i++) {
    const char = source[i];
    if (/\s/.test(char)) {
      if (chars.length && !lastWasSpace) {
        chars.push(" ");
        map.push(i);
        lastWasSpace = true;
      }
      continue;
    }
    chars.push(char.toLowerCase());
    map.push(i);
    lastWasSpace = false;
  }

  if (chars[chars.length - 1] === " ") {
    chars.pop();
    map.pop();
  }

  return { text: chars.join(""), map };
}

function shouldHighlightWholeExplicitExample(issue, example, source) {
  return Boolean(
    issue
    && issue.rule === "FIGURE_REFERENCE_BEFORE"
    && example
    && example.anchorConfidence === "explicit"
    && /^(рис\.?|рисунок)\s*\d/i.test(normalizeCaptionText(source))
  );
}

function renderDocumentImages(paragraph) {
  const images = Array.isArray(paragraph.imageObjects) ? paragraph.imageObjects : [];
  if (images.length) {
    return `
      <div class="document-image-list">
        ${images.map((image, index) => `
          <img
            class="document-image"
            src="${escapeAttr(image.src)}"
            alt="${escapeAttr(`Изображение ${index + 1} из абзаца ${paragraph.index}`)}"
            loading="lazy"
          >
        `).join("")}
      </div>
    `;
  }
  return paragraph.images ? `<div class="document-image-marker">Изображений: ${paragraph.images}</div>` : "";
}

function renderDocumentIssueChip(entry, activeEntry = null) {
  const isActive = activeEntry
    && activeEntry.issue.id === entry.issue.id
    && activeEntry.exampleIndex === entry.exampleIndex;
  const chipTitle = getDocumentIssueChipTitle(entry);
  return `
    <span class="document-issue-entry">
      <button
        class="document-issue-chip ${entry.issue.severity}"
        type="button"
        data-document-issue-id="${escapeAttr(entry.issue.id)}"
        data-document-example-index="${entry.exampleIndex}"
        title="${escapeAttr(chipTitle)}"
      >${escapeHtml(shorten(entry.issue.rule, 32))}</button>
      ${isActive ? renderDocumentExampleNav(entry) : ""}
    </span>
  `;
}

function getDocumentIssueChipTitle(entry) {
  const snippet = entry && entry.example && entry.example.snippet
    ? entry.example.snippet
    : issueFragmentSnippets(entry.issue.fragment)[0] || "";
  return snippet
    ? `${entry.issue.title}\n${shorten(snippet, 220)}`
    : entry.issue.title;
}

function renderDocumentInspector() {
  const activeIssue = state.activeIssueId ? getIssueById(state.activeIssueId) : null;
  if (!activeIssue || !isNavigableIssue(activeIssue)) {
    els.documentInspector.innerHTML = `<div class="document-empty">Нет замечаний с точной привязкой к абзацу.</div>`;
    return;
  }

  const activeExample = getActiveIssueExample(activeIssue);
  const examples = getIssueExamples(activeIssue);
  const section = activeExample && activeExample.section ? activeExample.section : activeIssue.section;
  const fragment = activeExample && activeExample.snippet ? activeExample.snippet : activeIssue.fragment;

  els.documentInspector.innerHTML = `
    <h3>${escapeHtml(activeIssue.title)}</h3>
    <div class="document-meta">
      <span>${escapeHtml(activeIssue.rule)}</span> ${requirementLink(activeIssue)}
      <span>${severityLabel(activeIssue.severity)}</span>
      <span>абзац ${Number(activeExample.paragraphIndex)}</span>
      <span>уверенность: ${confidenceLabel(activeIssue.confidence)}</span>
    </div>
    ${section ? `<p><strong>Раздел:</strong> ${escapeHtml(shorten(section, 120))}</p>` : ""}
    ${activeIssue.requirement ? `<p><strong>Требование</strong> · ${escapeHtml(activeIssue.requirement)}</p>` : ""}
    <p>${escapeHtml(activeIssue.message)}</p>
    ${fragment ? `<div class="fragment">${escapeHtml(fragment)}</div>` : ""}
    <p><strong>Как исправить:</strong> ${escapeHtml(activeIssue.recommendation)}</p>
  `;
}
