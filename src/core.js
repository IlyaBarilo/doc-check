const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PK_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const MM_PER_TWIP = 25.4 / 1440;
const TABLE_WIDTH_TOLERANCE_MM = 2;
const PROFILE_VERSION = "1.0";
const ZIP_LIMITS = { fileBytes: 128 * 1024 * 1024, totalBytes: 512 * 1024 * 1024, entryBytes: 128 * 1024 * 1024, xmlBytes: 32 * 1024 * 1024, entries: 10000 };

function countIssues(issues) {
  return {
    critical: issues.filter(i => i.severity === "critical").length,
    warning: issues.filter(i => i.severity === "warning").length,
    manual: issues.filter(i => i.severity === "manual").length,
    insufficient: issues.filter(i => i.severity === "insufficient").length,
    info: issues.filter(i => i.severity === "info").length,
    ok: issues.filter(i => i.severity === "ok").length
  };
}

function sampleFragments(items, getter) {
  return items.slice(0, 4).map(item => "• " + shorten(getter(item), 240)).join("\n");
}

function paragraphExamples(items, getSnippet = item => (item.p || item).text) {
  return items.map(item => ({
    paragraphIndex: (item.p || item).index,
    snippet: getSnippet(item)
  }));
}

function summarizeRuns(runs) {
  const fonts = new Set();
  const sizes = new Set();
  runs.forEach(run => {
    if (run.props.font) fonts.add(run.props.font);
    if (run.props.sizePt !== undefined) sizes.add(fmt(run.props.sizePt));
  });
  return {
    fonts: Array.from(fonts).slice(0, 4),
    sizes: Array.from(sizes).slice(0, 4)
  };
}

function findSkippedNumbers(numbers) {
  const sorted = Array.from(new Set(numbers.filter(n => Number.isSafeInteger(n) && n > 0))).sort((a, b) => a - b);
  if (!sorted.length) return [];
  const missing = [];
  for (let index = 1; index < sorted.length; index++) {
    const start = sorted[index - 1] + 1;
    const end = sorted[index] - 1;
    if (start > end) continue;
    missing.push(start === end ? start : `${start}–${end}`);
    if (missing.length >= 100) { missing.push("…"); break; }
  }
  return missing;
}

function findDuplicateStrings(values) {
  const seen = new Set();
  const dup = new Set();
  values.forEach(value => {
    if (seen.has(value)) dup.add(value);
    seen.add(value);
  });
  return Array.from(dup);
}

function normalizeHeading(text) {
  return (text || "")
    .replace(/\u00a0/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[.。]+$/g, "")
    .toLowerCase();
}

function textOfNode(node) {
  return visibleTextOfNode(node);
}

function walk(node, callback) {
  callback(node);
  Array.from(node.childNodes || []).forEach(child => walk(child, callback));
}

function hasAncestor(node, localName) {
  let current = node.parentNode;
  while (current) {
    if (current.namespaceURI === W_NS && current.localName === localName) return true;
    current = current.parentNode;
  }
  return false;
}

function nearestAncestor(node, localName) {
  let current = node ? node.parentNode : null;
  while (current) {
    if (current.namespaceURI === W_NS && current.localName === localName) return current;
    current = current.parentNode;
  }
  return null;
}

function firstChild(node, localName) {
  if (!node) return null;
  return Array.from(node.childNodes || []).find(child => child.namespaceURI === W_NS && child.localName === localName) || null;
}

function childrenByLocalName(node, localName) {
  if (!node) return [];
  return Array.from(node.childNodes || []).filter(child => child.namespaceURI === W_NS && child.localName === localName);
}

function firstDesc(node, localName) {
  if (!node) return null;
  return node.getElementsByTagNameNS(W_NS, localName)[0] || null;
}

function countDesc(node, localName) {
  return node.getElementsByTagNameNS(W_NS, localName).length;
}

function attr(node, localName) {
  if (!node) return "";
  return node.getAttributeNS(W_NS, localName) || node.getAttribute(`w:${localName}`) || node.getAttribute(localName) || "";
}

function attrNs(node, ns, localName) {
  if (!node) return "";
  return node.getAttributeNS(ns, localName) || node.getAttribute(`r:${localName}`) || node.getAttribute(localName) || "";
}

function valueOf(node) {
  return attr(node, "val");
}

function numberOrUndefined(value) {
  if (value === "" || value === null || value === undefined) return undefined;
  const number = Number(value);
  return Number.isFinite(number) ? number : undefined;
}

function compactProps(props) {
  return definedOnly(props);
}

function definedOnly(obj) {
  const out = {};
  Object.entries(obj || {}).forEach(([key, value]) => {
    if (value !== undefined && value !== null && value !== "") out[key] = value;
  });
  return out;
}

function normalizeWordTarget(target) {
  if (!target) return "";
  if (target.startsWith("/")) return target.slice(1);
  return target.startsWith("word/") ? target : `word/${target}`;
}

function twipsToMm(value) {
  return value * MM_PER_TWIP;
}

function near(value, expected, tolerance) {
  return Number.isFinite(value) && Math.abs(value - expected) <= tolerance;
}

function fmt(value) {
  if (value === undefined || value === null || Number.isNaN(Number(value))) return "";
  return Number(value).toFixed(1).replace(/\.0$/, "");
}

function shorten(text, length) {
  const s = String(text || "").replace(/\s+/g, " ").trim();
  return s.length > length ? s.slice(0, length - 1) + "…" : s;
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes)) return "";
  const units = ["Б", "КБ", "МБ", "ГБ"];
  let value = bytes;
  let unit = 0;
  while (value >= 1024 && unit < units.length - 1) {
    value /= 1024;
    unit++;
  }
  return `${fmt(value)} ${units[unit]}`;
}

function severityLabel(severity) {
  return {
    critical: "Критично",
    warning: "Исправить",
    manual: "Проверить вручную",
    insufficient: "Недостаточно данных",
    info: "Рекомендация",
    ok: "OK"
  }[severity] || severity;
}

function confidenceLabel(confidence) {
  return {
    high: "высокая",
    medium: "средняя",
    low: "низкая"
  }[confidence] || confidence;
}

function escapeHtml(text) {
  return String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function escapeAttr(text) {
  return escapeHtml(text).replace(/`/g, "&#096;");
}

function escapeSelectorValue(text) {
  return String(text ?? "")
    .replace(/\\/g, "\\\\")
    .replace(/"/g, '\\"')
    .replace(/\r?\n/g, "\\a ");
}

function escapeXml(text) {
  return String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function downloadText(filename, text, mime) {
  const blob = new Blob([text], { type: mime });
  downloadBlob(filename, blob);
}

function downloadBlob(filename, blob) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function safeBaseName(name) {
  return String(name || "document").replace(/\.[^.]+$/, "").replace(/[\\/:*?"<>|]+/g, "_");
}

function stripLargeFields(report) {
  return {
    file: report.file,
    documentType: report.documentType,
    counts: report.counts,
    facts: report.facts,
    issues: report.issues
  };
}
