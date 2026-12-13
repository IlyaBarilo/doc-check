function markdownNumericAttribute(node, name) {
  const raw = node ? attr(node, name) : "";
  return raw !== "" && Number.isFinite(Number(raw)) ? Number(raw) : undefined;
}

function markdownFormatNumber(value, divisor = 1) {
  return typeof value === "number" && Number.isFinite(value) ? String(Number((value / divisor).toFixed(3))) : "?";
}

function markdownIndexRanges(indexes) {
  const ranges = [];
  for (let i = 0; i < indexes.length; i++) {
    const start = indexes[i];
    let end = start;
    while (indexes[i + 1] === end + 1) end = indexes[++i];
    ranges.push(start === end ? String(start) : `${start}–${end}`);
  }
  return ranges.join(", ");
}

function markdownDescribeFormat(format) {
  return Object.entries(format).map(([key, value]) => `${key}: ${value}`).join("; ");
}

function markdownParagraphFormatLayer(node) {
  const result = readParagraphProps(node);
  const spacing = firstChild(node, "spacing");
  const ind = firstChild(node, "ind");
  for (const key of ["beforeLines", "afterLines"]) {
    const value = markdownNumericAttribute(spacing, key);
    if (value !== undefined) result[key] = value;
  }
  for (const key of ["firstLineChars", "hangingChars", "leftChars", "rightChars", "start", "end", "startChars", "endChars"]) {
    const value = markdownNumericAttribute(ind, key);
    if (value !== undefined) result[key] = value;
  }
  for (const key of ["contextualSpacing", "pageBreakBefore", "keepNext", "keepLines", "bidi"]) {
    const value = readToggleProp(firstChild(node, key));
    if (value !== undefined) result[key] = value;
  }
  return result;
}

function markdownRunFormatLayer(node) {
  const result = {};
  const fonts = firstChild(node, "rFonts");
  // A direct font replaces an inherited theme reference in the same slot, and vice versa.
  for (const slot of ["ascii", "hAnsi", "eastAsia", "cs"]) {
    const theme = attr(fonts, slot === "cs" ? "cstheme" : `${slot}Theme`);
    const font = attr(fonts, slot);
    if (theme || font) result[slot === "cs" ? "csFont" : slot] = theme ? `? (тема ${theme})` : font;
  }
  if (attr(fonts, "hint")) result.fontHint = attr(fonts, "hint");
  for (const name of ["sz", "szCs"]) {
    const value = markdownNumericAttribute(firstChild(node, name), "val");
    if (value !== undefined) result[name] = value / 2;
  }
  for (const name of ["b", "i", "bCs", "iCs", "strike", "cs", "rtl", "vanish", "caps", "smallCaps"]) {
    const value = readToggleProp(firstChild(node, name));
    if (value !== undefined) result[name] = value;
  }
  const underline = firstChild(node, "u");
  if (underline) result.underline = readUnderlineProp(underline) ? (valueOf(underline) || "single") : "нет";
  const color = firstChild(node, "color");
  if (color) result.color = attr(color, "themeColor") ? `? (тема ${attr(color, "themeColor")})` : (valueOf(color) || null);
  const position = firstChild(node, "vertAlign");
  if (position) result.position = valueOf(position) || null;
  return result;
}

function markdownDescribeParagraphFormat(props) {
  const bool = value => value === true ? "да" : value === false ? "нет" : "?";
  const indent = (twips, chars, millimeters) => chars !== undefined
    ? `${markdownFormatNumber(chars, 100)} симв.`
    : twips !== undefined ? `${markdownFormatNumber(twips, 1440 / 25.4)} мм` : `${markdownFormatNumber(millimeters)} мм`;
  const gap = side => {
    const auto = props[`${side}AutoSpacing`];
    if (["1", "true", "on"].includes(auto)) return "авто";
    if (auto === null) return "?";
    return props[`${side}Lines`] !== undefined ? `${markdownFormatNumber(props[`${side}Lines`], 100)} строки` : `${markdownFormatNumber(props[`${side}Pt`])} пт`;
  };
  const rule = props.lineRule === undefined ? "auto" : props.lineRule;
  const line = typeof props.line !== "number" ? "?"
    : rule === "auto" ? `${markdownFormatNumber(props.line, 240)} строки`
    : rule === "exact" || rule === "exactly" ? `точно ${markdownFormatNumber(props.line, 20)} пт`
    : rule === "atLeast" ? `не менее ${markdownFormatNumber(props.line, 20)} пт` : "?";
  const align = { left: "влево", right: "вправо", center: "по центру", both: "по ширине", start: "по началу", end: "по концу", distribute: "распределённое" };
  const firstLine = props.hangingChars !== undefined || props.hangingMm !== undefined
    ? `выступ ${indent(undefined, props.hangingChars, props.hangingMm)}`
    : indent(undefined, props.firstLineChars, props.firstLineMm);
  const values = {
    "выравнивание": align[props.align] || props.align || "?",
    "межстрочный": line, "до": gap("before"), "после": gap("after"),
    "первая строка": firstLine,
    "слева/начало": indent(props.start, props.startChars !== undefined ? props.startChars : props.leftChars, props.leftMm),
    "справа/конец": indent(props.end, props.endChars !== undefined ? props.endChars : props.rightChars, props.rightMm)
  };
  for (const [key, label] of [["contextualSpacing", "не добавлять интервал между абзацами одного стиля"], ["pageBreakBefore", "разрыв перед"], ["keepNext", "связать со следующим"], ["keepLines", "не разрывать абзац"], ["bidi", "справа налево"]]) {
    if (props[key] !== undefined) values[label] = bool(props[key]);
  }
  return markdownDescribeFormat(values);
}

function markdownDescribeRunFormat(props, text = "") {
  const bool = value => value === true ? "да" : value === false ? "нет" : "?";
  const ascii = props.ascii;
  const hAnsi = props.hAnsi;
  let font = ascii === hAnsi ? (ascii || "?") : `ASCII=${ascii || "?"}, кириллица/hAnsi=${hAnsi || "?"}`;
  const complex = props.cs === true || props.rtl === true;
  if (complex) font = props.csFont || "?";
  if (props.fontHint === "eastAsia" || /[\u2e80-\u9fff\uac00-\ud7af]/.test(text)) font = `? (восточноазиатский выбор шрифта; eastAsia=${props.eastAsia || "?"})`;
  const format = {
    "шрифт": font,
    "размер": `${markdownFormatNumber(complex ? props.szCs : props.sz)} пт`,
    "полужирный": bool(complex ? props.bCs : props.b),
    "курсив": bool(complex ? props.iCs : props.i),
    "подчёркивание": props.underline || "?", "цвет": props.color || "?"
  };
  format["индекс"] = props.position || "?";
  for (const [key, label] of [["strike", "зачёркивание"], ["vanish", "скрытый"], ["caps", "все прописные"], ["smallCaps", "малые прописные"]]) {
    if (props[key] !== undefined) format[label] = bool(props[key]);
  }
  return format;
}

function createFormattingReader(parsed) {
  const notes = new Set();
  const records = new WeakMap();
  const styles = new Map();
  const defaultIds = {};
  const chains = new Map();
  const tableCache = new Map();
  const defaults = firstDesc(parsed.xml.styles, "docDefaults");
  Array.from(parsed.xml.styles?.getElementsByTagNameNS(W_NS, "style") || []).forEach(node => {
    styles.set(attr(node, "styleId"), node);
    if (["1", "true", "on"].includes(attr(node, "default"))) defaultIds[attr(node, "type")] = attr(node, "styleId");
  });
  const pKeys = ["align", "line", "lineRule", "beforePt", "afterPt", "beforeAutoSpacing", "afterAutoSpacing", "firstLineMm", "hangingMm", "leftMm", "rightMm", "beforeLines", "afterLines", "firstLineChars", "hangingChars", "leftChars", "rightChars", "start", "end", "startChars", "endChars"];
  const rKeys = ["ascii", "hAnsi", "eastAsia", "csFont", "sz", "szCs", "b", "i", "bCs", "iCs", "underline", "color", "position", "strike", "vanish", "caps", "smallCaps", "cs", "rtl", "fontHint"];
  const toggles = new Set(["b", "i", "bCs", "iCs", "strike", "vanish", "caps", "smallCaps"]);
  const getChain = id => {
    if (!id) return [];
    if (chains.has(id)) return chains.get(id);
    const result = [];
    const seen = new Set();
    let current = id;
    while (current) {
      if (seen.has(current) || !styles.has(current)) {
        result.unshift(null);
        notes.add(`Цепочка стиля ${id} не разрешена полностью: отсутствующий стиль или цикл. Неразрешённые свойства обозначены «?».`);
        break;
      }
      seen.add(current);
      const node = styles.get(current);
      result.unshift(node);
      current = valueOf(firstChild(node, "basedOn"));
    }
    chains.set(id, result);
    return result;
  };
  const applyParagraph = (target, layer) => {
    // First-line and hanging indentation are mutually exclusive across cascade layers.
    if (layer.firstLineMm !== undefined || layer.firstLineChars !== undefined || layer.hangingMm !== undefined || layer.hangingChars !== undefined) {
      for (const key of ["firstLineMm", "firstLineChars", "hangingMm", "hangingChars"]) delete target[key];
    }
    Object.assign(target, layer);
  };
  const applyRun = (target, layer, style = false) => {
    // Word style b/i are toggles; direct run b/i are absolute on/off values.
    // https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.bold
    Object.entries(layer).forEach(([key, value]) => {
      if (style && toggles.has(key)) {
        if (value === true) target[key] = target[key] === null ? null : !target[key];
        else if (value === null) target[key] = null;
      } else target[key] = value;
    });
  };
  const runLayer = markdownRunFormatLayer;
  const applyStyle = (paragraph, run, style) => {
    if (!style) {
      pKeys.forEach(key => paragraph[key] = null);
      rKeys.forEach(key => run[key] = null);
      return;
    }
    applyParagraph(paragraph, markdownParagraphFormatLayer(firstChild(style, "pPr")));
    applyRun(run, runLayer(firstChild(style, "rPr")), true);
  };
  const listLayer = paragraph => {
    const numId = paragraph.numId;
    if (!numId || numId === "0") return {};
    const unresolved = layer => {
      notes.add("Некоторые определения уровней списков отсутствуют или используют связанный стиль нумерации; их наследуемые отступы не определены.");
      for (const key of ["firstLineMm", "hangingMm", "leftMm", "rightMm"]) layer[key] = null;
      return layer;
    };
    if (!parsed.xml.numbering) return unresolved({});
    const num = Array.from(parsed.xml.numbering.getElementsByTagNameNS(W_NS, "num")).find(node => attr(node, "numId") === numId);
    const abstractId = valueOf(firstChild(num, "abstractNumId"));
    const abstract = Array.from(parsed.xml.numbering.getElementsByTagNameNS(W_NS, "abstractNum")).find(node => attr(node, "abstractNumId") === abstractId);
    const levelIndex = String(paragraph.ilvl ?? "0");
    const level = childrenByLocalName(abstract, "lvl").find(node => attr(node, "ilvl") === levelIndex);
    const override = childrenByLocalName(num, "lvlOverride").find(node => attr(node, "ilvl") === levelIndex);
    const layer = markdownParagraphFormatLayer(firstChild(level, "pPr"));
    applyParagraph(layer, markdownParagraphFormatLayer(firstChild(firstChild(override, "lvl"), "pPr")));
    if (!abstract || (!level && !firstChild(override, "lvl")) || firstChild(abstract, "numStyleLink")) return unresolved(layer);
    return layer;
  };
  const baseForTable = table => {
    if (tableCache.has(table)) return tableCache.get(table);
    const paragraph = markdownParagraphFormatLayer(firstDesc(defaults, "pPr"));
    const run = { b: false, i: false, bCs: false, iCs: false, underline: "нет", strike: false, vanish: false, caps: false, smallCaps: false, position: "baseline" };
    applyRun(run, runLayer(firstDesc(defaults, "rPr")));
    if (table) {
      const id = valueOf(firstChild(firstChild(table, "tblPr"), "tblStyle")) || defaultIds.table;
      const chain = getChain(id);
      chain.forEach(style => applyStyle(paragraph, run, style));
      chain.filter(Boolean).forEach(style => {
        Array.from(style.getElementsByTagNameNS(W_NS, "tblStylePr")).forEach(condition => {
          Object.keys(markdownParagraphFormatLayer(firstChild(condition, "pPr"))).forEach(key => paragraph[key] = null);
          Object.keys(runLayer(firstChild(condition, "rPr"))).forEach(key => run[key] = null);
        });
      });
    }
    const result = { paragraph, run };
    tableCache.set(table, result);
    return result;
  };
  return { notes, read(node) {
    if (records.has(node)) return records.get(node);
    const base = baseForTable(nearestAncestor(node, "tbl"));
    const paragraph = { ...base.paragraph };
    const run = { ...base.run };
    const pPr = firstChild(node, "pPr");
    const styleId = valueOf(firstChild(pPr, "pStyle")) || defaultIds.paragraph;
    getChain(styleId).forEach(style => applyStyle(paragraph, run, style));
    const direct = markdownParagraphFormatLayer(pPr);
    applyParagraph(paragraph, listLayer({ ...paragraph, ...direct }));
    applyParagraph(paragraph, direct);
    const runCache = new Map();
    const propsForRun = r => {
      if (runCache.has(r)) return runCache.get(r);
      const effective = { ...run };
      const rPr = firstChild(r, "rPr");
      getChain(valueOf(firstChild(rPr, "rStyle")) || defaultIds.character).forEach(style => {
        if (!style) rKeys.forEach(key => effective[key] = null);
        else applyRun(effective, runLayer(firstChild(style, "rPr")), true);
      });
      applyRun(effective, runLayer(rPr));
      runCache.set(r, effective);
      return effective;
    };
    const segments = [];
    const visible = [];
    let position = 0;
    let pendingSpace = null;
    const append = (char, format) => {
      position++;
      const key = JSON.stringify(format);
      const last = segments[segments.length - 1];
      if (last && last.key === key) { last.text += char; last.end = position; }
      else segments.push({ key, format, text: char, start: position, end: position });
    };
    Array.from(node.getElementsByTagNameNS(W_NS, "*")).forEach(piece => {
      if (nearestAncestor(piece, "p") !== node) return;
      const owner = nearestAncestor(piece, "r");
      if (!owner) return;
      const text = wordTextPiece(piece);
      if (!text) return;
      const effective = propsForRun(owner);
      if (effective.vanish) return;
      visible.push(text);
      const format = markdownDescribeRunFormat(effective, text);
      for (const char of text) {
        if (/\s/.test(char)) { pendingSpace = format; continue; }
        if (pendingSpace && position) append(" ", pendingSpace);
        pendingSpace = null;
        append(char, format);
      }
    });
    // w:pPr/w:rPr formats the paragraph mark, not all text runs in the paragraph.
    const mark = { ...run };
    applyRun(mark, runLayer(firstChild(pPr, "rPr")));
    const record = { paragraph, segments, rawText: visible.join(""), styleId, runProperties: runCache, emptyFormat: markdownDescribeRunFormat(mark) };
    records.set(node, record);
    return record;
  } };
}
