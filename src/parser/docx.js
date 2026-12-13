async function parseDocx(zip) {
  const required = ["word/document.xml", "word/styles.xml"];
  for (const name of required) {
    if (!zip.has(name)) throw new Error(`В DOCX не найден ${name}.`);
  }

  const xmlText = {
    document: await zip.text("word/document.xml"),
    styles: await zip.text("word/styles.xml"),
    numbering: zip.has("word/numbering.xml") ? await zip.text("word/numbering.xml") : "",
    settings: zip.has("word/settings.xml") ? await zip.text("word/settings.xml") : "",
    rels: zip.has("word/_rels/document.xml.rels") ? await zip.text("word/_rels/document.xml.rels") : ""
  };

  const xml = {
    document: parseXml(xmlText.document, "word/document.xml"),
    styles: parseXml(xmlText.styles, "word/styles.xml"),
    numbering: xmlText.numbering ? parseXml(xmlText.numbering, "word/numbering.xml") : null,
    settings: xmlText.settings ? parseXml(xmlText.settings, "word/settings.xml") : null,
    rels: xmlText.rels ? parseXml(xmlText.rels, "word/_rels/document.xml.rels") : null
  };

  const styleInfo = parseStyles(xml.styles);
  const rels = parseRels(xml.rels);
  const numbering = parseNumbering(xml.numbering);
  const formattingReader = createFormattingReader({ xml });
  const paragraphs = parseParagraphs(xml.document, styleInfo, numbering, rels, formattingReader);
  const bibliography = assignSections(paragraphs);

  const sections = await parseSections(xml.document, rels, zip, paragraphs, formattingReader);
  const media = await collectDocumentMedia(zip, xml.document, xmlText.document);
  const tables = parseTables(xml.document, paragraphs);
  const bodyText = paragraphs.map(p => p.text).filter(Boolean).join("\n");
  const headings = paragraphs.filter(isStructuralHeading);

  return {
    zip,
    xmlText,
    xml,
    styles: styleInfo,
    formattingReader,
    rels,
    numbering,
    paragraphs,
    bibliography,
    imageObjectUrls: [],
    previewPromise: null,
    previewUrls: new Map(),
    previewError: "",
    sections,
    media,
    tables,
    bodyText,
    headings
  };
}

function parseXml(text, name) {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  const parserError = doc.getElementsByTagName("parsererror")[0];
  if (parserError) throw new Error(`Ошибка XML в ${name}: ${parserError.textContent.slice(0, 160)}`);
  return doc;
}

function parseRels(relsDoc) {
  const result = new Map();
  if (!relsDoc) return result;
  Array.from(relsDoc.getElementsByTagNameNS(PK_REL_NS, "Relationship")).forEach(rel => {
    result.set(rel.getAttribute("Id"), {
      type: rel.getAttribute("Type") || "",
      target: rel.getAttribute("Target") || ""
    });
  });
  return result;
}

function parseStyles(stylesDoc) {
  const defaults = {
    run: readRunProps(firstDesc(stylesDoc, "docDefaults") ? firstDesc(firstDesc(stylesDoc, "docDefaults"), "rPr") : null),
    paragraph: readParagraphProps(firstDesc(stylesDoc, "docDefaults") ? firstDesc(firstDesc(stylesDoc, "docDefaults"), "pPr") : null)
  };
  const byId = new Map();
  Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style")).forEach(style => {
    const id = attr(style, "styleId");
    if (!id) return;
    byId.set(id, {
      id,
      type: attr(style, "type"),
      name: valueOf(firstChild(style, "name")) || id,
      basedOn: valueOf(firstChild(style, "basedOn")),
      run: readRunProps(firstChild(style, "rPr")),
      paragraph: readParagraphProps(firstChild(style, "pPr"))
    });
  });
  return { defaults, byId };
}

function parseNumbering(numberingDoc) {
  const numToAbstract = new Map();
  const abstracts = new Map();
  const overrides = new Map();
  if (!numberingDoc) return { numToAbstract, abstracts, overrides };

  Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "num")).forEach(num => {
    const id = attr(num, "numId");
    const abs = firstChild(num, "abstractNumId");
    if (id && abs) numToAbstract.set(id, valueOf(abs));
    if (!id) return;
    const levelOverrides = new Map();
    Array.from(num.childNodes || []).forEach(child => {
      if (child.namespaceURI !== W_NS || child.localName !== "lvlOverride") return;
      const ilvl = attr(child, "ilvl") || "0";
      const startOverride = valueOf(firstChild(child, "startOverride"));
      const levelNode = firstChild(child, "lvl");
      levelOverrides.set(ilvl, {
        ...(levelNode ? readNumberingLevel(levelNode) : {}),
        ...(startOverride ? { start: startOverride } : {})
      });
    });
    if (levelOverrides.size) overrides.set(id, levelOverrides);
  });

  Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "abstractNum")).forEach(abs => {
    const id = attr(abs, "abstractNumId");
    const levels = new Map();
    Array.from(abs.getElementsByTagNameNS(W_NS, "lvl")).forEach(lvl => {
      const ilvl = attr(lvl, "ilvl");
      levels.set(ilvl, readNumberingLevel(lvl));
    });
    abstracts.set(id, levels);
  });

  return { numToAbstract, abstracts, overrides };
}

function readNumberingLevel(levelNode) {
  return {
    format: valueOf(firstChild(levelNode, "numFmt")),
    text: valueOf(firstChild(levelNode, "lvlText")),
    start: valueOf(firstChild(levelNode, "start")),
    suffix: valueOf(firstChild(levelNode, "suff")),
    restart: valueOf(firstChild(levelNode, "lvlRestart"))
  };
}

function parseParagraphs(documentXml, styles, numbering, rels, formattingReader) {
  const paragraphNodes = Array.from(documentXml.getElementsByTagNameNS(W_NS, "p"));
  const paragraphs = [];
  let tableDepth = 0;
  const fields = [];

  paragraphNodes.forEach((p, index) => {
    tableDepth = hasAncestor(p, "tbl") ? 1 : 0;
    const pPr = firstChild(p, "pPr");
    const formatting = formattingReader.read(p);
    const styleId = formatting.styleId;
    const styleName = styleId && styles.byId.has(styleId) ? styles.byId.get(styleId).name : "";
    const pDirect = readParagraphProps(pPr);
    const pEffective = formatting.paragraph;
    const runs = parseRuns(p, formatting);
    const rawText = formatting.rawText.replace(/\u00a0/g, " ");
    const text = rawText.replace(/\s+/g, " ").trim();
    const ilvl = pEffective.ilvl === undefined ? "" : String(pEffective.ilvl);
    const numId = pEffective.numId === undefined ? "" : String(pEffective.numId);
    const hasNumbering = Boolean(numId && numId !== "0");
    const numberingInfo = getNumberingInfo(numbering, numId, ilvl);
    const imageRefs = extractParagraphImageRefs(p, rels);
    const images = imageRefs.length || countDesc(p, "drawing") + countDesc(p, "pict");
    const pageBreakBefore = pEffective.pageBreakBefore === true;
    const hardPageBreak = Boolean(Array.from(p.getElementsByTagNameNS(W_NS, "br")).some(br => attr(br, "type") === "page"));
    const role = classifyParagraph(text, styleName, styleId, tableDepth, images);
    const runSummary = summarizeRuns(runs);
    const sectionBreak = Boolean(firstDesc(p, "sectPr"));

    paragraphs.push({
      index: index + 1,
      anchorId: `p-${index + 1}`,
      text,
      rawText,
      styleId,
      styleName,
      outlineLevel: pEffective.outlineLevel,
      role,
      inTable: tableDepth > 0,
      hasNumbering,
      ilvl,
      numId,
      numbering: numberingInfo,
      numberingKind: describeNumberingInfo(numberingInfo),
      listLabel: "",
      images,
      imageRefs,
      imageObjects: [],
      pageBreakBefore,
      hardPageBreak,
      sectionBreak,
      props: pEffective,
      directProps: pDirect,
      runs,
      runSummary,
      section: "",
      sectionKey: "",
      isTitlePage: false,
      isToc: isTocEntry(p, fields, styleName, styleId)
    });
  });

  assignListLabels(paragraphs, numbering);
  return paragraphs;
}

function isTocEntry(node, fields, styleName, styleId) {
  // A TOC field can span paragraphs and contain nested PAGEREF fields.
  let inToc = fields.some(field => field.toc);
  const isToc = code => /^\s*TOC(?:\s|\\|$)/i.test(code);
  for (const element of Array.from(node.getElementsByTagNameNS(W_NS, "*"))) {
    if (element.localName === "fldSimple" && isToc(attr(element, "instr"))) inToc = true;
    if (element.localName === "fldChar") {
      const type = attr(element, "fldCharType");
      if (type === "begin") fields.push({ code: "", toc: false });
      if (type === "end") fields.pop();
    } else if (element.localName === "instrText" && fields.length) {
      const current = fields.at(-1);
      current.code += element.textContent;
      if (isToc(current.code)) current.toc = inToc = true;
    }
  }
  return inToc || [styleName, styleId].some(name => /^(?:toc|оглавление|содержание)\s*\d+$/i.test(name));
}

function extractParagraphImageRefs(paragraph, rels) {
  const refs = [];
  const seen = new Set();
  const addRef = id => {
    if (!id || seen.has(id)) return;
    const rel = rels && rels.get(id);
    const target = rel ? resolveZipTarget("word", rel.target) : "";
    if (!target || !target.startsWith("word/media/")) return;
    seen.add(id);
    refs.push({ id, target });
  };

  Array.from(paragraph.getElementsByTagName("*")).forEach(node => {
    if (node.localName === "blip") addRef(attrNs(node, R_NS, "embed"));
    if (node.localName === "imagedata") addRef(attrNs(node, R_NS, "id"));
  });
  return refs;
}

function parseRuns(paragraph, formatting) {
  const runs = [];
  Array.from(paragraph.getElementsByTagNameNS(W_NS, "r")).forEach(r => {
    if (nearestAncestor(r, "p") !== paragraph || formatting.runProperties.get(r)?.vanish) return;
    const text = textOfNode(r).replace(/\s+/g, " ");
    if (!text.trim()) return;
    const rPr = firstChild(r, "rPr");
    const runStyleId = rPr ? valueOf(firstChild(rPr, "rStyle")) : "";
    const direct = readRunProps(rPr);
    const effective = runPropertiesForCheck(formatting.runProperties.get(r) || {}, text);
    runs.push({
      text,
      styleId: runStyleId,
      props: effective,
      directProps: direct
    });
  });
  return runs;
}

function runPropertiesForCheck(props, text) {
  const complex = props.cs === true || props.rtl === true;
  const fontSlots = complex ? [props.csFont] : [
    ...(/[\x21-\x7e]/.test(text) ? [props.ascii] : []),
    ...(/[^\x00-\x7f\s]/.test(text) ? [props.hAnsi] : [])
  ];
  const eastAsian = props.fontHint === "eastAsia" || /[\u2e80-\u9fff\uac00-\ud7af]/.test(text);
  const fonts = [...new Set(fontSlots.filter(font => typeof font === "string" && !font.startsWith("?")))];
  const size = complex ? props.szCs : props.sz;
  return {
    font: fonts.join(", "), fontFamilies: fonts,
    fontUnknown: eastAsian || !fontSlots.length || fontSlots.some(font => !font || font.startsWith("?")),
    sizePt: Number.isFinite(size) ? size : undefined,
    sizeSource: Number.isFinite(size) ? "resolved" : "",
    bold: complex ? props.bCs : props.b,
    italic: complex ? props.iCs : props.i,
    underline: props.underline === null || props.underline === undefined ? undefined : props.underline !== "нет",
    color: typeof props.color === "string" && !props.color.startsWith("?") ? props.color : undefined,
    colorUnknown: !props.color || String(props.color).startsWith("?"),
    vertAlign: props.position
  };
}

function readRunProps(rPr) {
  if (!rPr) return {};
  const fonts = firstChild(rPr, "rFonts");
  const sz = firstChild(rPr, "sz");
  const szCs = firstChild(rPr, "szCs");
  const color = firstChild(rPr, "color");
  return compactProps({
    font: fonts ? (attr(fonts, "ascii") || attr(fonts, "hAnsi") || attr(fonts, "cs") || attr(fonts, "eastAsia")) : undefined,
    fontAscii: fonts ? attr(fonts, "ascii") : undefined,
    fontHAnsi: fonts ? attr(fonts, "hAnsi") : undefined,
    fontCs: fonts ? attr(fonts, "cs") : undefined,
    sizePt: sz ? Number(valueOf(sz)) / 2 : (szCs ? Number(valueOf(szCs)) / 2 : undefined),
    sizePtCs: szCs ? Number(valueOf(szCs)) / 2 : undefined,
    color: color ? valueOf(color) : undefined,
    bold: readToggleProp(firstChild(rPr, "b")),
    italic: readToggleProp(firstChild(rPr, "i")),
    underline: readUnderlineProp(firstChild(rPr, "u")),
    vertAlign: valueOf(firstChild(rPr, "vertAlign"))
  });
}

function readToggleProp(node) {
  if (!node) return undefined;
  const value = valueOf(node);
  if (value === "0" || value === "false" || value === "off") return false;
  return true;
}

function readUnderlineProp(node) {
  if (!node) return undefined;
  const value = valueOf(node);
  if (value === "none" || value === "0" || value === "false" || value === "off") return false;
  return true;
}

function readParagraphProps(pPr) {
  if (!pPr) return {};
  const spacing = firstChild(pPr, "spacing");
  const ind = firstChild(pPr, "ind");
  const jc = firstChild(pPr, "jc");
  const numPr = firstChild(pPr, "numPr");
  return compactProps({
    align: jc ? valueOf(jc) : undefined,
    line: spacing ? numberOrUndefined(attr(spacing, "line")) : undefined,
    lineRule: spacing ? attr(spacing, "lineRule") : undefined,
    beforePt: spacing && attr(spacing, "before") ? Number(attr(spacing, "before")) / 20 : undefined,
    afterPt: spacing && attr(spacing, "after") ? Number(attr(spacing, "after")) / 20 : undefined,
    beforeAutoSpacing: spacing ? attr(spacing, "beforeAutospacing") : undefined,
    afterAutoSpacing: spacing ? attr(spacing, "afterAutospacing") : undefined,
    firstLineMm: ind && attr(ind, "firstLine") ? twipsToMm(Number(attr(ind, "firstLine"))) : undefined,
    hangingMm: ind && attr(ind, "hanging") ? twipsToMm(Number(attr(ind, "hanging"))) : undefined,
    leftMm: ind && attr(ind, "left") ? twipsToMm(Number(attr(ind, "left"))) : undefined,
    rightMm: ind && attr(ind, "right") ? twipsToMm(Number(attr(ind, "right"))) : undefined,
    numId: numPr && firstChild(numPr, "numId") ? valueOf(firstChild(numPr, "numId")) : undefined,
    ilvl: numPr && firstChild(numPr, "ilvl") ? valueOf(firstChild(numPr, "ilvl")) : undefined,
    outlineLevel: numberOrUndefined(valueOf(firstChild(pPr, "outlineLvl")))
  });
}

function classifyParagraph(text, styleName, styleId, inTable, images) {
  const normalized = normalizeHeading(text);
  if (!text && images) return "image";
  if (!text) return "empty";
  if (inTable) return "tableText";
  if (/heading|заголовок/i.test(styleName) || /^Heading/i.test(styleId)) return "heading";
  if (MAIN_SECTIONS.test(normalized) || isSourcesSection(normalized)) return "section";
  if (/^(?:рисунок|таблица)\s*\d+(?:\.\d+)*\s+(?:показывает|содержит|иллюстрирует|демонстрирует|представляет|отражает|приведен[ао]?|приведён[ао]?)(?=\s|[.,]|$)/iu.test(text)) return "body";
  if (/^(рис\.?|рисунок)\s*\d+/i.test(text)) return "figureCaption";
  if (/^таблица\s*\d+/i.test(text)) return "tableCaption";
  if (isAppendixHeading(text)) return "section";
  return "body";
}

function paragraphHeadingText(p) {
  return normalizeHeading(addVisibleListLabel(p.text, p));
}

function isStructuralHeading(p) {
  return !p.inTable && !p.isToc && !p.isTitlePage && ["heading", "section"].includes(p.role);
}

function refineParagraphRoles(paragraphs, bibliography) {
  paragraphs.forEach((p, index) => {
    if (p.inTable || p.isToc || p.isTitlePage) return;
    if (isCenteredAlignment(p.props.align) && p.role === "body" && p.text &&
        paragraphs[index - 1]?.role === "tableCaption" && paragraphs[index + 1]?.inTable) {
      p.role = "tableSubtitle";
      return;
    }
    if (index === bibliography.start) { p.role = "section"; return; }
    if (bibliography.start >= 0 && index > bibliography.start && index < bibliography.end) {
      p.role = "body";
      return;
    }
    if (Number.isInteger(p.outlineLevel) && p.outlineLevel >= 0 && p.outlineLevel < 9) p.role = "heading";
    if (p.role !== "body" || p.hasNumbering || p.text.length > 180 || /[.!?;:]$/.test(p.text)) return;
    const numbered = p.text.match(/^(\d+(?:\.\d+)*)\.?\s+\S/);
    if (numbered && (numbered[1].includes(".") || /^\d+\s+[А-ЯЁA-Z]/u.test(p.text)
      || isParagraphBold(p) || isCenteredAlignment(p.props.align))) p.role = "heading";
    if (/^глава\s+\d+(?:\s|\.|$)/iu.test(p.text)) p.role = "heading";
  });
}

function assignSections(paragraphs) {
  const tocIndex = paragraphs.findIndex(p => !p.inTable && /^(содержание|оглавление)$/i.test(normalizeHeading(p.text)));
  const introductions = paragraphs.filter(p => !p.inTable && !p.isToc && p.index - 1 > tocIndex && /^введение$/i.test(normalizeHeading(p.text)));
  // In manually typed contents, “Введение” often appears twice without page numbers.
  const intro = tocIndex >= 0 && introductions.length > 1 ? introductions[1] : introductions[0];
  const introIndex = intro ? intro.index - 1 : -1;
  let tocEnd = introIndex;
  if (tocIndex >= 0 && introIndex < 0) {
    tocEnd = paragraphs.findIndex((p, i) => i > tocIndex && !p.isToc && !p.inTable &&
      (p.pageBreakBefore || paragraphs[i - 1].hardPageBreak || p.role === "heading" || p.outlineLevel === 0));
  }
  if (tocIndex >= 0 && introductions.length === 1 && intro.role === "section" &&
      !intro.pageBreakBefore && !paragraphs[introIndex - 1]?.hardPageBreak) {
    // When the introduction is missing, a bare contents entry can precede the first real heading.
    const nextHeading = paragraphs.findIndex((p, i) => i > introIndex && !p.isToc && !p.inTable &&
      (p.pageBreakBefore || paragraphs[i - 1].hardPageBreak || p.role === "heading"));
    if (nextHeading > introIndex + 1) {
      const rows = paragraphs.slice(introIndex + 1, nextHeading).filter(p => p.text);
      if (rows.length && rows.every(p => p.isToc || /^(?:\d+(?:\.\d+)*\.?\s|глава\s+\d+|заключение|список\s)/iu.test(p.text))) {
        tocEnd = nextHeading;
      }
    }
  }
  const titleEndIndex = detectTitlePageEndIndex(paragraphs, tocIndex, introIndex);
  let current = "До основного текста";
  let currentKey = "front";

  paragraphs.forEach((p, i) => {
    p.isTitlePage = i <= titleEndIndex;
    p.isToc = i !== tocIndex && (p.isToc || (tocIndex >= 0 && i > tocIndex && i < tocEnd));
  });
  const bibliography = locateBibliography(paragraphs);
  refineParagraphRoles(paragraphs, bibliography);

  paragraphs.forEach((p, i) => {
    const heading = paragraphHeadingText(p);
    const chapterMatch = heading.match(/^(?:глава\s+)?(\d+)(?:\.\d+)*\.?\s+\S/u);
    if (isStructuralHeading(p) && (MAIN_SECTIONS.test(heading) || i === bibliography.start || i === bibliography.end || chapterMatch || isAppendixHeading(p.text))) {
      current = p.text || current;
      currentKey = chapterMatch ? `chapter-${chapterMatch[1]}` : heading.toLowerCase();
    }
    p.section = current;
    p.sectionKey = currentKey;
  });
  return bibliography;
}

function detectTitlePageEndIndex(paragraphs, tocIndex, introIndex) {
  const kostromaIndex = paragraphs.findIndex(p => /^кострома(?:\s|$)/iu.test(normalizeHeading(p.text)));
  const firstBreakIndex = paragraphs.findIndex((p, index) => index > 0 && (p.pageBreakBefore || paragraphs[index - 1].hardPageBreak));
  const boundaries = [tocIndex, introIndex, firstBreakIndex].filter(index => index >= 0);
  if (kostromaIndex >= 0) boundaries.push(kostromaIndex + 1);
  return boundaries.length ? Math.min(...boundaries) - 1 : -1;
}

async function parseSections(documentXml, rels, zip, paragraphs, formattingReader) {
  const paragraphNodes = Array.from(documentXml.getElementsByTagNameNS(W_NS, "p"));
  const paragraphIndexes = new Map(paragraphNodes.map((node, index) => [node, index + 1]));
  const sectPrs = Array.from(documentXml.getElementsByTagNameNS(W_NS, "sectPr"))
    .filter(node => node.parentNode.localName === "body" || (node.parentNode.localName === "pPr" && node.parentNode.parentNode.localName === "p"));
  const sections = [];
  let startParagraphIndex = 1;
  for (const sectPr of sectPrs) {
    const endParagraphIndex = paragraphIndexes.get(nearestAncestor(sectPr, "p")) || paragraphNodes.length;
    for (let index = startParagraphIndex - 1; index < endParagraphIndex; index++) {
      if (paragraphs[index]) paragraphs[index].wordSectionIndex = sections.length;
    }
    const pgMar = firstChild(sectPr, "pgMar");
    const pgSz = firstChild(sectPr, "pgSz");
    const footerRefs = Array.from(sectPr.getElementsByTagNameNS(W_NS, "footerReference")).map(ref => {
      const id = attrNs(ref, R_NS, "id");
      const rel = rels.get(id);
      return {
        type: attr(ref, "type") || "default",
        id,
        target: rel ? normalizeWordTarget(rel.target) : "",
        pageAlignments: [],
        literalText: ""
      };
    });

    for (const footer of footerRefs) {
      if (footer.target && zip.has(footer.target)) {
        const footerDoc = parseXml(await zip.text(footer.target), footer.target);
        for (const p of Array.from(footerDoc.getElementsByTagNameNS(W_NS, "p"))) {
          if (hasPageNumberField(p)) {
            footer.pageAlignments.push(formattingReader.read(p).paragraph.align || "");
          } else {
            const text = formattingReader.read(p).rawText.trim();
            if (!footer.literalText && /\b\d+\b/u.test(text)) footer.literalText = shorten(text, 160);
          }
        }
      }
    }

    sections.push({
      index: sections.length + 1,
      startParagraphIndex,
      endParagraphIndex,
      titlePageDifferentFirst: readToggleProp(firstChild(sectPr, "titlePg")) === true,
      pageSize: pgSz ? {
        widthMm: twipsToMm(Number(attr(pgSz, "w"))),
        heightMm: twipsToMm(Number(attr(pgSz, "h"))),
        orient: attr(pgSz, "orient") || "portrait"
      } : null,
      margins: pgMar ? {
        topMm: twipsToMm(Number(attr(pgMar, "top"))),
        rightMm: twipsToMm(Number(attr(pgMar, "right"))),
        bottomMm: twipsToMm(Number(attr(pgMar, "bottom"))),
        leftMm: twipsToMm(Number(attr(pgMar, "left")))
      } : null,
      footerRefs
    });
    startParagraphIndex = endParagraphIndex + 1;
  }
  return sections;
}

function parseTables(documentXml, paragraphs) {
  const tableNodes = Array.from(documentXml.getElementsByTagNameNS(W_NS, "tbl"))
    .filter(tbl => !hasAncestor(tbl, "tbl"));
  const paragraphNodes = Array.from(documentXml.getElementsByTagNameNS(W_NS, "p"));
  const indexes = new Map(paragraphNodes.map((node, i) => [node, i + 1]));
  return tableNodes.map((tbl, index) => {
    const tableParagraphIndexes = Array.from(tbl.getElementsByTagNameNS(W_NS, "p"))
      .filter(pNode => nearestAncestor(pNode, "tbl") === tbl)
      .map(pNode => indexes.get(pNode))
      .filter(paragraphIndex => paragraphIndex > 0);
    const tableParagraphs = tableParagraphIndexes
      .map(paragraphIndex => paragraphs[paragraphIndex - 1])
      .filter(Boolean);
    const anchorParagraph = tableParagraphs.find(p => p.text || p.images) || tableParagraphs[0] || null;
    const paragraphIndex = anchorParagraph ? anchorParagraph.index : 0;
    const section = anchorParagraph && anchorParagraph.section
      ? anchorParagraph.section
      : findNearestSectionBefore(paragraphs, paragraphIndex);
    return {
      index: index + 1,
      paragraphIndex,
      paragraphIndexes: tableParagraphIndexes,
      anchorId: anchorParagraph ? anchorParagraph.anchorId : "",
      anchorText: anchorParagraph ? anchorParagraph.text : "",
      section,
      wordSectionIndex: anchorParagraph ? anchorParagraph.wordSectionIndex : undefined,
      widthInfo: readTableWidthInfo(tbl),
      preview: tableParagraphs.map(p => p.text).join(" ").trim().slice(0, 160)
    };
  });
}

function findNearestSectionBefore(paragraphs, paragraphIndex) {
  for (let i = Number(paragraphIndex) - 1; i >= 0; i--) {
    if (paragraphs[i] && paragraphs[i].section) return paragraphs[i].section;
  }
  return "";
}

function readTableWidthInfo(tbl) {
  const tblPr = firstChild(tbl, "tblPr");
  const tblGrid = firstChild(tbl, "tblGrid");
  const gridCols = tblGrid
    ? Array.from(tblGrid.childNodes || []).filter(child => child.namespaceURI === W_NS && child.localName === "gridCol")
    : [];
  const gridWidthTwips = gridCols
    .map(col => Number(attr(col, "w")))
    .filter(value => Number.isFinite(value) && value > 0)
    .reduce((sum, value) => sum + value, 0);

  return {
    preferred: readTableMeasure(firstChild(tblPr, "tblW")),
    indent: readTableMeasure(firstChild(tblPr, "tblInd")),
    gridWidthMm: gridWidthTwips > 0 ? twipsToMm(gridWidthTwips) : null,
    rowWidths: readTableRowWidthMeasures(tbl),
    alignment: valueOf(firstChild(tblPr, "jc")) || ""
  };
}

function readTableRowWidthMeasures(tbl) {
  return childrenByLocalName(tbl, "tr")
    .map(tr => {
      const measures = childrenByLocalName(tr, "tc")
        .map(tc => readTableMeasure(firstChild(firstChild(tc, "tcPr"), "tcW")))
        .filter(measure => measure && measure.value !== undefined);
      return sumCompatibleTableMeasures(measures);
    })
    .filter(Boolean);
}

function sumCompatibleTableMeasures(measures) {
  if (!measures.length) return null;
  const type = measures[0].type;
  if (!measures.every(measure => measure.type === type)) return null;
  const value = measures.reduce((sum, measure) => sum + measure.value, 0);
  return {
    type,
    raw: measures.map(measure => measure.raw).join("+"),
    value
  };
}

function readTableMeasure(node) {
  if (!node) return null;
  const raw = String(attr(node, "w") || "").trim();
  const type = String(attr(node, "type") || "").trim().toLowerCase();
  const value = parseWordMeasureValue(raw);
  return {
    type: type || "dxa",
    raw,
    value
  };
}

function parseWordMeasureValue(raw) {
  const text = String(raw || "").trim().replace(",", ".");
  if (!text) return undefined;
  if (/%$/.test(text)) {
    const percent = Number(text.replace("%", ""));
    return Number.isFinite(percent) ? percent * 50 : undefined;
  }
  const value = Number(text);
  return Number.isFinite(value) ? value : undefined;
}

function isSourcesSection(text) {
  return SOURCE_HEADING.test(normalizeHeading(text));
}

function isAppendixHeading(text) {
  return /^приложени(?:е|я)(?:$|\s+(?:[а-яёa-z]|\d+)(?:$|[\s.:(–—-]))/iu.test(normalizeHeading(text));
}

function locateBibliography(paragraphs) {
  const start = paragraphs.findIndex(p => !p.inTable && !p.isTitlePage && !p.isToc && isSourcesSection(p.text));
  let end = paragraphs.length;
  if (start >= 0) {
    for (let i = start + 1; i < paragraphs.length; i++) {
      const p = paragraphs[i];
      if (p.inTable) continue;
      if (isAppendixHeading(p.text) || MAIN_SECTIONS.test(normalizeHeading(p.text)) ||
          (p.outlineLevel === 0 && !isNumericListItem(p) && p.text)) {
        end = i;
        break;
      }
    }
  }
  const content = start < 0 ? [] : paragraphs.slice(start + 1, end).filter(p => p.text);
  return { start, end, content, items: content.filter(isNumericListItem) };
}

function isNumericListItem(p) {
  return /^(?:\[\d+\]|\d+[.)]|\d+\s)/u.test(p.text || "") || isDecimalNumbering(p);
}

function isDecimalNumbering(p) {
  if (!p || !p.hasNumbering) return false;
  const format = (p.numbering && p.numbering.format || "").toLowerCase();
  return ["decimal", "decimalzero", "decimalenclosedcircle", "decimalfullwidth", "decimalhalfwidth"].includes(format);
}

function addVisibleListLabel(text, paragraph) {
  const label = String(paragraph.listLabel || "").trim();
  if (!label) return text;
  const normalizedText = String(text || "").trim();
  if (!normalizedText) return label;
  if (normalizedText === label || normalizedText.startsWith(label + " ")) return normalizedText;
  return `${label} ${normalizedText}`;
}

function wordTextPiece(piece) {
  if (piece.localName === "t") return piece.textContent || "";
  if (piece.localName === "tab") return "\t";
  if (piece.localName === "br" || piece.localName === "cr") return "\n";
  if (piece.localName === "noBreakHyphen") return "‑";
  if (piece.localName === "softHyphen") return "­";
  return "";
}

function visibleTextOfNode(node) {
  const parts = [];
  walk(node, child => {
    if (child.nodeType === Node.ELEMENT_NODE && child.namespaceURI === W_NS) parts.push(wordTextPiece(child));
  });
  return parts.join("");
}

function getNumberingInfo(numbering, numId, ilvl) {
  if (!numId) return "";
  const absId = numbering.numToAbstract.get(numId);
  const levels = absId ? numbering.abstracts.get(absId) : null;
  const baseLevel = levels ? levels.get(ilvl || "0") : null;
  const overrideLevels = numbering.overrides ? numbering.overrides.get(numId) : null;
  const overrideLevel = overrideLevels ? overrideLevels.get(ilvl || "0") : null;
  const level = baseLevel || overrideLevel ? { ...(baseLevel || {}), ...(overrideLevel || {}) } : null;
  return level ? {
    numId,
    ilvl: ilvl || "0",
    abstractNumId: absId || "",
    format: level.format || "",
    text: level.text || "",
    start: level.start || "",
    suffix: level.suffix || "",
    restart: level.restart || ""
  } : { numId, ilvl: ilvl || "0", abstractNumId: absId || "", format: "", text: "", start: "" };
}

function assignListLabels(paragraphs, numbering) {
  const states = new Map();
  paragraphs.forEach(paragraph => {
    if (!paragraph.hasNumbering || !paragraph.numbering) return;
    const level = Math.max(0, Math.min(8, Number(paragraph.ilvl) || 0));
    const state = states.get(paragraph.numId) || Array(9).fill(undefined);

    for (let index = 0; index < level; index++) {
      if (state[index] !== undefined) continue;
      const parentInfo = getNumberingInfo(numbering, paragraph.numId, String(index));
      state[index] = numberingStart(parentInfo);
    }

    const start = numberingStart(paragraph.numbering);
    state[level] = state[level] === undefined ? start : state[level] + 1;
    for (let index = level + 1; index < state.length; index++) state[index] = undefined;
    states.set(paragraph.numId, state);

    const template = paragraph.numbering.text || `%${level + 1}.`;
    let label = template.replace(/%([1-9])/g, (match, rawLevel) => {
      const referencedLevel = Number(rawLevel) - 1;
      const value = state[referencedLevel];
      if (value === undefined) return match;
      const referencedInfo = getNumberingInfo(numbering, paragraph.numId, String(referencedLevel));
      return formatNumberingValue(value, referencedInfo && referencedInfo.format);
    });
    if ((paragraph.numbering.format || "").toLowerCase() === "bullet") {
      label = normalizeMarkdownBullet(label);
    }
    paragraph.listLabel = label.trim();
  });
}

function numberingStart(info) {
  const value = Number(info && info.start);
  return Number.isFinite(value) && value > 0 ? value : 1;
}

function formatNumberingValue(value, format) {
  const kind = String(format || "decimal").toLowerCase();
  if (kind === "decimalzero") return String(value).padStart(2, "0");
  if (kind === "lowerletter") return alphabeticNumber(value, "abcdefghijklmnopqrstuvwxyz");
  if (kind === "upperletter") return alphabeticNumber(value, "ABCDEFGHIJKLMNOPQRSTUVWXYZ");
  if (kind === "russianlower") return alphabeticNumber(value, "абвгдежзийклмнопрстуфхцчшщэюя");
  if (kind === "russianupper") return alphabeticNumber(value, "АБВГДЕЖЗИЙКЛМНОПРСТУФХЦЧШЩЭЮЯ");
  if (kind === "lowerroman") return romanNumber(value).toLowerCase();
  if (kind === "upperroman") return romanNumber(value);
  return String(value);
}

function alphabeticNumber(value, alphabet) {
  let number = Math.max(1, Number(value) || 1);
  let result = "";
  while (number > 0) {
    number -= 1;
    result = alphabet[number % alphabet.length] + result;
    number = Math.floor(number / alphabet.length);
  }
  return result;
}

function romanNumber(value) {
  let number = Math.max(1, Math.min(3999, Number(value) || 1));
  const parts = [[1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"], [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]];
  let result = "";
  parts.forEach(([amount, digits]) => {
    while (number >= amount) {
      result += digits;
      number -= amount;
    }
  });
  return result;
}

function normalizeMarkdownBullet(label) {
  const marker = String(label || "").replace(/\uF0B7/g, "•").trim();
  return /^[-–—•◦▪‒]$/.test(marker) ? marker : "•";
}

function describeNumberingInfo(info) {
  if (!info) return "";
  return `${info.format || ""} ${info.text || ""}`.trim();
}
