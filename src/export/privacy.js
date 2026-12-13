function createPersonalMask(parsed, extra = "") {
  const names = new Set();
  const surname = "[А-ЯЁ][А-ЯЁа-яё]{1,}(?:-[А-ЯЁ][А-ЯЁа-яё]+)?";
  const patronymic = "[А-ЯЁ][а-яёА-ЯЁ]+(?:вич|вна|ична|оглы|ович|ВИЧ|ВНА|ИЧНА)";
  const initials = "[А-ЯЁ]\\.\\s*(?:[А-ЯЁ]\\.)?";
  const fio = new RegExp("(?<![\\p{L}])(?:" + surname + "\\s+" + surname + "\\s+" + patronymic + "|" +
    surname + "\\s+" + patronymic + "\\s+" + surname + ")(?![\\p{L}])", "gu");
  const abbreviated = new RegExp("(?<![\\p{L}])(?:" + surname + "\\s*" + initials + "|" +
    initials + "\\s*" + surname + "(?![\\p{L}]))", "gu");
  const labelled = new RegExp("(?:ФИО|[Вв]ыполнил[аи]?|[Рр]уководитель|[Пп]роверил[аи]?|[Сс]тудент(?:ка)?|[Аа]втор)\\s*[:–—]?\\s+(" +
    surname + "\\s+" + surname + ")(?![\\p{L}])", "gu");
  const patterns = [
    /(?<![\p{L}\d._%+-])[\p{L}\d._%+-]+@[\p{L}\d.-]+\.[\p{L}]{2,}/gu,
    /(?<!\d)(?:\+?7|8)[\s(-]*\d{3}[\s)-]*\d{3}[\s-]*\d{2}[\s-]*\d{2}(?!\d)/g,
    /(?<!\d)\d{3}-\d{3}-\d{3}\s?\d{2}(?!\d)/g
  ];
  const terms = extra.split(/\r?\n/).map(markdownCompactText).filter(Boolean);
  const hide = value => value.replace(/\S/gu, "█");
  const escape = value => value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  // Remember names found in the complete paragraph, including those split across Word runs.
  let afterRole = false;
  const nameLine = new RegExp("^" + surname + "\\s+" + surname + "$", "u");
  for (const p of parsed.paragraphs) {
    if (!p.text) continue;
    if (afterRole && nameLine.test(p.text)) names.add(p.text);
    afterRole = p.isTitlePage && /(?:выполнил[аи]?|проверил[аи]?|руководитель|студент(?:ка)?|ФИО)\s*[:–—]?\s*$/iu.test(p.text);
    for (const re of [fio, abbreviated, labelled]) {
      for (const match of p.text.matchAll(re)) names.add(match[1] || match[0]);
    }
  }
  // Match a repeated surname as a word, including names with hyphens.
  const surnames = new Set();
  for (const name of names) {
    const words = name.split(/\s+/);
    const last = words.at(-1);
    const candidate = /^(?:[А-ЯЁ]\.)/.test(name) || /(?:вич|вна|ична)$/iu.test(words[1]) ? last : words[0];
    if (/^[А-ЯЁ][а-яёА-ЯЁ-]{2,}$/u.test(candidate)) surnames.add(candidate);
  }
  const literals = [...new Set([...terms, ...names])].sort((a,b) => b.length - a.length);
  const masks = [];
  for (let i = 0; i < literals.length; i += 100) {
    masks.push(new RegExp(literals.slice(i, i + 100).map(escape).join("|"), "giu"));
  }
  const familyNames = [...surnames];
  for (let i = 0; i < familyNames.length; i += 100) {
    const alternatives = familyNames.slice(i, i + 100).map(escape).join("|");
    masks.push(new RegExp("(?<![\\p{L}])(?:" + alternatives + ")(?![\\p{L}])", "giu"));
  }
  const allPatterns = [...patterns, ...masks];
  const text = value => {
    // Find all ranges in the original text so overlapping automatic and manual matches stay covered.
    const ranges = [];
    for (const pattern of allPatterns) {
      for (const match of value.matchAll(pattern)) ranges.push([match.index, match.index + match[0].length]);
    }
    if (!ranges.length) return value;
    let result = "", cursor = 0;
    for (const [start, end] of ranges.sort((a, b) => a[0] - b[0])) {
      if (end <= cursor) continue;
      if (start > cursor) result += value.slice(cursor, start);
      result += hide(value.slice(Math.max(start, cursor), end));
      cursor = end;
    }
    return result + value.slice(cursor);
  };
  const file = value => {
    const words = value.replace(/[_-]/g, " ");
    const parts = [...names].flatMap(name => name.split(/\s+/)).filter(word => word.length > 2);
    if (parts.some(word => words.toLowerCase().includes(word.toLowerCase())) ||
        [fio, abbreviated, labelled].some(re => words.match(re)) || text(words) !== words || text(value) !== value) {
      return "document.docx";
    }
    return value;
  };
  return { text, file };
}
