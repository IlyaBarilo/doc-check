import { createHash } from 'node:crypto';
import { readFile, stat } from 'node:fs/promises';
import { basename } from 'node:path';
import { compileFunction } from 'node:vm';
import { DOMParser, Node, onErrorStopParsing } from '@xmldom/xmldom';
import { javascriptSource } from '../scripts/sources.mjs';

// Keep malformed XML (including student text) out of xmldom's console diagnostics.
class XmlReader extends DOMParser {
  constructor() {
    super({ onError: onErrorStopParsing });
  }
}

// Only the fixed, local source list is compiled. DOCX bytes are always data.
const source = javascriptSource();
const load = compileFunction(source + `
  return {
    PROFILES, ZIP_LIMITS, W_NS, readZip, parseDocx, analyzeDocument, createPersonalMask,
    markdownHeadingLevel, addVisibleListLabel, markdownIndexRanges, severityLabel, confidenceLabel,
    buildMarkdownBody, buildMarkdownFormattingData
  };`, ['DOMParser', 'Node'], { filename: 'doc-check-core.js' });
export const core = load(XmlReader, Node);
const sha256 = value => createHash('sha256').update(value).digest('hex');
export const engineId = sha256(source).slice(0, 16);

export async function readDocument(path, maskPersonal) {
  if (!/\.docx$/i.test(path)) throw new Error('Нужен файл .docx.');
  const info = await stat(path);
  if (!info.isFile()) throw new Error('Укажите обычный файл DOCX.');
  const limit = core.ZIP_LIMITS.fileBytes;
  if (info.size > limit) throw new Error(`DOCX превышает допустимый размер ${limit / 1024 ** 2} МиБ.`);
  const bytes = await readFile(path);
  const buffer = bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
    ? bytes.buffer : bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  const parsed = await core.parseDocx(await core.readZip(buffer));
  const mask = maskPersonal ? core.createPersonalMask(parsed) : null;
  const file = { name: basename(path), size: bytes.length };
  return { parsed, mask, file, hash: sha256(bytes) };
}
