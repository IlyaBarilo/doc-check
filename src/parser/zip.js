async function readZip(buffer) {
  if (buffer.byteLength > ZIP_LIMITS.fileBytes) throw new Error("Размер ZIP превышает допустимый предел.");
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const eocdOffset = findEndOfCentralDirectory(bytes);
  if (eocdOffset < 0) throw new Error("Не найдена центральная директория ZIP. Файл повреждён или это не DOCX.");

  const entriesCount = view.getUint16(eocdOffset + 10, true);
  const centralSize = view.getUint32(eocdOffset + 12, true);
  const centralOffset = view.getUint32(eocdOffset + 16, true);
  if (view.getUint16(eocdOffset + 4, true) || view.getUint16(eocdOffset + 6, true)
    || view.getUint16(eocdOffset + 8, true) !== entriesCount
    || entriesCount === 0xffff || centralOffset === 0xffffffff || centralSize === 0xffffffff) {
    throw new Error("Многотомный ZIP и ZIP64 не поддерживаются.");
  }
  if (entriesCount > ZIP_LIMITS.entries) throw new Error("В ZIP слишком много файлов.");
  const centralEnd = centralOffset + centralSize;
  if (centralEnd > eocdOffset) throw new Error("Центральная директория ZIP выходит за границы файла.");
  let ptr = centralOffset;
  let totalSize = 0;
  const entries = new Map();

  for (let i = 0; i < entriesCount; i++) {
    if (ptr + 46 > centralEnd || view.getUint32(ptr, true) !== 0x02014b50) {
      throw new Error("Ошибка чтения ZIP: неверная запись центральной директории.");
    }
    const flags = view.getUint16(ptr + 8, true);
    const checksum = view.getUint32(ptr + 16, true);
    const compression = view.getUint16(ptr + 10, true);
    const compressedSize = view.getUint32(ptr + 20, true);
    const uncompressedSize = view.getUint32(ptr + 24, true);
    const fileNameLength = view.getUint16(ptr + 28, true);
    const extraLength = view.getUint16(ptr + 30, true);
    const commentLength = view.getUint16(ptr + 32, true);
    const localHeaderOffset = view.getUint32(ptr + 42, true);
    if (flags & 1) throw new Error("Зашифрованные ZIP-файлы не поддерживаются.");
    if (compression !== 0 && compression !== 8) throw new Error("Неподдерживаемый метод сжатия ZIP.");
    if (ptr + 46 + fileNameLength + extraLength + commentLength > centralEnd
      || localHeaderOffset + 30 > centralOffset || view.getUint16(ptr + 34, true)) {
      throw new Error("Повреждены границы записи ZIP.");
    }
    const nameBytes = bytes.slice(ptr + 46, ptr + 46 + fileNameLength);
    const name = decodeUtf8(nameBytes);
    const limit = /(?:\.xml|\.rels)$/i.test(name) ? ZIP_LIMITS.xmlBytes : ZIP_LIMITS.entryBytes;
    totalSize += uncompressedSize;
    if (uncompressedSize > limit || totalSize > ZIP_LIMITS.totalBytes) throw new Error("Распакованный DOCX превышает допустимый объём.");
    if (!name || entries.has(name)) throw new Error("В ZIP найдены пустые или повторяющиеся имена файлов.");
    entries.set(name, {
      name,
      compression,
      compressedSize,
      uncompressedSize,
      localHeaderOffset,
      checksum,
      flags,
      data: null
    });
    ptr += 46 + fileNameLength + extraLength + commentLength;
  }
  if (ptr !== centralEnd) throw new Error("Размер центральной директории ZIP не совпадает с её содержимым.");

  return {
    entries,
    has(name) {
      return entries.has(name);
    },
    list() {
      return Array.from(entries.keys()).sort();
    },
    async bytes(name) {
      const entry = entries.get(name);
      if (!entry) throw new Error(`В DOCX нет файла ${name}.`);
      if (entry.data) return entry.data;
      const localPtr = entry.localHeaderOffset;
      if (view.getUint32(localPtr, true) !== 0x04034b50) {
        throw new Error(`Ошибка чтения ZIP: неверный локальный заголовок ${name}.`);
      }
      const fileNameLength = view.getUint16(localPtr + 26, true);
      const extraLength = view.getUint16(localPtr + 28, true);
      const dataStart = localPtr + 30 + fileNameLength + extraLength;
      if (dataStart + entry.compressedSize > centralOffset
        || view.getUint16(localPtr + 8, true) !== entry.compression
        || view.getUint16(localPtr + 6, true) !== entry.flags
        || decodeUtf8(bytes.subarray(localPtr + 30, localPtr + 30 + fileNameLength)) !== name) {
        throw new Error(`Повреждена запись ZIP: ${name}.`);
      }
      const compressed = bytes.subarray(dataStart, dataStart + entry.compressedSize);
      let data;
      if (entry.compression === 0) {
        data = compressed;
      } else if (entry.compression === 8) {
        data = await inflateRaw(compressed, entry.uncompressedSize);
      } else {
        throw new Error(`Файл ${name} использует неподдерживаемый метод ZIP-сжатия ${entry.compression}.`);
      }
      if (data.length !== entry.uncompressedSize || crc32(data) !== entry.checksum) {
        throw new Error(`Файл ${name} повреждён: размер или контрольная сумма ZIP не совпадают.`);
      }
      entry.data = data;
      return entry.data;
    },
    async text(name) {
      const data = await this.bytes(name);
      return decodeUtf8(data);
    }
  };
}

function findEndOfCentralDirectory(bytes) {
  const min = Math.max(0, bytes.length - 0xffff - 22);
  for (let i = bytes.length - 22; i >= min; i--) {
    if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06
      && i + 22 + bytes[i + 20] + bytes[i + 21] * 256 === bytes.length) {
      return i;
    }
  }
  return -1;
}

async function inflateRaw(bytes, maxBytes = ZIP_LIMITS.entryBytes) {
  const blob = new Blob([bytes]);
  const stream = blob.stream().pipeThrough(new DecompressionStream("deflate-raw"));
  const reader = stream.getReader();
  const chunks = [];
  let length = 0;
  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      length += value.byteLength;
      if (length > maxBytes) {
        await reader.cancel();
        throw new Error("Распаковка превышает заявленный или допустимый размер файла.");
      }
      chunks.push(value);
    }
  } finally {
    reader.releaseLock();
  }
  const result = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) { result.set(chunk, offset); offset += chunk.byteLength; }
  return result;
}

function decodeUtf8(bytes) {
  return new TextDecoder("utf-8").decode(bytes);
}

function encodeUtf8(text) {
  return new TextEncoder().encode(text);
}

async function writeZip(sourceZip, replacements, textOverrides, removed = new Set()) {
  const entries = [];
  const addedNames = new Set();
  const names = sourceZip.list();

  for (const name of names) {
    if (removed.has(name) || (name.endsWith(".rels") && removed.has(relationshipOwner(name)))) continue;
    const replacement = replacements.get(name);
    if (replacement && replacement.newName !== name) continue;

    let data;
    if (replacement) {
      data = replacement.bytes;
    } else if (textOverrides.has(name)) {
      data = textOverrides.get(name);
    } else {
      data = await sourceZip.bytes(name);
    }
    entries.push({ name, data });
    addedNames.add(name);
  }

  for (const replacement of replacements.values()) {
    if (replacement.newName !== replacement.oldName && !addedNames.has(replacement.newName)) {
      entries.push({ name: replacement.newName, data: replacement.bytes });
      addedNames.add(replacement.newName);
    }
  }

  const chunks = [];
  const centralChunks = [];
  let offset = 0;
  const mod = dosDateTime(new Date());

  for (const entry of entries) {
    const nameBytes = encodeUtf8(entry.name);
    const prepared = await prepareZipEntryData(entry.name, entry.data);
    const crc = crc32(entry.data);
    const local = new Uint8Array(30);
    const localView = new DataView(local.buffer);
    localView.setUint32(0, 0x04034b50, true);
    localView.setUint16(4, 20, true);
    localView.setUint16(6, 0x0800, true);
    localView.setUint16(8, prepared.method, true);
    localView.setUint16(10, mod.time, true);
    localView.setUint16(12, mod.date, true);
    localView.setUint32(14, crc, true);
    localView.setUint32(18, prepared.data.length, true);
    localView.setUint32(22, entry.data.length, true);
    localView.setUint16(26, nameBytes.length, true);
    localView.setUint16(28, 0, true);
    chunks.push(local, nameBytes, prepared.data);

    const central = new Uint8Array(46);
    const centralView = new DataView(central.buffer);
    centralView.setUint32(0, 0x02014b50, true);
    centralView.setUint16(4, 20, true);
    centralView.setUint16(6, 20, true);
    centralView.setUint16(8, 0x0800, true);
    centralView.setUint16(10, prepared.method, true);
    centralView.setUint16(12, mod.time, true);
    centralView.setUint16(14, mod.date, true);
    centralView.setUint32(16, crc, true);
    centralView.setUint32(20, prepared.data.length, true);
    centralView.setUint32(24, entry.data.length, true);
    centralView.setUint16(28, nameBytes.length, true);
    centralView.setUint16(30, 0, true);
    centralView.setUint16(32, 0, true);
    centralView.setUint16(34, 0, true);
    centralView.setUint16(36, 0, true);
    centralView.setUint32(38, 0, true);
    centralView.setUint32(42, offset, true);
    centralChunks.push(central, nameBytes);

    offset += local.length + nameBytes.length + prepared.data.length;
  }

  const centralOffset = offset;
  const centralSize = centralChunks.reduce((sum, chunk) => sum + chunk.length, 0);
  chunks.push(...centralChunks);
  offset += centralSize;

  const eocd = new Uint8Array(22);
  const eocdView = new DataView(eocd.buffer);
  eocdView.setUint32(0, 0x06054b50, true);
  eocdView.setUint16(4, 0, true);
  eocdView.setUint16(6, 0, true);
  eocdView.setUint16(8, entries.length, true);
  eocdView.setUint16(10, entries.length, true);
  eocdView.setUint32(12, centralSize, true);
  eocdView.setUint32(16, centralOffset, true);
  eocdView.setUint16(20, 0, true);
  chunks.push(eocd);

  return new Blob(chunks, {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

async function prepareZipEntryData(name, data) {
  if (shouldDeflateZipEntry(name, data) && "CompressionStream" in window) {
    try {
      const compressed = await deflateRaw(data);
      if (compressed.length < data.length) {
        return { method: 8, data: compressed };
      }
    } catch {
      // Stored entries are valid ZIP too; compression is a size optimization.
    }
  }
  return { method: 0, data };
}

function shouldDeflateZipEntry(name, data) {
  if (!data || data.length < 256) return false;
  if (name.startsWith("word/media/")) return false;
  return true;
}

async function deflateRaw(bytes) {
  const blob = new Blob([bytes]);
  const stream = blob.stream().pipeThrough(new CompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

function relationshipBaseDir(relsName) {
  const marker = "/_rels/";
  if (relsName.includes(marker)) {
    const markerIndex = relsName.indexOf(marker);
    const folder = relsName.slice(0, markerIndex);
    const sourceFile = relsName.slice(markerIndex + marker.length).replace(/\.rels$/, "");
    return dirname(`${folder}/${sourceFile}`);
  }
  if (relsName.startsWith("_rels/")) return "";
  return dirname(relsName.replace(/\.rels$/, ""));
}

function resolveZipTarget(baseDir, target) {
  if (!target) return "";
  if (target.startsWith("/")) return normalizeZipPath(target.slice(1));
  return normalizeZipPath(baseDir ? `${baseDir}/${target}` : target);
}

function relativeZipTarget(baseDir, targetName) {
  const from = baseDir ? baseDir.split("/").filter(Boolean) : [];
  const to = targetName.split("/").filter(Boolean);
  let shared = 0;
  while (shared < from.length && shared < to.length && from[shared] === to[shared]) {
    shared++;
  }
  return "../".repeat(from.length - shared) + to.slice(shared).join("/");
}

function normalizeZipPath(path) {
  const parts = [];
  String(path || "").split("/").forEach(part => {
    if (!part || part === ".") return;
    if (part === "..") {
      parts.pop();
    } else {
      parts.push(part);
    }
  });
  return parts.join("/");
}

function dirname(path) {
  const index = String(path || "").lastIndexOf("/");
  return index >= 0 ? path.slice(0, index) : "";
}

function isOptimizableMediaName(name) {
  return /^word\/media\/[^/]+\.(png|jpe?g|webp)$/i.test(name);
}

function imageMimeFromName(name) {
  const ext = extensionOf(name);
  if (ext === "jpg" || ext === "jpeg") return "image/jpeg";
  if (ext === "png") return "image/png";
  if (ext === "webp") return "image/webp";
  if (ext === "gif") return "image/gif";
  if (ext === "bmp") return "image/bmp";
  if (ext === "svg") return "image/svg+xml";
  return "";
}

function extensionOf(name) {
  const match = String(name || "").toLowerCase().match(/\.([a-z0-9]+)$/);
  return match ? match[1] : "";
}

function uniqueMediaName(name, extension, usedNames) {
  const base = name.replace(/\.[^.]+$/, "");
  let candidate = `${base}.${extension}`;
  let index = 2;
  while (usedNames.has(candidate)) {
    candidate = `${base}_${index}.${extension}`;
    index++;
  }
  return candidate;
}

function dosDateTime(date) {
  const year = Math.max(1980, date.getFullYear());
  const dosTime = (date.getHours() << 11) | (date.getMinutes() << 5) | Math.floor(date.getSeconds() / 2);
  const dosDate = ((year - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate();
  return { time: dosTime, date: dosDate };
}

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let value = i;
    for (let bit = 0; bit < 8; bit++) {
      value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
    }
    table[i] = value >>> 0;
  }
  return table;
})();

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}
