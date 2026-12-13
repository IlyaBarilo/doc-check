function playbackType(name, mime = "") {
  if (/^audio\//i.test(mime)) return "audio";
  if (/^video\//i.test(mime)) return "video";
  if (mime && !/^(application\/(?:octet-stream|ogg|mp4|vnd\.ms-office\.oleobject)|binary\/octet-stream)$/i.test(mime)) return "";
  const ext = extensionOf(name);
  if (/^(mp3|wav|wma|m4a|aac|ogg|oga|opus|flac|aif|aiff|mid|midi|amr|weba)$/.test(ext)) return "audio";
  if (/^(mp4|m4v|avi|mov|wmv|mpg|mpeg|mkv|webm|ogv|asf|3gp|flv)$/.test(ext)) return "video";
  return "";
}

// Word's "Insert as object" can put any file in a Package OLE container named oleObjectN.bin.
// Read only the filename from the root Ole10Native stream; leave other OLE objects untouched.
function olePackageFilename(bytes) {
  if (bytes.length < 512) return "";
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u32 = offset => view.getUint32(offset, true);
  const u16 = offset => view.getUint16(offset, true);
  if (u32(0) !== 0xe011cfd0 || u32(4) !== 0xe11ab1a1 || u16(28) !== 0xfffe) return "";
  const shift = u16(30);
  if (![9, 12].includes(shift) || u16(32) !== 6) return "";
  const size = 2 ** shift;
  const sectors = Math.floor(bytes.length / size) - 1;
  const fatCount = u32(44);
  if (!fatCount || fatCount > sectors) return "";
  const offsetOf = sector => (sector + 1) * size;
  const fat = [];
  const readFatIds = (offset, count) => {
    for (let i = 0; i < count && fat.length < fatCount; i++) {
      const sector = u32(offset + i * 4);
      if (sector < sectors) fat.push(sector);
    }
  };
  readFatIds(76, 109);
  const visited = new Set();
  let difat = u32(68);
  while (fat.length < fatCount && difat < sectors && !visited.has(difat)) {
    visited.add(difat);
    readFatIds(offsetOf(difat), size / 4 - 1);
    difat = u32(offsetOf(difat) + size - 4);
  }
  if (fat.length !== fatCount) return "";
  function chain(start, limit) {
    const ids = [];
    const seen = new Set();
    for (let id = start; id < sectors && ids.length < limit && !seen.has(id);) {
      seen.add(id);
      ids.push(id);
      const fatSector = fat[Math.floor(id / (size / 4))];
      if (fatSector === undefined) break;
      id = u32(offsetOf(fatSector) + id * 4 % size);
    }
    return ids;
  }
  const directory = chain(u32(48), sectors);
  if (!directory.length) return "";
  const root = offsetOf(directory[0]);
  if (bytes[root + 66] !== 5) return "";
  const pending = [u32(root + 76)];
  const seen = new Set();
  while (pending.length) {
    const id = pending.pop();
    if (id >= directory.length * (size / 128) || seen.has(id)) continue;
    seen.add(id);
    const dir = offsetOf(directory[Math.floor(id / (size / 128))]) + id * 128 % size;
    pending.push(u32(dir + 68), u32(dir + 72));
    if (bytes[dir + 66] !== 2 || u16(dir + 64) !== 26) continue;
    const name = new TextDecoder("utf-16le").decode(bytes.subarray(dir, dir + 24));
    if (name.toLowerCase() !== "\x01ole10native") continue;
    const start = u32(dir + 116), streamSize = u32(dir + 120);
    const prefix = new Uint8Array(Math.min(streamSize, 4096));
    let written = 0;
    function take(offset, length) {
      const n = Math.min(length, prefix.length - written);
      prefix.set(bytes.subarray(offset, offset + n), written);
      written += n;
    }
    if (streamSize >= 4096) {
      for (const sid of chain(start, Math.ceil(prefix.length / size))) take(offsetOf(sid), size);
    } else {
      const rootChain = chain(u32(root + 116), Math.ceil(u32(root + 120) / size));
      const miniFat = chain(u32(60), u32(64));
      const used = new Set();
      for (let sid = start; written < prefix.length && !used.has(sid);) {
        used.add(sid);
        const backing = rootChain[Math.floor(sid * 64 / size)];
        const table = miniFat[Math.floor(sid * 4 / size)];
        if (backing === undefined || table === undefined) break;
        take(offsetOf(backing) + sid * 64 % size, 64);
        sid = u32(offsetOf(table) + sid * 4 % size);
      }
    }
    if (written < 7 || prefix[4] !== 2 || prefix[5] !== 0) return "";
    const end = prefix.subarray(0, written).indexOf(0, 6);
    return end < 0 ? "" : new TextDecoder("windows-1252").decode(prefix.subarray(6, end));
  }
  return "";
}

function mediaElementType(node) {
  if (node.namespaceURI === "http://schemas.openxmlformats.org/drawingml/2006/main") {
    if (["audioFile", "wavAudioFile", "snd"].includes(node.localName)) return "audio";
    if (node.localName === "videoFile" || node.localName === "quickTimeFile") return "video";
  }
  if (node.namespaceURI === W_NS && node.localName === "movie") return "video";
  if (node.localName === "webVideoPr" && node.namespaceURI === "http://schemas.microsoft.com/office/word/2012/wordprocessingDrawing") return "video";
  return "";
}

function resolveMediaTarget(baseDir, target, exists) {
  const path = resolveZipTarget(baseDir, target);
  if (path.includes("%") && !exists(path)) {
    try {
      const decoded = decodeURI(path);
      if (exists(decoded)) return decoded;
    } catch { /* The ZIP entry may contain a literal percent sign. */ }
  }
  return path;
}

function relationshipOwner(name) {
  return name.replace(/(^|\/)_rels\//, "$1").replace(/\.rels$/, "");
}

async function collectDocumentMedia(zip, documentXml, documentText) {
  const parts = zip.list();
  const defaults = new Map();
  const overrides = new Map();
  if (zip.has("[Content_Types].xml")) {
    const types = parseXml(await zip.text("[Content_Types].xml"), "[Content_Types].xml");
    for (const node of Array.from(types.getElementsByTagNameNS(CT_NS, "Default"))) {
      defaults.set(node.getAttribute("Extension").toLowerCase(), node.getAttribute("ContentType"));
    }
    for (const node of Array.from(types.getElementsByTagNameNS(CT_NS, "Override"))) {
      overrides.set(node.getAttribute("PartName").replace(/^\//, ""), node.getAttribute("ContentType"));
    }
  }
  const mimeOf = name => overrides.get(name) || defaults.get(extensionOf(name)) || "";
  const playback = new Map();
  const markers = new Map();
  const links = new Map();
  const imageTargets = new Set();
  const otherTargets = new Set();
  for (const name of parts.filter(p => p.startsWith("word/") && !p.endsWith("/"))) {
    const kind = playbackType(name, mimeOf(name));
    if (kind) playback.set(name, kind);
  }
  for (const name of parts.filter(p => p.endsWith(".rels"))) {
    const doc = parseXml(await zip.text(name), name);
    const owner = relationshipOwner(name);
    const byId = new Map();
    for (const rel of Array.from(doc.getElementsByTagNameNS(PK_REL_NS, "Relationship"))) {
      const role = (rel.getAttribute("Type") || "").split("/").pop();
      if ((rel.getAttribute("TargetMode") || "").toLowerCase() === "external") {
        if (["audio", "video", "movie"].includes(role)) {
          if (!markers.has(owner)) markers.set(owner, new Map());
          markers.get(owner).set(rel.getAttribute("Id"), role === "audio" ? "audio" : "video");
        }
        continue;
      }
      const target = resolveMediaTarget(relationshipBaseDir(name), rel.getAttribute("Target"), path => zip.has(path));
      if (!zip.has(target)) continue;
      byId.set(rel.getAttribute("Id"), target);
      (role === "image" ? imageTargets : otherTargets).add(target);
      if (role === "audio") playback.set(target, "audio");
      if (role === "video" || role === "movie") playback.set(target, "video");
    }
    links.set(owner, byId);
  }

  // Some Word objects describe the type only in the story XML, while their part is a generic .bin.
  for (const name of parts.filter(p => /^word\/(?:glossary\/)?(?:document|header[^/]*|footer[^/]*|footnotes|endnotes|comments)\.xml$/i.test(p))) {
    const main = name === "word/document.xml" && documentXml;
    const text = main ? documentText : await zip.text(name);
    if (!/(?:webVideoPr|audioFile|wavAudioFile|videoFile|quickTimeFile|:snd\b|:movie\b|OLEObject|objectEmbed)/.test(text)) continue;
    const doc = main || parseXml(text, name);
    const byId = links.get(name);
    for (const node of Array.from(doc.getElementsByTagName("*"))) {
      const kind = mediaElementType(node);
      const isOle = (node.localName === "OLEObject" && node.namespaceURI === "urn:schemas-microsoft-com:office:office") ||
        (node.localName === "objectEmbed" && node.namespaceURI === W_NS);
      if (!kind && !isOle) continue;
      const id = ["id", "embed", "link"].map(key => node.getAttributeNS(R_NS, key)).find(Boolean);
      const target = byId?.get(id);
      if (kind) {
        if (target) playback.set(target, kind);
        if (!markers.has(name)) markers.set(name, new Map());
        if (id) markers.get(name).set(id, kind);
      } else if (target && !playback.has(target)) {
        const progId = node.getAttribute("ProgID") || node.getAttribute("ProgId") || node.getAttribute("progId") || attr(node, "progId") || "";
        if (/^(?:AVIFile|MPEGFile|QuickTime\.Movie)(?:\.|$)/i.test(progId)) playback.set(target, "video");
        else if (/^(?:SoundRec|SoundRecorder|WaveSound|AudioCD)(?:\.|$)/i.test(progId)) playback.set(target, "audio");
        else if (/^Package(?:\.|$)/i.test(progId)) {
          const type = playbackType(olePackageFilename(await zip.bytes(target)));
          if (type) playback.set(target, type);
        }
      }
    }
  }
  for (const [owner, byId] of links) {
    for (const [id, target] of byId) {
      if (!playback.has(target)) continue;
      if (!markers.has(owner)) markers.set(owner, new Map());
      markers.get(owner).set(id, playback.get(target));
    }
  }
  const images = parts.filter(name => {
    if (!name.startsWith("word/media/") || name.endsWith("/") || playback.has(name) || otherTargets.has(name)) return false;
    const mime = mimeOf(name);
    if (mime && mime !== "application/octet-stream") return /^image\//i.test(mime);
    return imageTargets.has(name) || Boolean(imageMimeFromName(name));
  });
  return { images, playback, markers };
}
