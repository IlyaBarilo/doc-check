const IMAGE_OPTIMIZATION_PRESETS = {
  normal: {
    suffix: "_optimized",
    maxDimension: null,
    jpegQuality: 0.85,
    minBytes: 64 * 1024,
    minSavingRatio: 1,
    flattenTransparency: true,
    allowWebpConversion: false,
    forceJpeg: true,
    progress: "Перекодирую изображения в JPEG 85 без уменьшения разрешения..."
  },
  strong: {
    suffix: "_optimized_strong",
    maxDimension: 900,
    jpegQuality: 0.28,
    minBytes: 8 * 1024,
    minSavingRatio: 0.99,
    flattenTransparency: true,
    allowWebpConversion: true,
    forceJpeg: false,
    progress: "Сильно сжимаю изображения внутри DOCX..."
  }
};
const PLACEHOLDER_MEDIA_NAME = "word/media/docx_placeholder.png";

async function exportOptimizedDocx(presetName = "normal") {
  if (!state.file || !state.parsed) return;
  const { file, parsed, loadToken } = state;
  const isCurrent = () => state.loadToken === loadToken && state.parsed === parsed;

  const preset = IMAGE_OPTIMIZATION_PRESETS[presetName] || IMAGE_OPTIMIZATION_PRESETS.normal;
  const activeButton = presetName === "strong" ? els.exportStrongOptimizedDocxBtn : els.exportOptimizedDocxBtn;
  const originalText = activeButton.textContent;
  setOptimizationButtonsDisabled(true);
  activeButton.textContent = "Сжимаю...";
  showOptimizationStatus(`<span class="loader"></span>${escapeHtml(preset.progress)}`);

  try {
    const result = await optimizeDocxImages(parsed.zip, preset, parsed.media.images);
    if (!isCurrent()) return;
    if (!result.replacements.size) {
      showOptimizationStatus("Изображения уже достаточно лёгкие или используют неподдерживаемый формат.", "muted");
      return;
    }

    const blob = await buildOptimizedDocxBlob(parsed.zip, result.replacements);
    if (!isCurrent()) return;
    const savedBytes = Math.max(0, file.size - blob.size);
    downloadBlob(
      `${safeBaseName(file.name)}${preset.suffix}.docx`,
      blob
    );
    showOptimizationStatus(
      `Готово: ${formatBytes(file.size)} → ${formatBytes(blob.size)}, сэкономлено ${formatBytes(savedBytes)}. ` +
      `Сжато изображений: ${result.optimizedCount}, пропущено: ${result.skippedCount}.`,
      "ok"
    );
  } catch (error) {
    if (isCurrent()) showOptimizationStatus(`Не удалось сжать DOCX: ${escapeHtml(error.message)}`, "critical");
  } finally {
    if (isCurrent()) {
      activeButton.textContent = originalText;
      setOptimizationButtonsDisabled(false);
    }
  }
}

async function exportPlaceholderDocx() {
  if (!state.file || !state.parsed || !hasPlaceholderMedia(state.parsed.media)) return;
  const { file, parsed, loadToken } = state;
  const isCurrent = () => state.loadToken === loadToken && state.parsed === parsed;

  const originalText = els.exportPlaceholderDocxBtn.textContent;
  setOptimizationButtonsDisabled(true);
  els.exportPlaceholderDocxBtn.textContent = "Готовлю...";
  showOptimizationStatus(`<span class="loader"></span>Заменяю изображения, аудио и видео...`);

  try {
    const result = await buildPlaceholderDocxBlob(parsed.zip, parsed.media);
    if (!isCurrent()) return;
    const savedBytes = Math.max(0, file.size - result.blob.size);
    downloadBlob(
      `${safeBaseName(file.name)}_placeholder.docx`,
      result.blob
    );
    showOptimizationStatus(
      `Готово: ${formatBytes(file.size)} → ${formatBytes(result.blob.size)}, сэкономлено ${formatBytes(savedBytes)}. ` +
      `Заменено изображений: ${result.images}. Меток «Аудио»: ${result.audio}, «Видео»: ${result.video}. Удалено медиафайлов аудио и видео: ${parsed.media.playback.size}.`,
      "ok"
    );
  } catch (error) {
    if (isCurrent()) showOptimizationStatus(`Не удалось создать DOCX с заглушкой: ${escapeHtml(error.message)}`, "critical");
  } finally {
    if (isCurrent()) {
      els.exportPlaceholderDocxBtn.textContent = originalText;
      setOptimizationButtonsDisabled(false);
    }
  }
}

function hasPlaceholderMedia(media) {
  return media.images.length > 0 || media.playback.size > 0 || media.markers.size > 0;
}

function setOptimizationButtonsDisabled(busy) {
  const media = state.parsed?.media;
  els.exportOptimizedDocxBtn.disabled = busy || !media?.images.length;
  els.exportStrongOptimizedDocxBtn.disabled = els.exportOptimizedDocxBtn.disabled;
  els.exportPlaceholderDocxBtn.disabled = busy || !media || !hasPlaceholderMedia(media);
}

function showOptimizationStatus(html, tone = "muted") {
  const status = document.getElementById("optimizeStatus");
  if (!status) return;
  const color = {
    ok: "var(--ok)",
    critical: "var(--critical)",
    muted: "var(--muted)"
  }[tone] || "var(--muted)";
  status.innerHTML = `<span style="color: ${color};">${html}</span>`;
}

async function optimizeDocxImages(zip, options, imageParts) {
  const replacements = new Map();
  const usedNames = new Set(zip.list());
  const media = imageParts.filter(isOptimizableMediaName);
  let optimizedCount = 0;
  let skippedCount = 0;

  for (const name of media) {
    const source = await zip.bytes(name);
    let optimized = null;
    try {
      optimized = await optimizeImageBytes(name, source, options);
    } catch {
      optimized = null;
    }
    if (!optimized || optimized.bytes.length >= source.length * options.minSavingRatio) {
      skippedCount++;
      continue;
    }

    const currentExt = extensionOf(name);
    const newName = optimized.extension === currentExt
      ? name
      : uniqueMediaName(name, optimized.extension, usedNames);
    replacements.set(name, {
      oldName: name,
      newName,
      bytes: optimized.bytes,
      mime: optimized.mime,
      originalSize: source.length,
      optimizedSize: optimized.bytes.length
    });
    usedNames.add(newName);
    optimizedCount++;
  }

  return { replacements, optimizedCount, skippedCount };
}

async function optimizeImageBytes(name, source, options) {
  if (source.length < options.minBytes || !("createImageBitmap" in window)) return null;

  const sourceMime = imageMimeFromName(name);
  if (!sourceMime) return null;

  let bitmap;
  try {
    bitmap = await createImageBitmap(new Blob([source], { type: sourceMime }));
  } catch {
    return null;
  }

  try {
    const maxDimension = Number(options.maxDimension);
    const scale = Number.isFinite(maxDimension) && maxDimension > 0
      ? Math.min(1, maxDimension / Math.max(bitmap.width, bitmap.height))
      : 1;
    const width = Math.max(1, Math.round(bitmap.width * scale));
    const height = Math.max(1, Math.round(bitmap.height * scale));
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    if (!ctx) return null;
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = "high";
    if (options.flattenTransparency) {
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, width, height);
    }
    ctx.drawImage(bitmap, 0, 0, width, height);

    const candidates = [];
    const currentExt = extensionOf(name);
    const canUseJpeg = options.flattenTransparency || isCanvasOpaque(ctx, width, height);

    if (options.forceJpeg && canUseJpeg) {
      const jpegBytes = await canvasToBytes(canvas, "image/jpeg", options.jpegQuality);
      if (!jpegBytes) return null;
      return {
        mime: "image/jpeg",
        extension: sourceMime === "image/jpeg" ? currentExt : "jpg",
        bytes: jpegBytes
      };
    }

    if (sourceMime === "image/jpeg") {
      candidates.push({
        mime: "image/jpeg",
        extension: currentExt,
        bytes: await canvasToBytes(canvas, "image/jpeg", options.jpegQuality)
      });
      if (options.allowWebpConversion) {
        candidates.push({
          mime: "image/webp",
          extension: "webp",
          bytes: await canvasToBytes(canvas, "image/webp", options.jpegQuality)
        });
      }
    } else if (sourceMime === "image/png") {
      candidates.push({
        mime: "image/png",
        extension: "png",
        bytes: await canvasToBytes(canvas, "image/png")
      });
      if (options.allowWebpConversion) {
        candidates.push({
          mime: "image/webp",
          extension: "webp",
          bytes: await canvasToBytes(canvas, "image/webp", options.jpegQuality)
        });
      }
      if (canUseJpeg) {
        candidates.push({
          mime: "image/jpeg",
          extension: "jpg",
          bytes: await canvasToBytes(canvas, "image/jpeg", options.jpegQuality)
        });
      }
    } else if (sourceMime === "image/webp") {
      candidates.push({
        mime: "image/webp",
        extension: "webp",
        bytes: await canvasToBytes(canvas, "image/webp", options.jpegQuality)
      });
      if (canUseJpeg) {
        candidates.push({
          mime: "image/jpeg",
          extension: "jpg",
          bytes: await canvasToBytes(canvas, "image/jpeg", options.jpegQuality)
        });
      }
    }

    return candidates
      .filter(candidate => candidate.bytes && candidate.bytes.length)
      .sort((a, b) => a.bytes.length - b.bytes.length)[0] || null;
  } finally {
    if (bitmap.close) bitmap.close();
  }
}

function canvasToBytes(canvas, mime, quality) {
  return new Promise(resolve => {
    canvas.toBlob(blob => {
      if (!blob) {
        resolve(null);
        return;
      }
      blob.arrayBuffer().then(buffer => resolve(new Uint8Array(buffer)));
    }, mime, quality);
  });
}

function isCanvasOpaque(ctx, width, height) {
  const data = ctx.getImageData(0, 0, width, height).data;
  for (let i = 3; i < data.length; i += 4) {
    if (data[i] !== 255) return false;
  }
  return true;
}

async function buildPlaceholderDocxBlob(zip, inventory) {
  const media = inventory || await collectDocumentMedia(zip);
  const replacements = new Map();
  if (media.images.length) {
    const newName = uniqueMediaName(PLACEHOLDER_MEDIA_NAME, "png", new Set(zip.list()));
    const bytes = await createPlaceholderPngBytes();
    for (const name of media.images) replacements.set(name, { oldName: name, newName, bytes, mime: "image/png" });
  }
  const counts = { images: media.images.length, audio: 0, video: 0 };
  const changes = new Map();
  for (const [name, ids] of media.markers) {
    if (!name.endsWith(".xml") || !zip.has(name)) continue;
    const original = await zip.text(name);
    const updated = replacePlaybackObjects(original, name, ids, counts);
    if (updated !== original) changes.set(name, encodeUtf8(updated));
  }
  const blob = await buildOptimizedDocxBlob(zip, replacements, { removed: media.playback, markers: media.markers, textOverrides: changes });
  return { blob, ...counts };
}

function replacePlaybackObjects(text, name, ids, counts) {
  const doc = parseXml(text, name);
  const objects = new Map();
  for (const node of Array.from(doc.getElementsByTagName("*"))) {
    let kind = mediaElementType(node);
    for (const attribute of Array.from(node.attributes)) {
      if (attribute.namespaceURI === R_NS && ids.has(attribute.value)) kind = ids.get(attribute.value);
    }
    if (!kind) continue;
    let object = node;
    while (object.parentNode && !(object.parentNode.namespaceURI === W_NS &&
      ["r", "p"].includes(object.parentNode.localName))) object = object.parentNode;
    if (!object.parentNode) {
      throw new Error(`Не удалось определить место для метки медиа в ${name}.`);
    }
    if (!objects.has(object)) objects.set(object, new Set());
    objects.get(object).add(kind);
  }
  for (const [object, kinds] of objects) {
    const label = doc.createElementNS(W_NS, "w:t");
    label.textContent = [...kinds].map(kind => kind === "audio" ? "[Аудио]" : "[Видео]").join(" ");
    const parent = object.parentNode;
    if (parent.localName === "r") {
      parent.replaceChild(label, object);
    } else {
      const run = doc.createElementNS(W_NS, "w:r");
      run.appendChild(label);
      if (object.namespaceURI === W_NS && object.localName === "hyperlink") {
        while (object.firstChild) parent.insertBefore(object.firstChild, object);
      }
      parent.replaceChild(run, object);
    }
    for (const kind of kinds) counts[kind]++;
  }
  return objects.size ? new XMLSerializer().serializeToString(doc) : text;
}

async function createPlaceholderPngBytes() {
  const width = 96;
  const height = 72;
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext("2d");
  if (!ctx) throw new Error("Браузер не смог создать canvas для заглушки.");

  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, width, height);
  ctx.strokeStyle = "#b8c1cc";
  ctx.lineWidth = 3;
  ctx.strokeRect(1.5, 1.5, width - 3, height - 3);
  ctx.strokeStyle = "#d7dee6";
  ctx.lineWidth = 2;
  ctx.beginPath();
  ctx.moveTo(12, height - 14);
  ctx.lineTo(38, 42);
  ctx.lineTo(54, 54);
  ctx.lineTo(82, 20);
  ctx.stroke();
  ctx.beginPath();
  ctx.arc(25, 22, 7, 0, Math.PI * 2);
  ctx.stroke();

  const bytes = await canvasToBytes(canvas, "image/png");
  if (!bytes) throw new Error("Браузер не смог сохранить PNG-заглушку.");
  return bytes;
}

async function buildOptimizedDocxBlob(zip, replacements, { removed = new Set(), markers = new Map(), textOverrides = new Map() } = {}) {
  const renamed = new Map(
    Array.from(replacements.values())
      .filter(replacement => replacement.oldName !== replacement.newName)
      .map(replacement => [replacement.oldName, replacement.newName])
  );

  if (renamed.size || removed.size || markers.size) {
    for (const name of zip.list().filter(entryName => entryName.endsWith(".rels"))) {
      const originalText = await zip.text(name);
      const updatedText = updateRelationshipsXml(originalText, name, renamed, removed, markers.get(relationshipOwner(name)));
      if (updatedText !== originalText) {
        textOverrides.set(name, encodeUtf8(updatedText));
      }
    }

    if (zip.has("[Content_Types].xml")) {
      const originalText = await zip.text("[Content_Types].xml");
      const updatedText = updateContentTypesXml(originalText, replacements, removed);
      if (updatedText !== originalText) {
        textOverrides.set("[Content_Types].xml", encodeUtf8(updatedText));
      }
    }
  }

  return writeZip(zip, replacements, textOverrides, removed);
}

function updateRelationshipsXml(text, relsName, renamed, removed, markerIds) {
  const doc = parseXml(text, relsName);
  const baseDir = relationshipBaseDir(relsName);
  let changed = false;

  Array.from(doc.getElementsByTagNameNS(PK_REL_NS, "Relationship")).forEach(rel => {
    if (markerIds?.has(rel.getAttribute("Id"))) {
      rel.parentNode.removeChild(rel);
      changed = true;
      return;
    }
    if ((rel.getAttribute("TargetMode") || "").toLowerCase() === "external") return;
    const target = rel.getAttribute("Target") || "";
    const resolved = resolveMediaTarget(baseDir, target, path => removed.has(path) || renamed.has(path));
    if (removed.has(resolved)) {
      rel.parentNode.removeChild(rel);
      changed = true;
      return;
    }
    const newName = renamed.get(resolved);
    if (!newName) return;
    rel.setAttribute("Target", relativeZipTarget(baseDir, newName));
    changed = true;
  });

  return changed ? new XMLSerializer().serializeToString(doc) : text;
}

function updateContentTypesXml(text, replacements, removed) {
  const doc = parseXml(text, "[Content_Types].xml");
  const root = doc.documentElement;
  const replacementValues = Array.from(replacements.values());
  const replacementByOldName = new Map(replacementValues.map(replacement => [replacement.oldName, replacement]));
  let changed = false;

  Array.from(doc.getElementsByTagNameNS(CT_NS, "Override")).forEach(node => {
    const partName = resolveMediaTarget("", node.getAttribute("PartName") || "", path => removed.has(path) || replacementByOldName.has(path));
    if (removed.has(partName)) {
      node.parentNode.removeChild(node);
      changed = true;
      return;
    }
    const replacement = replacementByOldName.get(partName);
    if (!replacement) return;
    if (replacement.newName === replacement.oldName) {
      node.setAttribute("ContentType", replacement.mime);
    } else {
      node.parentNode.removeChild(node);
    }
    changed = true;
  });

  for (const replacement of replacementValues) {
    const ext = extensionOf(replacement.newName);
    const existingDefault = Array.from(doc.getElementsByTagNameNS(CT_NS, "Default")).find(node => {
      return (node.getAttribute("Extension") || "").toLowerCase() === ext;
    });
    if (existingDefault) {
      if (existingDefault.getAttribute("ContentType") !== replacement.mime) {
        existingDefault.setAttribute("ContentType", replacement.mime);
        changed = true;
      }
    } else {
      const node = doc.createElementNS(CT_NS, "Default");
      node.setAttribute("Extension", ext);
      node.setAttribute("ContentType", replacement.mime);
      root.appendChild(node);
      changed = true;
    }
  }

  return changed ? new XMLSerializer().serializeToString(doc) : text;
}
