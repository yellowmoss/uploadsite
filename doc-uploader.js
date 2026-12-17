const JSZip = window.JSZip;
if (!JSZip) {
  throw new Error("JSZip did not load. Check that jszip.min.js is included before doc-uploader.js.");
}

const MAX_IMAGE_PX = 1200; // Max width or height (preserves aspect ratio)
const MIN_IMAGE_PX = 300; // Minimum width and height
const MAX_ASPECT_RATIO = 3.0; // Rejects e.g. >3:1 ultra-wide or <1:3 ultra-tall images
const SOFT_MAX_BYTES = 1024 * 1024; // 1 MB fallback target if a busy image is still large
const INITIAL_QUALITY = 0.85;
const MIN_QUALITY = 0.45;
const MIN_WORD_COUNT = 5;

function showError(errorEl, messages) {
  const list = Array.isArray(messages) ? messages : [messages];
  errorEl.hidden = false;
  errorEl.innerHTML = `
    <strong>Document check failed:</strong>
    <ul>${list.map((msg) => `<li>${escapeHtml(msg)}</li>`).join("")}</ul>
    <p>Please select a different <code>.odt</code> or <code>.docx</code> file.</p>
  `;
}

function clearError(errorEl) {
  errorEl.hidden = true;
  errorEl.innerHTML = "";
}

function escapeHtml(str) {
  return String(str)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function blobToDataUrl(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error("Could not convert image blob to data URL."));
    reader.readAsDataURL(blob);
  });
}

function getImageDimensions(blob) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(blob);
    const img = new Image();

    img.onload = () => {
      URL.revokeObjectURL(url);
      resolve({ width: img.naturalWidth, height: img.naturalHeight });
    };

    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error("Could not decode image dimensions."));
    };

    img.src = url;
  });
}

function canvasToBlobAsync(canvas, mimeType, quality) {
  return new Promise((resolve) => {
    canvas.toBlob((blob) => resolve(blob), mimeType, quality);
  });
}

function replaceExtension(filename, newExt) {
  const base = filename.replace(/\.[^/.]+$/, "");
  return `${base}.${newExt}`;
}

/**
 * Draws the image onto a canvas capped at 1200x1200 (preserving aspect ratio)
 * and chooses whichever of JPEG or WebP yields the smaller file size.
 */
async function optimizeImageBlob(blob, originalName) {
  const bitmap = await createImageBitmap(blob);
  const srcWidth = bitmap.width;
  const srcHeight = bitmap.height;

  const scale = Math.min(1, MAX_IMAGE_PX / srcWidth, MAX_IMAGE_PX / srcHeight);
  const targetWidth = Math.max(1, Math.round(srcWidth * scale));
  const targetHeight = Math.max(1, Math.round(srcHeight * scale));

  const canvas = document.createElement("canvas");
  canvas.width = targetWidth;
  canvas.height = targetHeight;

  const ctx = canvas.getContext("2d");
  ctx.drawImage(bitmap, 0, 0, targetWidth, targetHeight);
  bitmap.close();

  const candidates = [];
  const jpegBlob = await canvasToBlobAsync(canvas, "image/jpeg", INITIAL_QUALITY);
  if (jpegBlob) {
    candidates.push({ mimeType: "image/jpeg", ext: "jpg", blob: jpegBlob });
  }

  const webpBlob = await canvasToBlobAsync(canvas, "image/webp", INITIAL_QUALITY);
  if (webpBlob) {
    candidates.push({ mimeType: "image/webp", ext: "webp", blob: webpBlob });
  }

  if (candidates.length === 0) {
    throw new Error(`Could not encode resized image for "${originalName}".`);
  }

  candidates.sort((a, b) => a.blob.size - b.blob.size);
  let winner = candidates[0];

  let quality = INITIAL_QUALITY;
  while (winner.blob.size > SOFT_MAX_BYTES && quality > MIN_QUALITY) {
    quality = Number((quality - 0.1).toFixed(2));
    const nextBlob = await canvasToBlobAsync(canvas, winner.mimeType, quality);
    if (nextBlob && nextBlob.size < winner.blob.size) {
      winner = { ...winner, blob: nextBlob };
    } else {
      break;
    }
  }

  return {
    name: replaceExtension(originalName, winner.ext),
    archiveName: originalName,
    blob: winner.blob,
    width: targetWidth,
    height: targetHeight,
    mimeType: winner.mimeType,
  };
}

function countWords(text) {
  const trimmed = text.trim();
  if (!trimmed) return 0;
  return trimmed.split(/\s+/).length;
}

function validateOdtXml(xmlString) {
  const errors = [];
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlString, "application/xml");

  if (doc.querySelector("parsererror")) {
    return { valid: false, errors: ["content.xml is not valid XML."], wordCount: 0 };
  }

  const body = doc.getElementsByTagName("office:text")[0];
  if (!body) {
    return { valid: false, errors: ["Could not locate <office:text> in content.xml."], wordCount: 0 };
  }

  const wordCount = countWords(body.textContent || "");
  if (wordCount < MIN_WORD_COUNT) {
    errors.push(`Document must contain at least ${MIN_WORD_COUNT} words (found ${wordCount}).`);
  }

  const allowedLocalNames = new Set([
    "h",              // heading
    "p",              // paragraph
    "list",           // ordered / unordered list
    "list-item",
    "list-header",
    "frame",          // container holding image
    "image",          // image
    "span",           // inline text run inside p/h
    "s",              // space tag
    "tab",
    "line-break",
    "sequence-decls", // standard ODF sequence declarations block
    "sequence-decl",  // individual sequence declaration (Illustration, Table, etc.)
  ]);

  const disallowedLocalNames = new Set([
    "table",
    "table-row",
    "table-cell",
    "text-box",
    "rect",
    "custom-shape",
    "line",
    "caption",
    "note",
    "annotation",
    "bibliography",
    "toc",
  ]);

  const allElements = body.getElementsByTagName("*");
  for (const el of allElements) {
    const local = el.localName;
    if (disallowedLocalNames.has(local)) {
      errors.push(`Disallowed formatting element found in content.xml: <${el.tagName}>.`);
    } else if (el.namespaceURI && el.namespaceURI.includes("text") && !allowedLocalNames.has(local)) {
      errors.push(`Unsupported text formatting element found: <${el.tagName}>.`);
    } else if (el.namespaceURI && el.namespaceURI.includes("draw") && !allowedLocalNames.has(local)) {
      errors.push(`Unsupported drawing/graphic element found: <${el.tagName}>.`);
    }
  }

  return { valid: errors.length === 0, errors, wordCount };
}

function validateDocxXml(xmlString) {
  const errors = [];
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlString, "application/xml");

  if (doc.querySelector("parsererror")) {
    return { valid: false, errors: ["word/document.xml is not valid XML."], wordCount: 0 };
  }

  const body = doc.getElementsByTagName("w:body")[0];
  if (!body) {
    return { valid: false, errors: ["Could not locate <w:body> in word/document.xml."], wordCount: 0 };
  }

  const wordCount = countWords(body.textContent || "");
  if (wordCount < MIN_WORD_COUNT) {
    errors.push(`Document must contain at least ${MIN_WORD_COUNT} words (found ${wordCount}).`);
  }

  const disallowedTags = [
    "w:tbl",
    "w:txbxContent",
    "w:footnote",
    "w:endnote",
    "w:comment",
    "w:sdt",
    "m:oMath",
    "m:oMathPara",
  ];

  for (const tag of disallowedTags) {
    if (body.getElementsByTagName(tag).length > 0) {
      errors.push(`Disallowed formatting element found in document XML: <${tag}>.`);
    }
  }

  const paragraphs = body.getElementsByTagName("w:p");
  for (const p of paragraphs) {
    const pStyleEls = p.getElementsByTagName("w:pStyle");
    for (const styleEl of pStyleEls) {
      const val = (styleEl.getAttribute("w:val") || "").toLowerCase();
      if (
        val.includes("quote") ||
        val.includes("caption") ||
        val.includes("toc") ||
        val.includes("footnote") ||
        val.includes("header") ||
        val.includes("footer")
      ) {
        errors.push(`Disallowed paragraph style detected: "${styleEl.getAttribute("w:val")}".`);
      }
    }
  }

  return { valid: errors.length === 0, errors, wordCount };
}

/**
 * Converts ODT content.xml + optimized image blobs into HTML with inline data-URL images
 * and a "Here is your document:" header message at the top.
 */
export async function convertOdtToHtml(xmlString, processedImages = []) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlString, "application/xml");
  const body = doc.getElementsByTagName("office:text")[0];

  if (!body) {
    throw new Error("Could not find <office:text> in ODT XML.");
  }

  // Build lookup maps by original archive name ("Pictures/foo.jpg") and short name ("foo.jpg")
  const imageDataUrlMap = new Map();
  for (const img of processedImages) {
    const dataUrl = await blobToDataUrl(img.blob);
    const entry = {
      src: dataUrl,
      alt: img.name,
      width: img.width,
      height: img.height,
    };
    if (img.archiveName) {
      imageDataUrlMap.set(img.archiveName, entry);
      const shortFromArchive = img.archiveName.split("/").pop();
      if (shortFromArchive) imageDataUrlMap.set(shortFromArchive, entry);
    }
    if (img.name) {
      imageDataUrlMap.set(img.name, entry);
    }
  }

  function renderInlineNodes(parentNode) {
    let html = "";

    for (const node of parentNode.childNodes) {
      if (node.nodeType === Node.TEXT_NODE) {
        html += escapeHtml(node.nodeValue || "");
        continue;
      }

      if (node.nodeType !== Node.ELEMENT_NODE) continue;

      const local = node.localName;

      if (local === "span") {
        html += renderInlineNodes(node);
      } else if (local === "s") {
        const count = Number(node.getAttribute("text:c") || "1");
        html += "&nbsp;".repeat(Math.max(1, count));
      } else if (local === "tab") {
        html += "&emsp;";
      } else if (local === "line-break") {
        html += "<br>";
      } else if (local === "frame") {
        const imgEl = node.getElementsByTagName("draw:image")[0] || node.getElementsByTagName("image")[0];
        if (imgEl) {
          const href = imgEl.getAttribute("xlink:href") || "";
          const shortName = href.split("/").pop();
          const matched = imageDataUrlMap.get(href) || imageDataUrlMap.get(shortName);

          if (matched) {
            html += `<img src="${matched.src}" alt="${escapeHtml(matched.alt)}" width="${matched.width}" height="${matched.height}" style="max-width:100%;height:auto;display:block;margin:0.75rem 0;">`;
          }
        }
      } else if (local === "image") {
        const href = node.getAttribute("xlink:href") || "";
        const shortName = href.split("/").pop();
        const matched = imageDataUrlMap.get(href) || imageDataUrlMap.get(shortName);
        if (matched) {
          html += `<img src="${matched.src}" alt="${escapeHtml(matched.alt)}" width="${matched.width}" height="${matched.height}" style="max-width:100%;height:auto;display:block;margin:0.75rem 0;">`;
        }
      } else {
        // Fallback for any nested inline text nodes
        html += renderInlineNodes(node);
      }
    }

    return html;
  }

  function renderList(listEl) {
    const tag = listEl.getAttribute("text:continue-numbering") === "true" ||
      listEl.getAttribute("xml:id")?.toLowerCase().includes("ordered")
      ? "ol"
      : "ul";

    let itemsHtml = "";
    for (const child of listEl.childNodes) {
      if (child.nodeType !== Node.ELEMENT_NODE) continue;
      if (child.localName === "list-item" || child.localName === "list-header") {
        let itemInner = "";
        for (const grandChild of child.childNodes) {
          if (grandChild.nodeType !== Node.ELEMENT_NODE) continue;
          if (grandChild.localName === "list") {
            itemInner += renderList(grandChild);
          } else if (grandChild.localName === "p" || grandChild.localName === "h") {
            itemInner += renderInlineNodes(grandChild);
          } else {
            itemInner += renderInlineNodes(grandChild);
          }
        }
        itemsHtml += `<li>${itemInner}</li>`;
      }
    }

    return `<${tag}>${itemsHtml}</${tag}>`;
  }

  const bodyParts = [];

  for (const child of body.childNodes) {
    if (child.nodeType !== Node.ELEMENT_NODE) continue;
    const local = child.localName;

    if (local === "sequence-decls") {
      continue;
    }

    if (local === "h") {
      const level = Math.min(6, Math.max(1, Number(child.getAttribute("text:outline-level") || "1")));
      const inner = renderInlineNodes(child).trim();
      if (inner) {
        bodyParts.push(`<h${level}>${inner}</h${level}>`);
      }
    } else if (local === "p") {
      const inner = renderInlineNodes(child).trim();
      if (inner) {
        bodyParts.push(`<p>${inner}</p>`);
      }
    } else if (local === "list") {
      bodyParts.push(renderList(child));
    }
  }

  return [
    `<p><strong>Here is your document:</strong></p>`,
    ...bodyParts,
  ].join("\n");
}

export async function unpackAndValidateDocument(file) {
  const lowerName = file.name.toLowerCase();
  const isOdt = lowerName.endsWith(".odt");
  const isDocx = lowerName.endsWith(".docx");

  if (!isOdt && !isDocx) {
    return {
      ok: false,
      errors: ["Only .odt and .docx files are supported."],
    };
  }

  const zip = await JSZip.loadAsync(file);
  const errors = [];

  const xmlEntryPath = isOdt ? "content.xml" : "word/document.xml";
  const xmlEntry = zip.file(xmlEntryPath);
  if (!xmlEntry) {
    return {
      ok: false,
      errors: [`Missing ${xmlEntryPath} inside archive.`],
    };
  }

  const xmlString = await xmlEntry.async("string");
  const xmlResult = isOdt ? validateOdtXml(xmlString) : validateDocxXml(xmlString);
  errors.push(...xmlResult.errors);

  const imagePrefix = isOdt ? "Pictures/" : "word/media/";
  const imageEntries = Object.values(zip.files).filter(
    (entry) => !entry.dir && entry.name.startsWith(imagePrefix)
  );

  if (imageEntries.length < 1) {
    errors.push("Document must contain at least 1 image.");
  }

  const processedImages = [];

  for (const entry of imageEntries) {
    const rawBlob = await entry.async("blob");
    const shortName = entry.name.split("/").pop();

    try {
      const { width, height } = await getImageDimensions(rawBlob);

      if (width < MIN_IMAGE_PX || height < MIN_IMAGE_PX) {
        errors.push(
          `Image "${shortName}" is ${width}x${height}px; must be at least ${MIN_IMAGE_PX}x${MIN_IMAGE_PX}px.`
        );
        continue;
      }

      const ratio = Math.max(width / height, height / width);
      if (ratio > MAX_ASPECT_RATIO) {
        errors.push(
          `Image "${shortName}" (${width}x${height}px) has an extreme aspect ratio (${ratio.toFixed(1)}:1); max allowed is ${MAX_ASPECT_RATIO}:1.`
        );
        continue;
      }

      const optimized = await optimizeImageBlob(rawBlob, shortName);
      processedImages.push({
        ...optimized,
        archiveName: entry.name,
      });
    } catch (err) {
      errors.push(`Image "${shortName}" could not be processed: ${err.message}`);
    }
  }

  if (errors.length > 0) {
    return { ok: false, errors };
  }

  const xmlBlob = new Blob([xmlString], { type: "application/xml" });
  const html = isOdt ? await convertOdtToHtml(xmlString, processedImages) : null;

  return {
    ok: true,
    payload: {
      format: isOdt ? "odt" : "docx",
      sourceFileName: file.name,
      contentXml: {
        name: isOdt ? "content.xml" : "document.xml",
        blob: xmlBlob,
      },
      images: processedImages,
      html,
    },
  };
}

export async function sendExtractedFiles(payload, uploadUrl) {
  const formData = new FormData();
  formData.append("format", payload.format);
  formData.append("sourceFileName", payload.sourceFileName);
  formData.append("contentXml", payload.contentXml.blob, payload.contentXml.name);

  for (const img of payload.images) {
    formData.append("images", img.blob, img.name);
  }

  const response = await fetch(uploadUrl, {
    method: "POST",
    body: formData,
  });

  if (!response.ok) {
    const bodyText = await response.text().catch(() => "");
    throw new Error(`Upload failed (${response.status}): ${bodyText || response.statusText}`);
  }

  return response.json().catch(() => ({ ok: true }));
}

export function initDocumentUploader({ inputEl, errorEl, statusEl, previewEl, uploadUrl }) {
  inputEl.addEventListener("change", async (event) => {
    const file = event.target.files?.[0];
    clearError(errorEl);
    statusEl.textContent = "";
    if (previewEl) previewEl.innerHTML = "";

    if (!file) return;

    statusEl.textContent = "Validating and resizing images...";

    try {
      const result = await unpackAndValidateDocument(file);

      if (!result.ok) {
        statusEl.textContent = "";
        showError(errorEl, result.errors);
        inputEl.value = "";
        return;
      }

      if (previewEl && result.payload.html) {
        previewEl.innerHTML = result.payload.html;
      }

      statusEl.textContent = `Uploading ${result.payload.images.length} optimized image(s) and XML...`;
      await sendExtractedFiles(result.payload, uploadUrl);
      statusEl.textContent = "Document extracted, optimized, and uploaded successfully.";
      inputEl.value = "";
    } catch (err) {
      statusEl.textContent = "";
      showError(errorEl, err.message || "Unexpected error while processing file.");
      inputEl.value = "";
    }
  });
}
