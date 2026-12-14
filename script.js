"use strict";

const PDFJS_URL = "https://cdn.jsdelivr.net/npm/pdfjs-dist@6.2.108/legacy/build/pdf.min.mjs";
const PDFJS_WORKER_URL = "https://cdn.jsdelivr.net/npm/pdfjs-dist@6.2.108/legacy/build/pdf.worker.min.mjs";
const DOCX_URL = "https://cdn.jsdelivr.net/npm/docx@9.8.1/dist/index.iife.js";
const PPTX_URL = "https://cdn.jsdelivr.net/npm/pptxgenjs@4.0.1/dist/pptxgen.bundle.js";
const OCR_URL = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
const BACKGROUND_URL = "https://cdn.jsdelivr.net/npm/@imgly/background-removal@1.5.8/+esm";

const RTL_PATTERN = /[֐-ࣿיִ-﷿ﹰ-﻿]/;

const $ = (selector) => document.querySelector(selector);

let currentTool = null;
let files = [];
let state = {};
let session = 0;
let resultUrls = [];

/* ---------- Helpers ---------- */

function createElement(tag, props = {}, ...children) {
  const element = Object.assign(document.createElement(tag), props);
  element.append(...children);
  return element;
}

function iconButton(label, title, onClick) {
  return createElement("button", {
    type: "button",
    className: "icon-button",
    textContent: label,
    title,
    onclick: onClick,
  });
}

function setStatus(message, isError = false) {
  const status = $("#status");
  status.textContent = message;
  status.classList.toggle("error", isError);
}

function baseName(file) {
  return file.name.replace(/\.[^.]+$/, "");
}

function formatSize(bytes) {
  return bytes < 1048576
    ? `${Math.max(1, Math.round(bytes / 1024))} KB`
    : `${(bytes / 1048576).toFixed(2)} MB`;
}

function addResult(data, name, type) {
  const blob = data instanceof Blob ? data : new Blob([data], { type });
  const url = URL.createObjectURL(blob);
  resultUrls.push(url);

  $("#results").append(
    createElement("a", {
      className: "button",
      href: url,
      download: name,
      textContent: `Download ${name} (${formatSize(blob.size)})`,
    })
  );
  return url;
}

function clearResults() {
  resultUrls.forEach((url) => URL.revokeObjectURL(url));
  resultUrls = [];
  $("#results").replaceChildren();
}

const loadedScripts = {};

function loadScript(url) {
  loadedScripts[url] ??= new Promise((resolve, reject) => {
    const script = createElement("script", { src: url, onload: resolve });
    script.onerror = () => {
      delete loadedScripts[url];
      script.remove();
      reject(new Error("A required library could not be loaded. Check your connection."));
    };
    document.head.append(script);
  });
  return loadedScripts[url];
}

let pdfjsPromise = null;

function getPdfjs() {
  pdfjsPromise ??= import(PDFJS_URL).then((pdfjs) => {
    pdfjs.GlobalWorkerOptions.workerSrc = PDFJS_WORKER_URL;
    return pdfjs;
  });
  return pdfjsPromise;
}

async function openWithPdfjs(file) {
  const pdfjs = await getPdfjs();
  return pdfjs.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
}

async function openWithPdfLib(file) {
  return PDFLib.PDFDocument.load(await file.arrayBuffer());
}

async function renderPage(page, scale) {
  const viewport = page.getViewport({ scale });
  const canvas = createElement("canvas", {
    width: Math.ceil(viewport.width),
    height: Math.ceil(viewport.height),
  });
  await page.render({ canvas, canvasContext: canvas.getContext("2d"), viewport }).promise;
  return canvas;
}

function canvasToBlob(canvas, type = "image/png", quality = 0.92) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error("Image export failed."))), type, quality);
  });
}

async function canvasToBytes(canvas, type, quality) {
  const blob = await canvasToBlob(canvas, type, quality);
  return new Uint8Array(await blob.arrayBuffer());
}

// Accepts input such as "1-3, 5, 8-" and returns zero based page indexes.
function parsePageRanges(text, total) {
  if (!text.trim()) {
    return [...Array(total).keys()];
  }

  const pages = [];
  for (const part of text.split(",")) {
    const match = part.trim().match(/^(\d+)(?:\s*(-)\s*(\d*))?$/);
    if (!match) {
      throw new Error(`Invalid page range: "${part.trim()}"`);
    }

    const start = Number(match[1]);
    const end = match[2] ? Number(match[3] || total) : start;
    if (start < 1 || end > total || start > end) {
      throw new Error(`Pages must be between 1 and ${total}.`);
    }

    for (let page = start; page <= end; page++) {
      pages.push(page - 1);
    }
  }
  return pages;
}

// Size of the page as the reader sees it, taking rotation into account.
function visibleBox(page) {
  const { x, y, width, height } = page.getCropBox();
  const angle = ((page.getRotation().angle % 360) + 360) % 360;
  const sideways = angle === 90 || angle === 270;
  return {
    x,
    y,
    width,
    height,
    angle,
    viewWidth: sideways ? height : width,
    viewHeight: sideways ? width : height,
  };
}

// Places a transparent full page image on top of a page.
async function stampCanvas(doc, page, canvas) {
  const image = await doc.embedPng(await canvasToBytes(canvas));
  const box = visibleBox(page);
  const origin = {
    0: [box.x, box.y],
    90: [box.x + box.width, box.y],
    180: [box.x + box.width, box.y + box.height],
    270: [box.x, box.y + box.height],
  }[box.angle];

  page.drawImage(image, {
    x: origin[0],
    y: origin[1],
    width: box.viewWidth,
    height: box.viewHeight,
    rotate: PDFLib.degrees(box.angle),
  });
}

function overlayCanvas(page, scale = 2) {
  const box = visibleBox(page);
  const canvas = createElement("canvas", {
    width: Math.round(box.viewWidth * scale),
    height: Math.round(box.viewHeight * scale),
  });
  const context = canvas.getContext("2d");
  context.scale(scale, scale);
  return { canvas, context, width: box.viewWidth, height: box.viewHeight };
}

async function savePdf(doc, name) {
  addResult(await doc.save(), name, "application/pdf");
}

/* ---------- Text extraction ---------- */

// Groups the text fragments of a page into lines, each split into cells.
async function extractLines(page) {
  const { items } = await page.getTextContent();
  const viewport = page.getViewport({ scale: 1 });
  const rows = [];

  for (const item of items) {
    if (!item.str.trim()) continue;

    const [x, y] = viewport.convertToViewportPoint(item.transform[4], item.transform[5]);
    const size = Math.hypot(item.transform[2], item.transform[3]) || 10;
    let row = rows.find((r) => Math.abs(r.y - y) < size * 0.5);
    if (!row) {
      row = { y, size, parts: [] };
      rows.push(row);
    }
    row.parts.push({ x, width: item.width, text: item.str });
  }

  rows.sort((a, b) => a.y - b.y);

  return rows.map((row) => {
    const rtl = row.parts.some((part) => RTL_PATTERN.test(part.text));
    row.parts.sort((a, b) => (rtl ? b.x - a.x : a.x - b.x));

    const cells = [];
    let previous = null;
    for (const part of row.parts) {
      const gap = previous
        ? rtl
          ? previous.x - (part.x + part.width)
          : part.x - (previous.x + previous.width)
        : 0;

      if (!previous || gap > row.size * 1.2) {
        cells.push({ x: part.x, text: part.text });
      } else {
        const space = gap > row.size * 0.15 ? " " : "";
        cells[cells.length - 1].text += space + part.text;
      }
      previous = part;
    }

    return { y: row.y, size: row.size, rtl, cells, text: cells.map((c) => c.text).join("  ") };
  });
}

/* ---------- Canvas based document layout (used by the Office converters) ---------- */

class PageWriter {
  constructor(width = 595, height = 842, margin = 48) {
    this.width = width;
    this.height = height;
    this.margin = margin;
    this.scale = 2;
    this.pages = [];
    this.newPage();
  }

  get contentWidth() {
    return this.width - this.margin * 2;
  }

  newPage(background = "#ffffff") {
    const canvas = createElement("canvas", {
      width: this.width * this.scale,
      height: this.height * this.scale,
    });
    this.context = canvas.getContext("2d");
    this.context.scale(this.scale, this.scale);
    this.context.fillStyle = background;
    this.context.fillRect(0, 0, this.width, this.height);
    this.pages.push(canvas);
    this.y = this.margin;
  }

  ensureSpace(height) {
    if (this.y + height > this.height - this.margin && this.y > this.margin) {
      this.newPage();
    }
  }

  font(run) {
    return `${run.italic ? "italic " : ""}${run.bold ? "bold " : ""}${run.size}px Arial, sans-serif`;
  }

  // Splits styled runs into lines that fit inside the given width.
  wrap(runs, width) {
    const lines = [{ tokens: [], width: 0, size: 0 }];

    const push = (token, run) => {
      const line = lines[lines.length - 1];
      this.context.font = this.font(run);
      const tokenWidth = this.context.measureText(token).width;

      if (line.width + tokenWidth > width && line.tokens.length && token.trim()) {
        lines.push({ tokens: [], width: 0, size: 0 });
        return push(token, run);
      }
      if (tokenWidth > width && token.length > 1) {
        for (const char of token) push(char, run);
        return;
      }
      line.tokens.push({ text: token, run, width: tokenWidth });
      line.width += tokenWidth;
      line.size = Math.max(line.size, run.size);
    };

    for (const run of runs) {
      for (const token of run.text.split(/(\n|\s+)/)) {
        if (token === "\n") {
          lines.push({ tokens: [], width: 0, size: run.size });
        } else if (token) {
          push(token.replace(/\t/g, "    "), run);
        }
      }
    }
    return lines;
  }

  drawLine(line, x, width, y, align) {
    const context = this.context;
    const rtl = RTL_PATTERN.test(line.tokens.map((t) => t.text).join(""));
    const offset = align === "center" ? (width - line.width) / 2
      : align === "right" || (rtl && align !== "left") ? width - line.width
      : 0;

    context.textBaseline = "alphabetic";
    context.direction = rtl ? "rtl" : "ltr";
    context.textAlign = "left";

    let cursor = rtl ? x + offset + line.width : x + offset;
    for (const token of line.tokens) {
      context.font = this.font(token.run);
      context.fillStyle = token.run.color || "#111111";
      if (rtl) cursor -= token.width;
      context.fillText(token.text, cursor, y + line.size);
      if (!rtl) cursor += token.width;
    }
  }

  paragraph(runs, { align, indent = 0, after = 6 } = {}) {
    const width = this.contentWidth - indent;
    for (const line of this.wrap(runs, width)) {
      const height = (line.size || 11) * 1.4;
      this.ensureSpace(height);
      this.drawLine(line, this.margin + indent, width, this.y, align);
      this.y += height;
    }
    this.y += after;
  }

  // A box places the table at a fixed position instead of flowing it onto new pages.
  table(rows, widths, box) {
    const total = widths.reduce((sum, w) => sum + w, 0);
    const ratio = Math.min(1, (box?.width ?? this.contentWidth) / total);
    if (box) this.y = box.top;
    const padding = 4 * ratio;

    for (const row of rows) {
      const cells = row.map((runs, i) => {
        const width = (widths[i] || 60) * ratio;
        const scaled = runs.map((run) => ({ ...run, size: run.size * ratio }));
        return { width, lines: this.wrap(scaled, width - padding * 2) };
      });
      const heights = cells.map((cell) =>
        cell.lines.reduce((sum, line) => sum + (line.size || 10 * ratio) * 1.35, padding * 2)
      );
      const rowHeight = Math.max(...heights);
      if (!box) this.ensureSpace(rowHeight);

      let x = box ? box.left : this.margin;
      for (const cell of cells) {
        this.context.strokeStyle = "#b9bfca";
        this.context.lineWidth = 0.6;
        this.context.strokeRect(x, this.y, cell.width, rowHeight);

        let y = this.y + padding;
        for (const line of cell.lines) {
          this.drawLine(line, x + padding, cell.width - padding * 2, y);
          y += (line.size || 10 * ratio) * 1.35;
        }
        x += cell.width;
      }
      this.y += rowHeight;
    }
    this.y += 10;
  }

  image(bitmap, width, height) {
    const ratio = Math.min(1, this.contentWidth / width, (this.height - this.margin * 2) / height);
    this.ensureSpace(height * ratio);
    this.context.drawImage(bitmap, this.margin, this.y, width * ratio, height * ratio);
    this.y += height * ratio + 8;
  }

  async toPdf() {
    const doc = await PDFLib.PDFDocument.create();
    for (const canvas of this.pages) {
      const image = await doc.embedJpg(await canvasToBytes(canvas, "image/jpeg", 0.92));
      const page = doc.addPage([this.width, this.height]);
      page.drawImage(image, { x: 0, y: 0, width: this.width, height: this.height });
    }
    return doc;
  }
}

/* ---------- Office file readers ---------- */

const byTag = (node, name) => [...node.getElementsByTagName(name)];
const childrenOf = (node, name) => [...(node?.children || [])].filter((c) => c.nodeName === name);
const child = (node, name) => childrenOf(node, name)[0];

async function openOffice(file) {
  try {
    return await JSZip.loadAsync(await file.arrayBuffer());
  } catch {
    throw new Error("This file could not be opened. Old .doc, .xls and .ppt files are not supported.");
  }
}

async function readXml(zip, path) {
  const entry = zip.file(path);
  if (!entry) return null;
  return new DOMParser().parseFromString(await entry.async("string"), "application/xml");
}

function resolvePath(base, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/").slice(0, -1);
  for (const piece of target.split("/")) {
    if (piece === "..") parts.pop();
    else parts.push(piece);
  }
  return parts.join("/");
}

async function readRelations(zip, path) {
  const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
  const xml = await readXml(zip, relsPath);
  const relations = {};
  for (const node of xml ? byTag(xml, "Relationship") : []) {
    relations[node.getAttribute("Id")] = {
      type: node.getAttribute("Type"),
      path: resolvePath(path, node.getAttribute("Target")),
    };
  }
  return relations;
}

async function loadBitmap(zip, path) {
  const entry = path && zip.file(path);
  if (!entry) return null;
  try {
    return await createImageBitmap(await entry.async("blob"));
  } catch {
    return null; // vector formats such as EMF cannot be drawn by the browser
  }
}

/* ---------- Word to PDF ---------- */

const HEADING_SIZES = { Title: 24, Heading1: 18, Heading2: 15, Heading3: 13 };

function wordRuns(paragraph, baseSize, heading) {
  return byTag(paragraph, "w:r").map((run) => {
    const props = child(run, "w:rPr");
    const flag = (name) => {
      const node = child(props, name);
      return Boolean(node) && !["0", "false"].includes(node.getAttribute("w:val"));
    };
    const size = child(props, "w:sz")?.getAttribute("w:val");
    const color = child(props, "w:color")?.getAttribute("w:val");

    let text = "";
    for (const node of run.children) {
      if (node.nodeName === "w:t") text += node.textContent;
      if (node.nodeName === "w:tab") text += "\t";
      if (node.nodeName === "w:br" && node.getAttribute("w:type") !== "page") text += "\n";
    }

    return {
      text,
      size: size ? Number(size) / 2 : baseSize,
      bold: heading || flag("w:b"),
      italic: flag("w:i"),
      color: color && color !== "auto" ? `#${color}` : null,
    };
  });
}

async function wordParagraph(node, writer, zip, relations) {
  const props = child(node, "w:pPr");
  const style = child(props, "w:pStyle")?.getAttribute("w:val") || "";
  const jc = child(props, "w:jc")?.getAttribute("w:val");
  const align = { center: "center", right: "right", end: "right" }[jc];
  const isList = Boolean(child(props, "w:numPr")) || style.startsWith("List");
  const breaksPage = byTag(node, "w:br").some((br) => br.getAttribute("w:type") === "page");

  const runs = wordRuns(node, HEADING_SIZES[style] || 11, style in HEADING_SIZES);
  if (isList && runs.some((r) => r.text)) {
    runs.unshift({ text: "•  ", size: 11 });
  }

  if (runs.some((r) => r.text.trim())) {
    writer.paragraph(runs, { align, indent: isList ? 18 : 0 });
  } else if (!byTag(node, "a:blip").length && !breaksPage) {
    writer.y += 12;
  }

  for (const drawing of byTag(node, "w:drawing")) {
    const id = byTag(drawing, "a:blip")[0]?.getAttribute("r:embed");
    const bitmap = await loadBitmap(zip, relations[id]?.path);
    if (!bitmap) continue;

    const extent = byTag(drawing, "wp:extent")[0];
    const width = extent ? Number(extent.getAttribute("cx")) / 12700 : bitmap.width * 0.75;
    const height = extent ? Number(extent.getAttribute("cy")) / 12700 : bitmap.height * 0.75;
    writer.image(bitmap, width, height);
  }

  if (breaksPage) writer.newPage();
}

async function wordToPdf(file) {
  const zip = await openOffice(file);
  const path = "word/document.xml";
  const xml = await readXml(zip, path);
  if (!xml) throw new Error("Please choose a valid .docx file.");

  const relations = await readRelations(zip, path);
  const writer = new PageWriter();

  for (const node of byTag(xml, "w:body")[0].children) {
    if (node.nodeName === "w:p") {
      await wordParagraph(node, writer, zip, relations);
    } else if (node.nodeName === "w:tbl") {
      const rows = childrenOf(node, "w:tr").map((row) =>
        childrenOf(row, "w:tc").map((cell) =>
          childrenOf(cell, "w:p").flatMap((p, i) => [
            ...(i ? [{ text: "\n", size: 10 }] : []),
            ...wordRuns(p, 10, false),
          ])
        )
      );
      const columns = Math.max(...rows.map((r) => r.length));
      writer.table(rows, Array(columns).fill(writer.contentWidth / columns));
    }
  }
  return writer.toPdf();
}

/* ---------- Excel to PDF ---------- */

function columnIndex(reference) {
  const letters = reference.match(/^[A-Z]+/)[0];
  return [...letters].reduce((total, c) => total * 26 + c.charCodeAt(0) - 64, 0) - 1;
}

function formatCell(value, formatId, formatCode) {
  const number = Number(value);
  const code = (formatCode || "").replace(/"[^"]*"|\[[^\]]*\]/g, "");

  if ((formatId >= 14 && formatId <= 22) || /[dy]/i.test(code)) {
    return new Date(Math.round((number - 25569) * 86400000)).toISOString().slice(0, 10);
  }
  if (formatId === 9 || formatId === 10 || code.includes("%")) {
    return `${(number * 100).toFixed(formatId === 10 || code.includes(".") ? 2 : 0)}%`;
  }
  return String(Number(number.toPrecision(12)));
}

async function excelToPdf(file) {
  const zip = await openOffice(file);
  const workbookPath = "xl/workbook.xml";
  const workbook = await readXml(zip, workbookPath);
  if (!workbook) throw new Error("Please choose a valid .xlsx file.");

  const relations = await readRelations(zip, workbookPath);
  const shared = await readXml(zip, "xl/sharedStrings.xml");
  const strings = shared
    ? byTag(shared, "si").map((si) => byTag(si, "t").map((t) => t.textContent).join(""))
    : [];

  const styles = await readXml(zip, "xl/styles.xml");
  const codes = {};
  let cellFormats = [];
  if (styles) {
    for (const format of byTag(styles, "numFmt")) {
      codes[format.getAttribute("numFmtId")] = format.getAttribute("formatCode");
    }
    cellFormats = childrenOf(byTag(styles, "cellXfs")[0], "xf").map((xf) =>
      Number(xf.getAttribute("numFmtId"))
    );
  }

  const writer = new PageWriter(842, 595, 36);
  let first = true;

  for (const sheet of byTag(workbook, "sheet")) {
    const xml = await readXml(zip, relations[sheet.getAttribute("r:id")].path);
    if (!xml) continue;

    const rows = [];
    let columns = 0;
    for (const row of byTag(xml, "row")) {
      const values = [];
      for (const cell of childrenOf(row, "c")) {
        const type = cell.getAttribute("t");
        let value = child(cell, "v")?.textContent ?? "";

        if (type === "s") {
          value = strings[Number(value)] ?? "";
        } else if (type === "inlineStr") {
          value = byTag(cell, "t").map((t) => t.textContent).join("");
        } else if (type === "b") {
          value = value === "1" ? "TRUE" : "FALSE";
        } else if (value !== "" && type !== "str" && type !== "e") {
          const formatId = cellFormats[Number(cell.getAttribute("s") || 0)];
          value = formatCell(value, formatId, codes[formatId]);
        }
        values[columnIndex(cell.getAttribute("r"))] = value;
      }
      columns = Math.max(columns, values.length);
      rows.push(values);
    }
    if (!columns) continue;

    if (!first) writer.newPage();
    first = false;
    writer.paragraph([{ text: sheet.getAttribute("name"), size: 14, bold: true }]);

    const widths = Array.from({ length: columns }, (_, i) => {
      const longest = Math.max(...rows.map((r) => String(r[i] ?? "").length), 4);
      return Math.min(longest * 5.5 + 10, 220);
    });
    writer.table(
      rows.map((row) => widths.map((_, i) => [{ text: String(row[i] ?? ""), size: 10 }])),
      widths
    );
  }

  if (first) throw new Error("The workbook has no data.");
  return writer.toPdf();
}

/* ---------- PowerPoint to PDF ---------- */

const EMU = 12700;

function readFrame(node) {
  const transform = byTag(node, "a:xfrm")[0] || byTag(node, "p:xfrm")[0];
  const offset = transform && byTag(transform, "a:off")[0];
  const size = transform && byTag(transform, "a:ext")[0];
  if (!offset || !size) return null;

  return {
    x: Number(offset.getAttribute("x")) / EMU,
    y: Number(offset.getAttribute("y")) / EMU,
    width: Number(size.getAttribute("cx")) / EMU,
    height: Number(size.getAttribute("cy")) / EMU,
  };
}

// Placeholders usually take their position from the slide layout or master.
function inheritedFrame(shape, parents) {
  const holder = byTag(shape, "p:ph")[0];
  if (!holder) return null;

  const type = holder.getAttribute("type");
  const idx = holder.getAttribute("idx");

  for (const parent of parents) {
    const match = byTag(parent, "p:sp").find((candidate) => {
      const other = byTag(candidate, "p:ph")[0];
      if (!other) return false;
      return (idx && other.getAttribute("idx") === idx) || (type && other.getAttribute("type") === type);
    });
    const frame = match && readFrame(match);
    if (frame) return frame;
  }
  return null;
}

function solidColor(node) {
  const value = child(child(node, "a:solidFill"), "a:srgbClr")?.getAttribute("val");
  return value ? `#${value}` : null;
}

function drawSlideText(writer, shape, frame) {
  const type = byTag(shape, "p:ph")[0]?.getAttribute("type") || "";
  const isTitle = type === "title" || type === "ctrTitle";
  const isBody = Boolean(byTag(shape, "p:ph")[0]) && !isTitle && type !== "subTitle";
  const defaultSize = isTitle ? 36 : 18;
  let y = frame.y + 4;

  for (const paragraph of byTag(shape, "a:p")) {
    const props = child(paragraph, "a:pPr");
    const align = { ctr: "center", r: "right" }[props?.getAttribute("algn")]
      || (type === "ctrTitle" || type === "subTitle" ? "center" : undefined);

    const runs = [...paragraph.children]
      .filter((n) => n.nodeName === "a:r" || n.nodeName === "a:fld")
      .map((run) => {
        const style = child(run, "a:rPr");
        return {
          text: child(run, "a:t")?.textContent || "",
          size: style?.getAttribute("sz") ? Number(style.getAttribute("sz")) / 100 : defaultSize,
          bold: isTitle || style?.getAttribute("b") === "1",
          italic: style?.getAttribute("i") === "1",
          color: solidColor(style),
        };
      });

    if (!runs.some((r) => r.text)) {
      y += defaultSize * 0.8;
      continue;
    }
    if (isBody && !child(props, "a:buNone")) {
      runs.unshift({ text: "•  ", size: runs[0].size });
    }

    for (const line of writer.wrap(runs, frame.width - 12)) {
      writer.drawLine(line, frame.x + 6, frame.width - 12, y, align);
      y += line.size * 1.2;
    }
    y += 4;
  }
}

async function powerpointToPdf(file) {
  const zip = await openOffice(file);
  const mainPath = "ppt/presentation.xml";
  const presentation = await readXml(zip, mainPath);
  if (!presentation) throw new Error("Please choose a valid .pptx file.");

  const size = byTag(presentation, "p:sldSz")[0];
  const writer = new PageWriter(
    Number(size.getAttribute("cx")) / EMU,
    Number(size.getAttribute("cy")) / EMU,
    0
  );
  writer.pages = [];

  const mainRelations = await readRelations(zip, mainPath);

  for (const slideId of byTag(presentation, "p:sldId")) {
    const slidePath = mainRelations[slideId.getAttribute("r:id")].path;
    const slide = await readXml(zip, slidePath);
    const relations = await readRelations(zip, slidePath);

    const parents = [];
    let path = slidePath;
    let links = relations;
    for (const kind of ["slideLayout", "slideMaster"]) {
      const link = Object.values(links).find((r) => r.type.endsWith(`/${kind}`));
      if (!link) break;
      path = link.path;
      links = await readRelations(zip, path);
      parents.push(await readXml(zip, path));
    }

    const background = [slide, ...parents]
      .map((xml) => byTag(xml, "p:bgPr")[0])
      .find(Boolean);
    writer.newPage((background && solidColor(background)) || "#ffffff");

    for (const node of byTag(slide, "p:spTree")[0].querySelectorAll("*")) {
      if (node.nodeName === "p:pic") {
        const id = byTag(node, "a:blip")[0]?.getAttribute("r:embed");
        const bitmap = await loadBitmap(zip, relations[id]?.path);
        const frame = readFrame(node) || inheritedFrame(node, parents);
        if (bitmap && frame) {
          writer.context.drawImage(bitmap, frame.x, frame.y, frame.width, frame.height);
        }
      } else if (node.nodeName === "p:sp") {
        const frame = readFrame(node) || inheritedFrame(node, parents);
        if (!frame) continue;

        const fill = solidColor(child(node, "p:spPr"));
        if (fill) {
          writer.context.fillStyle = fill;
          writer.context.fillRect(frame.x, frame.y, frame.width, frame.height);
        }
        drawSlideText(writer, node, frame);
      } else if (node.nodeName === "p:graphicFrame") {
        const frame = readFrame(node);
        const rows = byTag(node, "a:tr").map((row) =>
          childrenOf(row, "a:tc").map((cell) => [
            { text: byTag(cell, "a:t").map((t) => t.textContent).join(""), size: 14 },
          ])
        );
        if (!frame || !rows.length) continue;

        const widths = byTag(node, "a:gridCol").map((c) => Number(c.getAttribute("w")) / EMU);
        writer.table(rows, widths, { left: frame.x, top: frame.y, width: frame.width });
      }
    }
  }

  if (!writer.pages.length) throw new Error("The presentation has no slides.");
  return writer.toPdf();
}

/* ---------- XLSX writer ---------- */

function escapeXml(text) {
  return text
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
}

function columnName(index) {
  let name = "";
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  }
  return name;
}

async function buildWorkbook(sheets) {
  const zip = new JSZip();
  const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const type = "application/vnd.openxmlformats-officedocument.spreadsheetml";

  sheets.forEach((rows, s) => {
    const data = rows.map((row, r) => {
      const cells = row.map((value, c) => {
        const ref = `${columnName(c)}${r + 1}`;
        // Keep values with leading zeros (phone numbers, codes) as text.
        return /^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(value)
          ? `<c r="${ref}"><v>${value}</v></c>`
          : `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(value)}</t></is></c>`;
      });
      return `<row r="${r + 1}">${cells.join("")}</row>`;
    });
    zip.file(
      `xl/worksheets/sheet${s + 1}.xml`,
      `${header}<worksheet xmlns="${main}"><sheetData>${data.join("")}</sheetData></worksheet>`
    );
  });

  const list = (callback) => sheets.map((_, i) => callback(i + 1)).join("");

  zip.file(
    "[Content_Types].xml",
    `${header}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/>` +
      list((i) => `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="${type}.worksheet+xml"/>`) +
      "</Types>"
  );
  zip.file(
    "_rels/.rels",
    `${header}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${rels}/officeDocument" Target="xl/workbook.xml"/></Relationships>`
  );
  zip.file(
    "xl/workbook.xml",
    `${header}<workbook xmlns="${main}" xmlns:r="${rels}"><sheets>` +
      list((i) => `<sheet name="Page ${i}" sheetId="${i}" r:id="rId${i}"/>`) +
      "</sheets></workbook>"
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `${header}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      list((i) => `<Relationship Id="rId${i}" Type="${rels}/worksheet" Target="worksheets/sheet${i}.xml"/>`) +
      "</Relationships>"
  );

  return zip.generateAsync({ type: "blob", mimeType: `${type}.sheet`, compression: "DEFLATE" });
}

/* ---------- Page organizer ---------- */

async function addThumbnails(file, grid) {
  const pdf = await openWithPdfjs(file);
  const source = state.sources.push(file) - 1;

  for (let number = 1; number <= pdf.numPages; number++) {
    const page = await pdf.getPage(number);
    const canvas = await renderPage(page, 160 / page.getViewport({ scale: 1 }).width);
    grid.append(pageCard({ source, index: number - 1 }, canvas));
  }
}

function pageCard(info, canvas) {
  const card = createElement("div", { className: "page-item", draggable: true });
  card.info = { ...info, rotation: 0 };

  const rotate = () => {
    card.info.rotation = (card.info.rotation + 90) % 360;
    canvas.style.transform = `rotate(${card.info.rotation}deg)`;
  };

  card.append(
    canvas,
    createElement(
      "div",
      {},
      iconButton("←", "Move left", () => card.previousElementSibling?.before(card)),
      iconButton("↻", "Rotate", rotate),
      iconButton("✕", "Delete", () => card.remove()),
      iconButton("→", "Move right", () => card.nextElementSibling?.after(card))
    )
  );

  card.ondragstart = () => (state.dragged = card);
  card.ondragover = (event) => event.preventDefault();
  card.ondrop = (event) => {
    event.preventDefault();
    event.stopPropagation();
    const dragged = state.dragged;
    if (!dragged || dragged === card) return;

    const cards = [...card.parentNode.children];
    if (cards.indexOf(dragged) < cards.indexOf(card)) card.after(dragged);
    else card.before(dragged);
  };
  return card;
}

async function setupOrganizer() {
  state = { sources: [] };
  const grid = createElement("div", { className: "page-grid" });

  const extra = createElement("input", { type: "file", accept: ".pdf", hidden: true });
  extra.onchange = async () => {
    if (!extra.files[0]) return;
    try {
      await addThumbnails(extra.files[0], grid);
    } catch (error) {
      setStatus(error.message, true);
    }
    extra.value = "";
  };

  const blank = () => {
    const canvas = createElement("canvas", { width: 160, height: 226 });
    canvas.getContext("2d").fillStyle = "#fff";
    canvas.getContext("2d").fillRect(0, 0, 160, 226);
    grid.append(pageCard({ blank: true }, canvas));
  };

  const toolbar = createElement(
    "div",
    { className: "editor-bar" },
    iconButton("+ Add PDF", "Add pages from another file", () => extra.click()),
    iconButton("+ Blank page", "Add an empty page", blank),
    extra
  );

  $("#preview").append(toolbar, grid);
  await addThumbnails(files[0], grid);
}

async function organizePdf() {
  const cards = [...document.querySelectorAll(".page-item")];
  if (!cards.length) throw new Error("There are no pages left.");

  const output = await PDFLib.PDFDocument.create();
  const sources = await Promise.all(state.sources.map(openWithPdfLib));

  for (const { info } of cards) {
    let page;
    if (info.blank) {
      page = output.addPage([595, 842]);
    } else {
      const [copy] = await output.copyPages(sources[info.source], [info.index]);
      page = output.addPage(copy);
    }
    page.setRotation(PDFLib.degrees((page.getRotation().angle + info.rotation) % 360));
  }
  await savePdf(output, `${baseName(files[0])}-organized.pdf`);
}

/* ---------- PDF editor ---------- */

function drawShape(context, shape) {
  const { type, x, y, x2, y2 } = shape;
  context.strokeStyle = context.fillStyle = shape.color;
  context.lineWidth = shape.size / 5;
  context.lineCap = context.lineJoin = "round";
  context.beginPath();

  if (type === "text") {
    context.font = `${shape.size}px Arial, sans-serif`;
    context.textBaseline = "top";
    context.direction = RTL_PATTERN.test(shape.text) ? "rtl" : "ltr";
    context.textAlign = "left";
    context.fillText(shape.text, x, y);
  } else if (type === "image") {
    context.drawImage(shape.image, x, y, x2 - x, y2 - y);
  } else if (type === "rectangle") {
    context.strokeRect(x, y, x2 - x, y2 - y);
  } else if (type === "ellipse") {
    context.ellipse((x + x2) / 2, (y + y2) / 2, Math.abs(x2 - x) / 2, Math.abs(y2 - y) / 2, 0, 0, Math.PI * 2);
    context.stroke();
  } else if (type === "line") {
    context.moveTo(x, y);
    context.lineTo(x2, y2);
    context.stroke();
  } else {
    context.moveTo(x, y);
    shape.points.forEach(([px, py]) => context.lineTo(px, py));
    context.stroke();
  }
}

async function setupEditor() {
  const pdf = await openWithPdfjs(files[0]);
  state = { number: 1, tool: "text", shapes: {}, image: null, draft: null };

  const base = createElement("canvas");
  const layer = createElement("canvas");
  const label = createElement("span");
  const textInput = createElement("input", { type: "text", placeholder: "Your text", value: "Your text" });
  const colorInput = createElement("input", { type: "color", value: "#d9232e" });
  const sizeInput = createElement("input", { type: "range", min: 8, max: 60, value: 18, title: "Size" });
  const imageInput = createElement("input", { type: "file", accept: "image/*", hidden: true });
  const shapes = () => (state.shapes[state.number] ??= []);
  let ratio = 1;

  const redraw = () => {
    const context = layer.getContext("2d");
    context.setTransform(1, 0, 0, 1, 0, 0);
    context.clearRect(0, 0, layer.width, layer.height);
    context.scale(ratio, ratio);
    shapes().forEach((shape) => drawShape(context, shape));
    if (state.draft) drawShape(context, state.draft);
  };

  const showPage = async () => {
    const page = await pdf.getPage(state.number);
    ratio = Math.min(1.5, 850 / page.getViewport({ scale: 1 }).width);
    const rendered = await renderPage(page, ratio);
    base.width = layer.width = rendered.width;
    base.height = layer.height = rendered.height;
    base.getContext("2d").drawImage(rendered, 0, 0);
    label.textContent = `Page ${state.number} / ${pdf.numPages}`;
    redraw();
  };

  const turnPage = (step) => {
    state.number = Math.min(pdf.numPages, Math.max(1, state.number + step));
    showPage();
  };

  const toolButtons = ["Text", "Draw", "Line", "Rectangle", "Ellipse", "Image"].map((name) => {
    const button = iconButton(name, name, () => {
      state.tool = name.toLowerCase();
      toolButtons.forEach((b) => b.classList.toggle("active", b === button));
      if (state.tool === "image") imageInput.click();
    });
    return button;
  });
  toolButtons[0].classList.add("active");

  imageInput.onchange = async () => {
    if (imageInput.files[0]) {
      state.image = await createImageBitmap(imageInput.files[0]);
      setStatus("Now click on the page to place the image.");
    }
  };

  const point = (event) => {
    const box = layer.getBoundingClientRect();
    return [
      ((event.clientX - box.left) * layer.width) / box.width / ratio,
      ((event.clientY - box.top) * layer.height) / box.height / ratio,
    ];
  };

  layer.onpointerdown = (event) => {
    const [x, y] = point(event);
    const style = { x, y, x2: x, y2: y, color: colorInput.value, size: Number(sizeInput.value) };

    if (state.tool === "text") {
      if (textInput.value.trim()) shapes().push({ ...style, type: "text", text: textInput.value });
    } else if (state.tool === "image") {
      if (!state.image) return setStatus("Choose an image first.", true);
      const width = style.size * 8;
      const height = (width * state.image.height) / state.image.width;
      shapes().push({ ...style, type: "image", image: state.image, x2: x + width, y2: y + height });
    } else {
      layer.setPointerCapture(event.pointerId);
      state.draft = { ...style, type: state.tool, points: [] };
    }
    redraw();
  };

  layer.onpointermove = (event) => {
    if (!state.draft) return;
    const [x, y] = point(event);
    Object.assign(state.draft, { x2: x, y2: y });
    state.draft.points.push([x, y]);
    redraw();
  };

  layer.onpointerup = () => {
    if (!state.draft) return;
    shapes().push(state.draft);
    state.draft = null;
  };

  $("#preview").append(
    createElement(
      "div",
      { className: "editor-bar" },
      ...toolButtons,
      textInput,
      colorInput,
      sizeInput,
      iconButton("Undo", "Undo", () => {
        shapes().pop();
        redraw();
      }),
      imageInput
    ),
    createElement(
      "div",
      { className: "editor-bar" },
      iconButton("‹", "Previous page", () => turnPage(-1)),
      label,
      iconButton("›", "Next page", () => turnPage(1))
    ),
    createElement("div", { className: "editor-page" }, base, layer)
  );
  await showPage();
}

async function editPdf() {
  const edited = Object.entries(state.shapes).filter(([, list]) => list.length);
  if (!edited.length) throw new Error("Add something to the document first.");

  const doc = await openWithPdfLib(files[0]);
  for (const [number, list] of edited) {
    const page = doc.getPage(number - 1);
    const overlay = overlayCanvas(page);
    list.forEach((shape) => drawShape(overlay.context, shape));
    await stampCanvas(doc, page, overlay.canvas);
  }
  await savePdf(doc, `${baseName(files[0])}-edited.pdf`);
}

/* ---------- Background removal ---------- */

// Clears every pixel connected to the border that is close to the corner color.
async function removeSolidBackground(file, tolerance) {
  const bitmap = await createImageBitmap(file);
  const { width, height } = bitmap;
  const canvas = createElement("canvas", { width, height });
  const context = canvas.getContext("2d", { willReadFrequently: true });
  context.drawImage(bitmap, 0, 0);

  const image = context.getImageData(0, 0, width, height);
  const data = image.data;
  const target = [data[0], data[1], data[2]];
  const visited = new Uint8Array(width * height);
  const stack = [];

  for (let x = 0; x < width; x++) stack.push(x, (height - 1) * width + x);
  for (let y = 0; y < height; y++) stack.push(y * width, y * width + width - 1);

  while (stack.length) {
    const index = stack.pop();
    if (visited[index]) continue;
    visited[index] = 1;

    const offset = index * 4;
    const distance = Math.hypot(
      data[offset] - target[0],
      data[offset + 1] - target[1],
      data[offset + 2] - target[2]
    );
    if (distance > tolerance) continue;
    data[offset + 3] = 0;

    const x = index % width;
    if (x > 0) stack.push(index - 1);
    if (x < width - 1) stack.push(index + 1);
    if (index >= width) stack.push(index - width);
    if (index < width * (height - 1)) stack.push(index + width);
  }

  context.putImageData(image, 0, 0);
  return canvasToBlob(canvas);
}

/* ---------- Tool definitions ---------- */

const select = (name, label, choices) => ({ name, label, type: "select", choices });
const field = (name, label, type, value, extra = {}) => ({ name, label, type, value, ...extra });

const PDF = { accept: ".pdf", hint: "or drop a PDF file here" };
const IMAGES = { accept: "image/jpeg,image/png,image/webp", hint: "or drop images here" };

const TOOLS = {
  "merge-pdf": {
    ...PDF,
    multiple: true,
    hint: "or drop two or more PDF files here",
    action: "Merge PDF",
    async run() {
      if (files.length < 2) throw new Error("Choose at least two PDF files.");
      const output = await PDFLib.PDFDocument.create();
      for (const file of files) {
        const source = await openWithPdfLib(file);
        const pages = await output.copyPages(source, source.getPageIndices());
        pages.forEach((page) => output.addPage(page));
      }
      await savePdf(output, "merged.pdf");
    },
  },

  "split-pdf": {
    ...PDF,
    action: "Split PDF",
    options: [
      select("mode", "Mode", [["extract", "Extract pages into one PDF"], ["each", "One PDF per page (ZIP)"]]),
      field("range", "Pages (empty = all)", "text", "", { placeholder: "1-3, 5" }),
    ],
    async run({ mode, range }) {
      const source = await openWithPdfLib(files[0]);
      const indexes = parsePageRanges(range, source.getPageCount());
      const name = baseName(files[0]);

      const build = async (selection) => {
        const output = await PDFLib.PDFDocument.create();
        const pages = await output.copyPages(source, selection);
        pages.forEach((page) => output.addPage(page));
        return output.save();
      };

      if (mode === "extract") {
        addResult(await build(indexes), `${name}-pages.pdf`, "application/pdf");
        return;
      }
      const zip = new JSZip();
      for (const index of indexes) {
        zip.file(`${name}-page-${index + 1}.pdf`, await build([index]));
      }
      addResult(await zip.generateAsync({ type: "blob" }), `${name}-split.zip`);
    },
  },

  "compress-pdf": {
    ...PDF,
    action: "Compress PDF",
    options: [
      select("level", "Compression", [
        ["light", "Light (text stays selectable)"],
        ["medium", "Strong (pages become images)"],
        ["high", "Maximum (pages become images)"],
      ]),
    ],
    async run({ level }) {
      let bytes;
      if (level === "light") {
        bytes = await (await openWithPdfLib(files[0])).save({ useObjectStreams: true });
      } else {
        const [scale, quality] = level === "medium" ? [1.5, 0.7] : [1.1, 0.5];
        const pdf = await openWithPdfjs(files[0]);
        const output = await PDFLib.PDFDocument.create();

        for (let number = 1; number <= pdf.numPages; number++) {
          setStatus(`Compressing page ${number} of ${pdf.numPages}...`);
          const page = await pdf.getPage(number);
          const canvas = await renderPage(page, scale);
          const image = await output.embedJpg(await canvasToBytes(canvas, "image/jpeg", quality));
          const { width, height } = page.getViewport({ scale: 1 });
          output.addPage([width, height]).drawImage(image, { x: 0, y: 0, width, height });
        }
        bytes = await output.save();
      }

      if (bytes.length >= files[0].size) {
        return "This file is already well optimized, so it could not be made smaller.";
      }
      addResult(bytes, `${baseName(files[0])}-compressed.pdf`, "application/pdf");
      return `Done. Size reduced by ${Math.round((1 - bytes.length / files[0].size) * 100)}%.`;
    },
  },

  "organize-pdf": { ...PDF, action: "Save PDF", setup: setupOrganizer, run: organizePdf },

  "pdf-to-word": {
    ...PDF,
    action: "Convert to Word",
    async run() {
      await loadScript(DOCX_URL);
      const pdf = await openWithPdfjs(files[0]);
      const sections = [];
      let found = false;

      for (let number = 1; number <= pdf.numPages; number++) {
        const lines = await extractLines(await pdf.getPage(number));
        found ||= lines.length > 0;
        sections.push({
          children: lines.map(
            (line) =>
              new docx.Paragraph({
                bidirectional: line.rtl,
                children: [
                  new docx.TextRun({
                    text: line.text,
                    size: Math.round(line.size * 2),
                    rightToLeft: line.rtl,
                  }),
                ],
              })
          ),
        });
      }
      if (!found) throw new Error("No text found. This looks like a scanned file, try OCR PDF.");

      const blob = await docx.Packer.toBlob(new docx.Document({ sections }));
      addResult(blob, `${baseName(files[0])}.docx`);
    },
  },

  "pdf-to-powerpoint": {
    ...PDF,
    action: "Convert to PowerPoint",
    async run() {
      await loadScript(PPTX_URL);
      const pdf = await openWithPdfjs(files[0]);
      const deck = new PptxGenJS();
      const first = (await pdf.getPage(1)).getViewport({ scale: 1 });
      const slideWidth = 10;
      const slideHeight = (10 * first.height) / first.width;
      deck.defineLayout({ name: "PDF", width: slideWidth, height: slideHeight });
      deck.layout = "PDF";

      for (let number = 1; number <= pdf.numPages; number++) {
        const canvas = await renderPage(await pdf.getPage(number), 2);
        const ratio = Math.min(slideWidth / canvas.width, slideHeight / canvas.height);
        const w = canvas.width * ratio;
        const h = canvas.height * ratio;
        deck.addSlide().addImage({
          data: canvas.toDataURL("image/jpeg", 0.92),
          x: (slideWidth - w) / 2,
          y: (slideHeight - h) / 2,
          w,
          h,
        });
      }
      addResult(await deck.write({ outputType: "blob" }), `${baseName(files[0])}.pptx`);
    },
  },

  "pdf-to-excel": {
    ...PDF,
    action: "Convert to Excel",
    async run() {
      const pdf = await openWithPdfjs(files[0]);
      const sheets = [];

      for (let number = 1; number <= pdf.numPages; number++) {
        const lines = await extractLines(await pdf.getPage(number));

        // Cells that start at about the same position belong to the same column.
        const columns = [];
        const positions = lines.flatMap((l) => l.cells.map((c) => c.x)).sort((a, b) => a - b);
        for (const x of positions) {
          if (!columns.length || x - columns[columns.length - 1] > 25) columns.push(x);
        }

        sheets.push(
          lines.map((line) => {
            const row = [];
            for (const cell of line.cells) {
              const column = columns.findLastIndex((start) => cell.x >= start - 1);
              row[column] = row[column] ? `${row[column]} ${cell.text}` : cell.text;
            }
            return Array.from(row, (value) => value ?? "");
          })
        );
      }
      if (!sheets.some((rows) => rows.length)) {
        throw new Error("No text found. This looks like a scanned file, try OCR PDF.");
      }
      addResult(await buildWorkbook(sheets), `${baseName(files[0])}.xlsx`);
    },
  },

  "word-to-pdf": {
    accept: ".docx",
    hint: "or drop a .docx file here",
    action: "Convert to PDF",
    async run() {
      await savePdf(await wordToPdf(files[0]), `${baseName(files[0])}.pdf`);
    },
  },

  "powerpoint-to-pdf": {
    accept: ".pptx",
    hint: "or drop a .pptx file here",
    action: "Convert to PDF",
    async run() {
      await savePdf(await powerpointToPdf(files[0]), `${baseName(files[0])}.pdf`);
    },
  },

  "excel-to-pdf": {
    accept: ".xlsx",
    hint: "or drop an .xlsx file here",
    action: "Convert to PDF",
    async run() {
      await savePdf(await excelToPdf(files[0]), `${baseName(files[0])}.pdf`);
    },
  },

  "pdf-to-jpg": {
    ...PDF,
    action: "Convert to JPG",
    options: [select("scale", "Quality", [["2", "High"], ["1.2", "Normal"], ["3", "Very high"]])],
    async run({ scale }) {
      const pdf = await openWithPdfjs(files[0]);
      const name = baseName(files[0]);
      const zip = new JSZip();

      for (let number = 1; number <= pdf.numPages; number++) {
        setStatus(`Rendering page ${number} of ${pdf.numPages}...`);
        const canvas = await renderPage(await pdf.getPage(number), Number(scale));
        const blob = await canvasToBlob(canvas, "image/jpeg", 0.92);
        if (pdf.numPages === 1) {
          addResult(blob, `${name}.jpg`);
          return;
        }
        zip.file(`${name}-page-${number}.jpg`, blob);
      }
      addResult(await zip.generateAsync({ type: "blob" }), `${name}-images.zip`);
    },
  },

  "jpg-to-pdf": {
    ...IMAGES,
    multiple: true,
    action: "Convert to PDF",
    options: [
      select("orientation", "Page", [["auto", "Match each image"], ["portrait", "A4 portrait"], ["landscape", "A4 landscape"]]),
      select("margin", "Margin", [["0", "None"], ["24", "Small"], ["48", "Large"]]),
    ],
    async run({ orientation, margin }) {
      const output = await PDFLib.PDFDocument.create();
      const space = Number(margin);

      for (const file of files) {
        // Redrawing through a canvas applies the camera rotation stored in the photo.
        const bitmap = await createImageBitmap(file);
        const canvas = createElement("canvas", { width: bitmap.width, height: bitmap.height });
        const context = canvas.getContext("2d");
        context.fillStyle = "#fff";
        context.fillRect(0, 0, canvas.width, canvas.height);
        context.drawImage(bitmap, 0, 0);
        const image = await output.embedJpg(await canvasToBytes(canvas, "image/jpeg", 0.92));

        const [width, height] = {
          auto: [image.width * 0.75 + space * 2, image.height * 0.75 + space * 2],
          portrait: [595, 842],
          landscape: [842, 595],
        }[orientation];
        const fit = Math.min((width - space * 2) / image.width, (height - space * 2) / image.height);
        const w = image.width * fit;
        const h = image.height * fit;
        output.addPage([width, height]).drawImage(image, {
          x: (width - w) / 2,
          y: (height - h) / 2,
          width: w,
          height: h,
        });
      }
      await savePdf(output, "images.pdf");
    },
  },

  "edit-pdf": { ...PDF, action: "Save PDF", setup: setupEditor, run: editPdf },

  "watermark-pdf": {
    ...PDF,
    action: "Add watermark",
    options: [
      field("text", "Watermark text", "text", "CONFIDENTIAL"),
      field("size", "Font size", "number", 60, { min: 8, max: 200 }),
      field("opacity", "Opacity (%)", "number", 25, { min: 5, max: 100 }),
      field("color", "Color", "color", "#d9232e"),
      select("position", "Position", [["diagonal", "Diagonal"], ["center", "Center"], ["top", "Top"], ["bottom", "Bottom"]]),
    ],
    async run({ text, size, opacity, color, position }) {
      if (!text.trim()) throw new Error("Type the watermark text.");
      const doc = await openWithPdfLib(files[0]);

      for (const page of doc.getPages()) {
        const { canvas, context, width, height } = overlayCanvas(page);
        const y = { top: size * 1.2, bottom: height - size * 1.2 }[position] ?? height / 2;
        context.translate(width / 2, y);
        if (position === "diagonal") context.rotate(-Math.atan(height / width));
        context.font = `bold ${size}px Arial, sans-serif`;
        context.textAlign = "center";
        context.textBaseline = "middle";
        context.fillStyle = color;
        context.globalAlpha = opacity / 100;
        context.fillText(text, 0, 0, Math.hypot(width, height) * 0.85);
        await stampCanvas(doc, page, canvas);
      }
      await savePdf(doc, `${baseName(files[0])}-watermark.pdf`);
    },
  },

  "rotate-pdf": {
    ...PDF,
    action: "Rotate PDF",
    options: [
      select("angle", "Rotation", [["90", "90° clockwise"], ["180", "180°"], ["270", "90° counter clockwise"]]),
      field("range", "Pages (empty = all)", "text", "", { placeholder: "1-3, 5" }),
    ],
    async run({ angle, range }) {
      const doc = await openWithPdfLib(files[0]);
      for (const index of new Set(parsePageRanges(range, doc.getPageCount()))) {
        const page = doc.getPage(index);
        page.setRotation(PDFLib.degrees((page.getRotation().angle + Number(angle)) % 360));
      }
      await savePdf(doc, `${baseName(files[0])}-rotated.pdf`);
    },
  },

  "page-numbers": {
    ...PDF,
    action: "Add page numbers",
    options: [
      select("position", "Position", [["center", "Bottom center"], ["right", "Bottom right"], ["left", "Bottom left"], ["top", "Top center"]]),
      field("start", "Start from", "number", 1, { min: 0 }),
    ],
    async run({ position, start }) {
      const doc = await openWithPdfLib(files[0]);
      for (const [index, page] of doc.getPages().entries()) {
        const { canvas, context, width, height } = overlayCanvas(page);
        context.font = "12px Arial, sans-serif";
        context.fillStyle = "#111";
        context.textAlign = position === "top" ? "center" : position;
        const x = { left: 30, right: width - 30 }[position] ?? width / 2;
        context.fillText(String(Number(start) + index), x, position === "top" ? 28 : height - 20);
        await stampCanvas(doc, page, canvas);
      }
      await savePdf(doc, `${baseName(files[0])}-numbered.pdf`);
    },
  },

  "ocr-pdf": {
    ...PDF,
    action: "Run OCR",
    options: [
      select("language", "Document language", [["eng", "English"], ["ara", "Arabic"], ["fra", "French"], ["deu", "German"], ["spa", "Spanish"], ["ara+eng", "Arabic + English"], ["fra+eng", "French + English"]]),
    ],
    async run({ language }) {
      await loadScript(OCR_URL);
      setStatus("Loading the language data. The first time can take a minute.");
      const pdf = await openWithPdfjs(files[0]);
      const worker = await Tesseract.createWorker(language);
      const output = await PDFLib.PDFDocument.create();
      const texts = [];

      try {
        for (let number = 1; number <= pdf.numPages; number++) {
          setStatus(`Reading page ${number} of ${pdf.numPages}...`);
          const canvas = await renderPage(await pdf.getPage(number), 2);
          const { data } = await worker.recognize(canvas, { pdfTitle: "OCR" }, { pdf: true });
          const source = await PDFLib.PDFDocument.load(new Uint8Array(data.pdf));
          const [page] = await output.copyPages(source, [0]);
          output.addPage(page);
          texts.push(data.text);
        }
      } finally {
        await worker.terminate();
      }

      const name = baseName(files[0]);
      await savePdf(output, `${name}-searchable.pdf`);
      addResult(texts.join("\n\n"), `${name}.txt`, "text/plain;charset=utf-8");
    },
  },

  "remove-background": {
    ...IMAGES,
    hint: "or drop an image here",
    action: "Remove background",
    options: [
      select("method", "Method", [["auto", "Automatic (any photo)"], ["solid", "Plain color background (fast)"]]),
      field("tolerance", "Color tolerance (plain only)", "number", 40, { min: 1, max: 200 }),
    ],
    async run({ method, tolerance }) {
      let blob;
      if (method === "solid") {
        blob = await removeSolidBackground(files[0], Number(tolerance));
      } else {
        setStatus("Processing. The first run downloads about 40 to 80 MB, please wait.");
        const library = await import(BACKGROUND_URL);
        const remove = library.removeBackground || library.default;
        blob = await remove(files[0]);
      }
      const url = addResult(blob, `${baseName(files[0])}-no-background.png`);
      $("#results").prepend(createElement("img", { src: url, alt: "Result" }));
    },
  },
};

/* ---------- Interface ---------- */

function buildOptions(options = []) {
  const form = $("#options");
  form.replaceChildren();

  for (const option of options) {
    let control;
    if (option.type === "select") {
      control = createElement("select", { name: option.name });
      option.choices.forEach(([value, label]) => control.add(new Option(label, value)));
    } else {
      const { label, ...attributes } = option;
      control = Object.assign(createElement("input"), attributes);
    }
    form.append(createElement("label", {}, option.label, control));
  }
}

function renderFileList() {
  const move = (from, to) => {
    if (to < 0 || to >= files.length) return;
    [files[from], files[to]] = [files[to], files[from]];
    clearResults();
    renderFileList();
  };

  const items = files.map((file, index) => {
    const item = createElement(
      "li",
      {},
      createElement("span", { className: "name", textContent: `${file.name} (${formatSize(file.size)})` })
    );
    if (currentTool.multiple) {
      item.append(
        iconButton("↑", "Move up", () => move(index, index - 1)),
        iconButton("↓", "Move down", () => move(index, index + 1))
      );
    }
    item.append(
      iconButton("✕", "Remove", () => {
        files.splice(index, 1);
        if (!files.length) return resetTool();
        clearResults();
        renderFileList();
      })
    );
    return item;
  });

  $("#file-list").replaceChildren(...items);
}

function matchesAccept(file, accept) {
  return accept.split(",").some((rule) =>
    rule.startsWith(".") ? file.name.toLowerCase().endsWith(rule) : file.type === rule
  );
}

async function addFiles(list) {
  const valid = [...list].filter((file) => matchesAccept(file, currentTool.accept));
  if (!valid.length) {
    setStatus("This file type is not supported by this tool.", true);
    return;
  }

  files = currentTool.multiple ? files.concat(valid) : [valid[0]];
  clearResults();
  setStatus("");
  $("#preview").replaceChildren();
  $("#workspace").hidden = false;
  $("#dropzone").hidden = !currentTool.multiple;
  renderFileList();

  if (currentTool.setup) {
    const id = session;
    $("#run-button").disabled = true;
    setStatus("Loading pages...");
    try {
      await currentTool.setup();
      if (id === session) setStatus("");
    } catch (error) {
      if (id === session) showError(error);
    }
    $("#run-button").disabled = false;
  }
}

function showError(error) {
  console.error(error);
  const encrypted = /encrypt|password/i.test(`${error.name} ${error.message}`);
  setStatus(
    encrypted ? "This PDF is password protected. Remove the password and try again." : error.message,
    true
  );
}

async function runTool() {
  const button = $("#run-button");
  const values = Object.fromEntries(new FormData($("#options")));

  button.disabled = true;
  clearResults();
  setStatus("Working...");
  try {
    const message = await currentTool.run(values);
    setStatus(message || "Done. Your file is ready.");
  } catch (error) {
    showError(error);
  }
  button.disabled = false;
}

function resetTool() {
  session++;
  files = [];
  state = {};
  clearResults();
  setStatus("");
  $("#preview").replaceChildren();
  $("#file-list").replaceChildren();
  $("#file-input").value = "";
  $("#workspace").hidden = true;
  $("#dropzone").hidden = false;
  $("#run-button").disabled = false;
}

function showView() {
  const id = location.hash.slice(1);
  currentTool = Object.hasOwn(TOOLS, id) ? TOOLS[id] : null;
  resetTool();

  const infoPage = [...document.querySelectorAll(".info-page")].find((page) => page.id === id);
  document.querySelectorAll(".info-page").forEach((page) => (page.hidden = page !== infoPage));

  $("#home-view").hidden = Boolean(currentTool || infoPage);
  $("#tool-view").hidden = !currentTool;

  if (infoPage) {
    document.title = `${infoPage.querySelector("h1").textContent} | G-PDFtools`;
    window.scrollTo(0, 0);
    return;
  }

  if (!currentTool) {
    document.title = "G-PDFtools | Free PDF Tools Online";
    return;
  }

  const card = $(`.tool-card[href="#${id}"]`);
  const title = card.querySelector("h3").textContent;
  document.title = `${title} | G-PDFtools`;
  $("#tool-title").textContent = title;
  $("#tool-description").textContent = card.querySelector("p").textContent;
  $("#dropzone-hint").textContent = currentTool.hint;
  $("#run-button").textContent = currentTool.action;
  $("#file-input").accept = currentTool.accept;
  $("#file-input").multiple = Boolean(currentTool.multiple);
  buildOptions(currentTool.options);
  window.scrollTo(0, 0);
}

function init() {
  const dropzone = $("#dropzone");

  $("#file-input").addEventListener("change", (event) => {
    if (event.target.files.length) addFiles(event.target.files);
    event.target.value = "";
  });

  ["dragenter", "dragover"].forEach((name) =>
    dropzone.addEventListener(name, (event) => {
      event.preventDefault();
      dropzone.classList.add("dragging");
    })
  );
  ["dragleave", "drop"].forEach((name) =>
    dropzone.addEventListener(name, () => dropzone.classList.remove("dragging"))
  );
  dropzone.addEventListener("drop", (event) => {
    event.preventDefault();
    addFiles(event.dataTransfer.files);
  });

  // Stop the browser from opening a file dropped outside the drop area.
  ["dragover", "drop"].forEach((name) =>
    window.addEventListener(name, (event) => event.preventDefault())
  );

  $("#run-button").addEventListener("click", runTool);
  $("#reset-button").addEventListener("click", resetTool);
  $("#options").addEventListener("submit", (event) => event.preventDefault());

  document.querySelectorAll(".filters button").forEach((button) => {
    button.addEventListener("click", () => {
      const filter = button.dataset.filter;
      document.querySelectorAll(".filters button").forEach((b) => b.classList.toggle("active", b === button));
      document.querySelectorAll(".tool-card").forEach((card) => {
        card.hidden = filter !== "all" && card.dataset.category !== filter;
      });
    });
  });

  $("#year").textContent = new Date().getFullYear();
  window.addEventListener("hashchange", showView);
  showView();
}

init();
