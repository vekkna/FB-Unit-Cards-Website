"use strict";

const MM = 72 / 25.4;
const A4_LANDSCAPE = [297 * MM, 210 * MM];
const CARD_W = 44 * MM;
const CARD_H = 31.5 * MM;
const GRID_GAP = 2 * MM;
const GRID_COLUMNS = Math.max(1, Math.floor((A4_LANDSCAPE[0] + GRID_GAP) / (CARD_W + GRID_GAP)));
const GRID_ROWS = Math.max(1, Math.floor((A4_LANDSCAPE[1] + GRID_GAP) / (CARD_H + GRID_GAP)));
const CARDS_PER_PAGE = GRID_COLUMNS * GRID_ROWS;

const ALIASES = {
  name: new Set(["unitname", "unit", "name"]),
  company: new Set(["company", "type", "profile", "unitprofile"]),
  resolve: new Set(["resolve", "res"]),
  move: new Set(["move", "mov", "movement"]),
  melee: new Set(["melee", "mel"]),
  short: new Set(["short", "shortshoot", "shootshort"]),
  long: new Set(["long", "longshoot", "shootlong"]),
  defence: new Set(["defence", "defense", "def"]),
  command: new Set(["command", "com", "cmd"]),
  racial: new Set(["racial", "race"]),
  trait1: new Set(["trait1", "skill1"]),
  trait2: new Set(["trait2", "skill2"]),
  trait3: new Set(["trait3", "skill3"]),
  relic: new Set(["relic", "item"]),
  cost: new Set(["cost", "unitcost"]),
  points: new Set(["points", "pts", "basepoints"]),
  bases: new Set(["#bases", "bases", "nrbases", "numberofbases"]),
  total: new Set(["total", "totalpoints", "totalcost"]),
};

const state = {
  file: null,
  workbook: null,
  units: [],
  sheetName: "",
  busy: false,
};

const ui = {
  input: document.querySelector("#workbook-input"),
  chooseButton: document.querySelector("#choose-button"),
  dropZone: document.querySelector("#drop-zone"),
  workbookPanel: document.querySelector("#workbook-panel"),
  fileName: document.querySelector("#file-name"),
  fileSize: document.querySelector("#file-size"),
  resetButton: document.querySelector("#reset-button"),
  statusPanel: document.querySelector("#status-panel"),
  statusTitle: document.querySelector("#status-title"),
  statusDetail: document.querySelector("#status-detail"),
  createButton: document.querySelector("#create-button"),
};

function clean(value) {
  if (value === null || value === undefined) return "";
  if (typeof value === "number" && Number.isInteger(value)) return String(value);
  return String(value).trim();
}

function norm(value) {
  return clean(value).toLowerCase().replace(/[^a-z0-9#]+/g, "");
}

function presentText(value) {
  const text = clean(value);
  return Boolean(text) && text !== "0" && text !== "-";
}

function numeric(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  const text = clean(value).replaceAll(",", "");
  const match = text.match(/^\+?(-?\d+(?:\.\d+)?)$/);
  return match ? Number(match[1]) : null;
}

function neatNumber(value) {
  if (value === null || value === undefined) return null;
  return Number.isInteger(value) ? value : Math.round(value * 100) / 100;
}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 ** 2) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 ** 2).toFixed(1)} MB`;
}

function xmlElements(parent, localName) {
  return Array.from(parent.getElementsByTagName("*")).filter((node) => node.localName === localName);
}

function directChild(parent, localName) {
  return Array.from(parent.children).find((node) => node.localName === localName) || null;
}

function parseXml(text, filename) {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  const error = doc.querySelector("parsererror");
  if (error) throw new Error(`Could not read ${filename}: invalid workbook XML.`);
  return doc;
}

function decodeExcelText(text) {
  return text.replace(/_x([0-9a-fA-F]{4})_/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function columnIndex(reference) {
  const letters = reference.match(/^[A-Za-z]+/)?.[0] || "";
  let result = 0;
  for (const letter of letters.toUpperCase()) result = result * 26 + letter.charCodeAt(0) - 64;
  return result;
}

function resolveZipPath(baseFile, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = baseFile.split("/");
  parts.pop();
  for (const part of target.replaceAll("\\", "/").split("/")) {
    if (!part || part === ".") continue;
    if (part === "..") parts.pop();
    else parts.push(part);
  }
  return parts.join("/");
}

class ZipArchive {
  constructor(buffer) {
    this.buffer = buffer;
    this.view = new DataView(buffer);
    this.entries = new Map();
    this.#readDirectory();
  }

  #readDirectory() {
    const view = this.view;
    const minimum = Math.max(0, view.byteLength - 65_557);
    let eocd = -1;
    for (let offset = view.byteLength - 22; offset >= minimum; offset -= 1) {
      if (view.getUint32(offset, true) === 0x06054b50) {
        eocd = offset;
        break;
      }
    }
    if (eocd < 0) throw new Error("This file is not a valid Excel Open XML workbook.");

    const entryCount = view.getUint16(eocd + 10, true);
    let offset = view.getUint32(eocd + 16, true);
    const decoder = new TextDecoder("utf-8");

    for (let index = 0; index < entryCount; index += 1) {
      if (view.getUint32(offset, true) !== 0x02014b50) throw new Error("The workbook ZIP directory is damaged.");
      const flags = view.getUint16(offset + 8, true);
      const method = view.getUint16(offset + 10, true);
      const compressedSize = view.getUint32(offset + 20, true);
      const uncompressedSize = view.getUint32(offset + 24, true);
      const nameLength = view.getUint16(offset + 28, true);
      const extraLength = view.getUint16(offset + 30, true);
      const commentLength = view.getUint16(offset + 32, true);
      const localOffset = view.getUint32(offset + 42, true);
      const nameBytes = new Uint8Array(this.buffer, offset + 46, nameLength);
      const name = decoder.decode(nameBytes);
      this.entries.set(name, { flags, method, compressedSize, uncompressedSize, localOffset });
      offset += 46 + nameLength + extraLength + commentLength;
    }
  }

  has(path) {
    return this.entries.has(path);
  }

  async bytes(path) {
    const entry = this.entries.get(path);
    if (!entry) throw new Error(`The workbook is missing ${path}.`);
    if (entry.flags & 1) throw new Error("Password-protected workbooks are not supported.");
    if (entry.uncompressedSize > 128 * 1024 * 1024) throw new Error("A workbook component is too large to process safely.");

    const offset = entry.localOffset;
    if (this.view.getUint32(offset, true) !== 0x04034b50) throw new Error("The workbook contains a damaged ZIP entry.");
    const nameLength = this.view.getUint16(offset + 26, true);
    const extraLength = this.view.getUint16(offset + 28, true);
    const start = offset + 30 + nameLength + extraLength;
    const source = new Blob([new Uint8Array(this.buffer, start, entry.compressedSize)]);

    if (entry.method === 0) return new Uint8Array(await source.arrayBuffer());
    if (entry.method !== 8) throw new Error(`Unsupported workbook compression method: ${entry.method}.`);
    if (!("DecompressionStream" in window)) {
      throw new Error("This browser cannot decompress Excel files. Use a current version of Chrome, Edge, Firefox, or Safari.");
    }

    try {
      const stream = source.stream().pipeThrough(new DecompressionStream("deflate-raw"));
      return new Uint8Array(await new Response(stream).arrayBuffer());
    } catch {
      throw new Error("The browser could not decompress this Excel workbook. Try opening and re-saving it in Excel.");
    }
  }

  async text(path) {
    return new TextDecoder("utf-8").decode(await this.bytes(path));
  }
}

async function parseWorkbook(buffer, onProgress = () => {}) {
  onProgress("Opening workbook…");
  const archive = new ZipArchive(buffer);
  const workbookPath = "xl/workbook.xml";
  const relationsPath = "xl/_rels/workbook.xml.rels";
  if (!archive.has(workbookPath) || !archive.has(relationsPath)) {
    throw new Error("This file does not contain a readable Excel workbook.");
  }

  const workbookDoc = parseXml(await archive.text(workbookPath), workbookPath);
  const relationsDoc = parseXml(await archive.text(relationsPath), relationsPath);
  const relationTargets = new Map();
  for (const relation of xmlElements(relationsDoc, "Relationship")) {
    relationTargets.set(relation.getAttribute("Id"), relation.getAttribute("Target"));
  }

  const builderNode = xmlElements(workbookDoc, "sheet").find(
    (sheet) => (sheet.getAttribute("name") || "").toLowerCase() === "builder"
  );
  if (!builderNode) throw new Error("This workbook does not contain a sheet named “Builder”.");

  const relationAttribute = Array.from(builderNode.attributes).find((attribute) => attribute.localName === "id");
  const target = relationTargets.get(relationAttribute?.value);
  if (!target) throw new Error("The Builder sheet could not be located in this workbook.");
  const builderPath = resolveZipPath(workbookPath, target);
  if (!archive.has(builderPath)) throw new Error("The Builder sheet is missing from this workbook.");

  let sharedStrings = [];
  if (archive.has("xl/sharedStrings.xml")) {
    onProgress("Reading workbook text…");
    const sharedDoc = parseXml(await archive.text("xl/sharedStrings.xml"), "xl/sharedStrings.xml");
    sharedStrings = xmlElements(sharedDoc, "si").map((item) =>
      decodeExcelText(xmlElements(item, "t").map((node) => node.textContent || "").join(""))
    );
  }

  onProgress("Reading the Builder sheet…");
  const builderDocument = parseXml(await archive.text(builderPath), builderPath);
  return { sheets: [parseSheet(builderDocument, builderNode.getAttribute("name") || "Builder", sharedStrings)] };
}

function parseSheet(document, name, sharedStrings) {
  const rows = new Map();
  let maxRow = 0;
  let maxColumn = 0;

  for (const cell of xmlElements(document, "c")) {
    const reference = cell.getAttribute("r") || "";
    const rowMatch = reference.match(/\d+$/);
    const rowNumber = rowMatch ? Number(rowMatch[0]) : 0;
    const columnNumber = columnIndex(reference);
    if (!rowNumber || !columnNumber) continue;

    const type = cell.getAttribute("t") || "n";
    const valueNode = directChild(cell, "v");
    let value = "";
    if (type === "inlineStr") {
      value = decodeExcelText(xmlElements(cell, "t").map((node) => node.textContent || "").join(""));
    } else if (type === "s") {
      value = sharedStrings[Number(valueNode?.textContent || -1)] ?? "";
    } else if (type === "str") {
      value = decodeExcelText(valueNode?.textContent || "");
    } else if (type === "b") {
      value = valueNode?.textContent === "1";
    } else if (type === "e") {
      value = "";
    } else if (valueNode?.textContent !== null && valueNode?.textContent !== undefined) {
      const raw = valueNode.textContent;
      value = raw !== "" && Number.isFinite(Number(raw)) ? Number(raw) : raw;
    }

    if (!rows.has(rowNumber)) rows.set(rowNumber, new Map());
    rows.get(rowNumber).set(columnNumber, value);
    maxRow = Math.max(maxRow, rowNumber);
    maxColumn = Math.max(maxColumn, columnNumber);
  }
  return { name, rows, maxRow, maxColumn };
}

function cellValue(sheet, row, column) {
  return sheet.rows.get(row)?.get(column) ?? null;
}

function identifyHeaders(sheet) {
  let best = null;
  for (let row = 1; row <= Math.min(sheet.maxRow, 80); row += 1) {
    const found = {};
    for (let column = 1; column <= Math.min(sheet.maxColumn, 80); column += 1) {
      const token = norm(cellValue(sheet, row, column));
      if (!token) continue;
      for (const [key, aliases] of Object.entries(ALIASES)) {
        if (aliases.has(token) && found[key] === undefined) found[key] = column;
      }
    }
    const required = ["resolve", "move", "melee", "defence"].filter((key) => found[key] !== undefined).length;
    const score = required * 3 + Object.keys(found).length;
    if (required >= 3 && (!best || score > best.score)) {
      if (found.name === undefined && found.resolve >= 3) found.name = found.resolve - 2;
      if (found.company === undefined && found.resolve >= 2) found.company = found.resolve - 1;
      best = { row, headers: found, score };
    }
  }
  return best;
}

function extractUnitsFromSheet(sheet) {
  const identified = identifyHeaders(sheet);
  if (!identified) return [];
  const { row: headerRow, headers } = identified;
  const at = (row, key) => headers[key] === undefined ? null : cellValue(sheet, row, headers[key]);
  const units = [];

  for (let row = headerRow + 1; row <= sheet.maxRow; row += 1) {
    const name = clean(at(row, "name"));
    const company = clean(at(row, "company"));
    const stats = {};
    for (const key of ["resolve", "move", "melee", "short", "long", "defence", "command"]) stats[key] = at(row, key);
    const filledStats = Object.values(stats).filter((value) => value !== null && clean(value) !== "").length;
    if (!name || !company || filledStats < 4) continue;

    const abilities = [];
    for (const [key, label] of [["racial", "Racial"], ["trait1", "Trait"], ["trait2", "Trait"], ["trait3", "Trait"], ["relic", "Relic"]]) {
      const abilityName = at(row, key);
      if (presentText(abilityName)) abilities.push({ kind: label, name: clean(abilityName) });
    }

    let points = numeric(at(row, "cost"));
    if (points === null || points <= 0) {
      points = numeric(at(row, "points"));
      if (points !== null) {
        for (const key of ["racial", "trait1", "trait2", "trait3", "relic"]) {
          const column = headers[key];
          if (column !== undefined) {
            const modifier = numeric(cellValue(sheet, row, column + 1));
            if (modifier !== null) points += modifier;
          }
        }
        for (let column = 1; column <= sheet.maxColumn; column += 1) {
          if (["extrapts", "extrapoints"].includes(norm(cellValue(sheet, headerRow, column)))) {
            const extra = numeric(cellValue(sheet, row, column));
            if (extra !== null) points += extra;
          }
        }
      }
    }

    const bases = numeric(at(row, "bases"));
    units.push({
      name,
      company,
      resolve: stats.resolve,
      move: stats.move,
      melee: stats.melee,
      short: stats.short,
      long: stats.long,
      defence: stats.defence,
      command: stats.command,
      abilities,
      points: neatNumber(points),
      bases: bases && bases > 0 ? neatNumber(bases) : null,
      source: `${sheet.name}!${row}`,
    });
  }
  return units;
}

function readUnits(workbook) {
  const builder = workbook.sheets[0];
  if (!builder || builder.name.toLowerCase() !== "builder") {
    throw new Error("This workbook does not contain a readable Builder sheet.");
  }
  return { units: extractUnitsFromSheet(builder), sheetName: builder.name };
}

function pdfSafeText(value) {
  const cp1252 = new Map([
    [0x20ac, 0x80], [0x201a, 0x82], [0x0192, 0x83], [0x201e, 0x84], [0x2026, 0x85],
    [0x2020, 0x86], [0x2021, 0x87], [0x02c6, 0x88], [0x2030, 0x89], [0x0160, 0x8a],
    [0x2039, 0x8b], [0x0152, 0x8c], [0x017d, 0x8e], [0x2018, 0x91], [0x2019, 0x92],
    [0x201c, 0x93], [0x201d, 0x94], [0x2022, 0x95], [0x2013, 0x96], [0x2014, 0x97],
    [0x02dc, 0x98], [0x2122, 0x99], [0x0161, 0x9a], [0x203a, 0x9b], [0x0153, 0x9c],
    [0x017e, 0x9e], [0x0178, 0x9f],
  ]);
  let output = "";
  for (const character of clean(value).replace(/[\n\r]+/g, " ")) {
    const codePoint = character.codePointAt(0);
    const byte = codePoint <= 0xff ? codePoint : cp1252.get(codePoint);
    output += String.fromCharCode(byte ?? 0x3f);
  }
  return output.replaceAll("\\", "\\\\").replaceAll("(", "\\(").replaceAll(")", "\\)");
}

function latin1Bytes(value) {
  const bytes = new Uint8Array(value.length);
  for (let index = 0; index < value.length; index += 1) bytes[index] = value.charCodeAt(index) & 0xff;
  return bytes;
}

function concatBytes(...parts) {
  const length = parts.reduce((total, part) => total + part.length, 0);
  const result = new Uint8Array(length);
  let offset = 0;
  for (const part of parts) {
    result.set(part, offset);
    offset += part.length;
  }
  return result;
}

function approxTextWidth(text, size, bold = false) {
  let width = 0;
  for (const character of text) {
    let factor = 0.5;
    if (" ilI.,:;'|!".includes(character)) factor = 0.28;
    else if ("MWmw@%&".includes(character)) factor = 0.82;
    else if (/[A-Z0-9]/.test(character)) factor = 0.6;
    width += factor * size;
  }
  return width * (bold ? 1.04 : 1);
}

// Character widths from the standard Helvetica-Bold font used for F3 in the
// generated PDF. Values are expressed in thousandths of an em.
const HELVETICA_BOLD_WIDTHS = {
  " ": 278, "!": 333, "\"": 474, "#": 556, "$": 556, "%": 889, "&": 722, "'": 238,
  "(": 333, ")": 333, "*": 389, "+": 584, ",": 278, "-": 333, ".": 278, "/": 278,
  "0": 556, "1": 556, "2": 556, "3": 556, "4": 556, "5": 556, "6": 556, "7": 556,
  "8": 556, "9": 556, ":": 333, ";": 333, "<": 584, "=": 584, ">": 584, "?": 611,
  "@": 975, "A": 722, "B": 722, "C": 722, "D": 722, "E": 667, "F": 611, "G": 778,
  "H": 722, "I": 278, "J": 556, "K": 722, "L": 611, "M": 833, "N": 722, "O": 778,
  "P": 667, "Q": 778, "R": 722, "S": 667, "T": 611, "U": 722, "V": 667, "W": 944,
  "X": 667, "Y": 667, "Z": 611, "[": 333, "\\": 278, "]": 333, "^": 584, "_": 556,
  "`": 333, "a": 556, "b": 611, "c": 556, "d": 611, "e": 556, "f": 333, "g": 611,
  "h": 611, "i": 278, "j": 278, "k": 556, "l": 278, "m": 889, "n": 611, "o": 611,
  "p": 611, "q": 611, "r": 389, "s": 556, "t": 333, "u": 611, "v": 556, "w": 778,
  "x": 556, "y": 556, "z": 500, "{": 389, "|": 280, "}": 389, "~": 584,
};

function pdfTextWidth(text, size, font = "F2") {
  if (font !== "F3") return approxTextWidth(text, size, font === "F1");
  let units = 0;
  for (const character of text) units += HELVETICA_BOLD_WIDTHS[character] ?? 556;
  return units * size / 1000;
}

function fitSize(text, maximum, preferred, minimum, bold = false) {
  if (!text) return preferred;
  const estimate = approxTextWidth(text, preferred, bold);
  return Math.max(minimum, estimate <= maximum ? preferred : preferred * maximum / estimate);
}

function fitTextBlock(text, maximum, preferred, minimum, font = "F3") {
  const value = clean(text);
  const preferredWidth = pdfTextWidth(value, preferred, font);
  const singleLineSize = Math.max(minimum,
    preferredWidth <= maximum ? preferred : preferred * maximum / preferredWidth);
  if (pdfTextWidth(value, singleLineSize, font) <= maximum) {
    return { lines: [value], size: singleLineSize };
  }

  const words = value.split(/\s+/).filter(Boolean);
  if (words.length > 1) {
    let bestLines = null;
    let bestWidth = Infinity;
    for (let split = 1; split < words.length; split += 1) {
      const lines = [words.slice(0, split).join(" "), words.slice(split).join(" ")];
      const widest = Math.max(...lines.map((line) => pdfTextWidth(line, preferred, font)));
      if (widest < bestWidth) {
        bestLines = lines;
        bestWidth = widest;
      }
    }
    const size = bestWidth <= maximum ? preferred : preferred * maximum / bestWidth;
    return { lines: bestLines, size: Math.min(preferred, size) };
  }

  // A single unusually long word cannot wrap, so width takes priority over the
  // normal readability floor to guarantee it remains inside the cell.
  const estimate = pdfTextWidth(value, preferred, font);
  return { lines: [value], size: Math.min(preferred, preferred * maximum / estimate) };
}

function roundedRect(x, y, width, height, radius) {
  const k = 0.55228475;
  const r = Math.min(radius, width / 2, height / 2);
  const f = (number) => number.toFixed(2);
  return `${f(x + r)} ${f(y)} m ${f(x + width - r)} ${f(y)} l ` +
    `${f(x + width - r + k * r)} ${f(y)} ${f(x + width)} ${f(y + r - k * r)} ${f(x + width)} ${f(y + r)} c ` +
    `${f(x + width)} ${f(y + height - r)} l ` +
    `${f(x + width)} ${f(y + height - r + k * r)} ${f(x + width - r + k * r)} ${f(y + height)} ${f(x + width - r)} ${f(y + height)} c ` +
    `${f(x + r)} ${f(y + height)} l ` +
    `${f(x + r - k * r)} ${f(y + height)} ${f(x)} ${f(y + height - r + k * r)} ${f(x)} ${f(y + height - r)} c ` +
    `${f(x)} ${f(y + r)} l ${f(x)} ${f(y + r - k * r)} ${f(x + r - k * r)} ${f(y)} ${f(x + r)} ${f(y)} c h`;
}

function topRightRoundedRect(x, y, width, height, radius) {
  const k = 0.55228475;
  const r = Math.min(radius, width / 2, height / 2);
  const f = (number) => number.toFixed(2);
  return `${f(x)} ${f(y)} m ${f(x + width)} ${f(y)} l ${f(x + width)} ${f(y + height - r)} l ` +
    `${f(x + width)} ${f(y + height - r + k * r)} ${f(x + width - r + k * r)} ${f(y + height)} ` +
    `${f(x + width - r)} ${f(y + height)} c ${f(x)} ${f(y + height)} l h`;
}

class PdfCanvas {
  constructor() {
    this.commands = [];
  }

  add(command) {
    this.commands.push(command);
  }

  text(x, y, value, size, font = "F2", gray = 0, align = "left") {
    const raw = clean(value);
    const width = pdfTextWidth(raw, size, font);
    if (align === "center") x -= width / 2;
    else if (align === "right") x -= width;
    this.add(`BT /${font} ${size.toFixed(2)} Tf ${gray.toFixed(3)} g 1 0 0 1 ${x.toFixed(2)} ${y.toFixed(2)} Tm (${pdfSafeText(raw)}) Tj ET`);
  }

  line(x1, y1, x2, y2, width = 0.5, gray = 0) {
    this.add(`${gray.toFixed(3)} G ${width.toFixed(2)} w ${x1.toFixed(2)} ${y1.toFixed(2)} m ${x2.toFixed(2)} ${y2.toFixed(2)} l S`);
  }

  rect(x, y, width, height, stroke = 0, fill = null, lineWidth = 0.5, radius = 0) {
    const path = radius ? roundedRect(x, y, width, height, radius) : `${x.toFixed(2)} ${y.toFixed(2)} ${width.toFixed(2)} ${height.toFixed(2)} re`;
    let prefix = `${stroke.toFixed(3)} G ${lineWidth.toFixed(2)} w `;
    let paint = "S";
    if (fill !== null) {
      prefix += `${fill.toFixed(3)} g `;
      paint = "B";
    }
    this.add(`${prefix}${path} ${paint}`);
  }
}

function drawCard(canvas, unit, x, y) {
  canvas.rect(x, y, CARD_W, CARD_H, 0.08, 1, 0.6, 3);
  const top = y + CARD_H;
  const titleMargin = 3.5;
  const hpSize = 10 * MM;
  const bandHeight = hpSize;
  canvas.rect(x + titleMargin, top - bandHeight - titleMargin, CARD_W - 2 * titleMargin, bandHeight, 0.58, 0.925, 0.3, 1.5);

  const hpX = x + CARD_W - titleMargin - hpSize;
  const hpY = top - titleMargin - hpSize;
  canvas.add(`0.080 G 0.28 w 1.000 g ${topRightRoundedRect(hpX, hpY, hpSize, hpSize, 1.5)} B`);

  const titleX = x + 7;
  const titleMax = hpX - titleX - 3;
  const titleSize = fitSize(unit.name, titleMax, 9, 5.3, true);
  canvas.text(titleX, top - 15.2, unit.name, titleSize, "F1");

  let subtitle = unit.company;
  if (unit.points !== null) subtitle += ` · ${clean(unit.points)} PTS`;
  const subtitleSize = fitSize(subtitle, titleMax, 4.7, 3.5, true);
  canvas.text(titleX, top - 25.4, subtitle.toUpperCase(), subtitleSize, "F3", 0.28);

  const statHeight = 15.5;
  const statY = top - titleMargin - bandHeight - 1 - statHeight;
  const statX = x + 3.5;
  const statWidth = (CARD_W - 7) / 5;
  const statItems = [
    ["RES", unit.resolve], ["MOV", unit.move], ["MEL", unit.melee],
    ["SHT", `${clean(unit.short)}/${clean(unit.long)}`], ["DEF", unit.defence],
  ];
  canvas.rect(statX, statY, CARD_W - 7, statHeight, 0.6, 0.975, 0.28, 1);
  statItems.forEach(([label, value], index) => {
    const sx = statX + index * statWidth;
    if (index) canvas.line(sx, statY, sx, statY + statHeight, 0.22, 0.68);
    canvas.text(sx + statWidth / 2, statY + 10.1, label, 3.5, "F3", 0.34, "center");
    const display = clean(value) || "-";
    const valueSize = fitSize(display, statWidth - 3, 6.5, 4.3, true);
    canvas.text(sx + statWidth / 2, statY + 2.9, display, valueSize, "F1", 0, "center");
  });

  const relics = unit.abilities.filter((ability) => ability.kind === "Relic");
  const abilities = relics.length ? relics.slice(0, 1) : unit.abilities.slice(0, 4);
  const areaX = x + 3.5;
  const areaY = y + 3.5;
  const areaWidth = CARD_W - 7;
  const areaHeight = statY - 2 - areaY;
  if (!abilities.length) {
    canvas.text(x + CARD_W / 2, areaY + areaHeight / 2 - 1.6, "NO TRAITS", 4.6, "F3", 0.48, "center");
    return;
  }

  const gap = 2;
  const columns = abilities.length === 4 ? 2 : 1;
  const rows = abilities.length === 4 ? 2 : abilities.length;
  const preferredSize = abilities.length === 4 ? 5.8 : abilities.length <= 2 ? 6.8 : 5.8;
  const cellWidth = (areaWidth - gap * (columns - 1)) / columns;
  const cellHeight = (areaHeight - gap * (rows - 1)) / rows;
  abilities.forEach((ability, index) => {
    const column = index % columns;
    const rowFromTop = Math.floor(index / columns);
    const cellX = areaX + column * (cellWidth + gap);
    const cellY = areaY + (rows - 1 - rowFromTop) * (cellHeight + gap);
    canvas.rect(cellX, cellY, cellWidth, cellHeight, 0.68, 0.975, 0.25, 1.2);
    const fitted = fitTextBlock(ability.name, cellWidth - 7, preferredSize, 3.7, "F3");
    const lineHeight = fitted.size * 1.18;
    const centerY = cellY + cellHeight / 2 - fitted.size * 0.34;
    fitted.lines.forEach((line, lineIndex) => {
      const lineY = centerY + ((fitted.lines.length - 1) / 2 - lineIndex) * lineHeight;
      canvas.text(cellX + cellWidth / 2, lineY, line, fitted.size, "F3", 0, "center");
    });
  });
}

function buildPdfPages(units) {
  const [pageWidth, pageHeight] = A4_LANDSCAPE;
  const gridWidth = GRID_COLUMNS * CARD_W + (GRID_COLUMNS - 1) * GRID_GAP;
  const gridHeight = GRID_ROWS * CARD_H + (GRID_ROWS - 1) * GRID_GAP;
  const marginX = (pageWidth - gridWidth) / 2;
  const marginY = (pageHeight - gridHeight) / 2;
  const pages = [];

  for (let pageStart = 0; pageStart < units.length; pageStart += CARDS_PER_PAGE) {
    const canvas = new PdfCanvas();
    units.slice(pageStart, pageStart + CARDS_PER_PAGE).forEach((unit, slot) => {
      const column = slot % GRID_COLUMNS;
      const rowFromTop = Math.floor(slot / GRID_COLUMNS);
      const x = marginX + column * (CARD_W + GRID_GAP);
      const y = pageHeight - marginY - CARD_H - rowFromTop * (CARD_H + GRID_GAP);
      drawCard(canvas, unit, x, y);
    });
    pages.push(latin1Bytes(`${canvas.commands.join("\n")}\n`));
  }
  return pages;
}

function createPdf(units) {
  const pages = buildPdfPages(units);
  if (!pages.length) throw new Error("Cannot create a PDF without any cards.");

  const objects = new Map();
  objects.set(1, latin1Bytes("<< /Type /Catalog /Pages 2 0 R >>"));
  objects.set(3, latin1Bytes("<< /Type /Font /Subtype /Type1 /BaseFont /Times-Bold /Encoding /WinAnsiEncoding >>"));
  objects.set(4, latin1Bytes("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"));
  objects.set(5, latin1Bytes("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"));
  objects.set(6, latin1Bytes("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Oblique /Encoding /WinAnsiEncoding >>"));

  const pageReferences = [];
  let nextObject = 7;
  for (const content of pages) {
    const pageObject = nextObject;
    const contentObject = nextObject + 1;
    nextObject += 2;
    pageReferences.push(`${pageObject} 0 R`);
    objects.set(pageObject, latin1Bytes(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${A4_LANDSCAPE[0].toFixed(3)} ${A4_LANDSCAPE[1].toFixed(3)}] ` +
      `/Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >> >> /Contents ${contentObject} 0 R >>`
    ));
    objects.set(contentObject, concatBytes(
      latin1Bytes(`<< /Length ${content.length} >>\nstream\n`), content, latin1Bytes("endstream")
    ));
  }
  objects.set(2, latin1Bytes(`<< /Type /Pages /Count ${pages.length} /Kids [${pageReferences.join(" ")}] >>`));

  const chunks = [latin1Bytes("%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")];
  const maxObject = Math.max(...objects.keys());
  const offsets = new Array(maxObject + 1).fill(0);
  let length = chunks[0].length;
  for (let number = 1; number <= maxObject; number += 1) {
    offsets[number] = length;
    const object = concatBytes(latin1Bytes(`${number} 0 obj\n`), objects.get(number), latin1Bytes("\nendobj\n"));
    chunks.push(object);
    length += object.length;
  }

  const xref = length;
  let trailer = `xref\n0 ${offsets.length}\n0000000000 65535 f \n`;
  for (const offset of offsets.slice(1)) trailer += `${String(offset).padStart(10, "0")} 00000 n \n`;
  trailer += `trailer\n<< /Size ${offsets.length} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  chunks.push(latin1Bytes(trailer));
  return new Blob(chunks, { type: "application/pdf" });
}

function showStatus(title, detail, isError = false) {
  ui.statusPanel.hidden = false;
  ui.statusPanel.classList.toggle("is-error", isError);
  ui.statusTitle.textContent = title;
  ui.statusDetail.textContent = detail;
}

function setBusy(busy) {
  state.busy = busy;
  ui.chooseButton.disabled = busy;
  ui.input.disabled = busy;
  ui.resetButton.disabled = busy;
  ui.createButton.disabled = busy || !state.units.length;
}

function applyRoster() {
  const result = readUnits(state.workbook);
  state.units = result.units;
  state.sheetName = result.sheetName;

  if (!state.units.length) {
    ui.createButton.disabled = true;
    const detail = "The Builder sheet has no populated rows with a unit name, profile, and at least four stats.";
    showStatus("No units found", detail, true);
    return;
  }

  const pageCount = Math.ceil(state.units.length / CARDS_PER_PAGE);
  showStatus(
    "Roster ready",
    `Builder sheet loaded · PDF will use ${pageCount} landscape A4 ${pageCount === 1 ? "page" : "pages"}.`
  );
  ui.createButton.disabled = false;
}

async function loadFile(file) {
  if (state.busy || !file) return;
  const extension = file.name.split(".").pop()?.toLowerCase();
  if (!["xlsx", "xlsm", "xltx", "xltm"].includes(extension)) {
    showStatus("Unsupported file", "Choose an .xlsx, .xlsm, .xltx, or .xltm workbook.", true);
    return;
  }
  if (file.size > 100 * 1024 * 1024) {
    showStatus("Workbook is too large", "Choose a workbook smaller than 100 MB.", true);
    return;
  }

  resetState(false);
  state.file = file;
  ui.fileName.textContent = file.name;
  ui.fileSize.textContent = formatBytes(file.size);
  ui.workbookPanel.hidden = false;
  ui.dropZone.hidden = true;
  showStatus("Reading workbook", "Opening the Excel file locally…");
  setBusy(true);

  try {
    const buffer = await file.arrayBuffer();
    state.workbook = await parseWorkbook(buffer, (message) => showStatus("Reading workbook", message));
    setBusy(false);
    applyRoster();
  } catch (error) {
    state.workbook = null;
    state.units = [];
    setBusy(false);
    ui.createButton.disabled = true;
    showStatus("Could not read workbook", error instanceof Error ? error.message : String(error), true);
  }
}

function resetState(showDropZone = true) {
  state.file = null;
  state.workbook = null;
  state.units = [];
  state.sheetName = "";
  state.busy = false;
  ui.input.value = "";
  ui.workbookPanel.hidden = true;
  ui.statusPanel.hidden = true;
  ui.createButton.disabled = true;
  if (showDropZone) ui.dropZone.hidden = false;
}

function downloadCards() {
  if (!state.units.length || state.busy) return;
  setBusy(true);
  showStatus("Forging cards", "Laying out the vector PDF…");

  window.setTimeout(() => {
    try {
      const pdf = createPdf(state.units);
      const url = URL.createObjectURL(pdf);
      const link = document.createElement("a");
      link.href = url;
      link.download = "unit_cards.pdf";
      document.body.append(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
      showStatus("Cards downloaded", "unit_cards.pdf is ready.");
    } catch (error) {
      showStatus("Could not create PDF", error instanceof Error ? error.message : String(error), true);
    } finally {
      setBusy(false);
    }
  }, 30);
}

ui.chooseButton.addEventListener("click", () => ui.input.click());
ui.input.addEventListener("change", () => loadFile(ui.input.files?.[0]));
ui.resetButton.addEventListener("click", () => resetState());
ui.createButton.addEventListener("click", downloadCards);

for (const eventName of ["dragenter", "dragover"]) {
  ui.dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    if (!state.busy) ui.dropZone.classList.add("is-dragging");
  });
}

for (const eventName of ["dragleave", "drop"]) {
  ui.dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    ui.dropZone.classList.remove("is-dragging");
  });
}

ui.dropZone.addEventListener("drop", (event) => loadFile(event.dataTransfer?.files?.[0]));
