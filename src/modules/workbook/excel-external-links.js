import { decodeCellText, encodeCellText } from "./excel-cell-text.js";
import { calendarLiteral } from "../formula/calendar.js";
import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";
import {
  xml,
  child,
  children,
  add,
  serialize,
  relativePart,
  relId,
  relationships,
  relsPath,
  relation,
  contentType,
  xmlBoolean,
  xmlNumber,
  stringValue,
} from "./excel-xml.js";
const workbook = "xl/workbook.xml";
const validPath = (path) => /^xl\/externalLinks\/[\w.-]+\.xml$/.test(path);
const linkType = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
const ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const same = (a, b) => String(a).toLowerCase() === String(b).toLowerCase();
const sheetName = (node) => node.getAttribute("val");
function filename(target) {
  return decodeURIComponent(target.split(/[\\/]/).at(-1));
}
export function externalBook(model, id) {
  const links = model?.excelExternalBooks || [];
  if (/^\d+$/.test(id)) return links[Number(id) - 1];
  const found = links.filter((b) => same(b.name, id));
  return found.length === 1 ? found[0] : null;
}
function sheetIndex(data, names) {
  const id = data.getAttribute("sheetId")?.trim();
  return /^\d+$/.test(id) && names[+id] ? +id : -1;
}

// The workbook model is JSON-persisted. Reserve null for unavailable
// data and map a known blank to the engine's EmptyValue only on read.
const blank = Object.freeze({ blank: true });
function cacheValue(c) {
  const type = c.getAttribute("t") || "n";
  const values = children(c, "v");
  if (values.length > 1) return;
  const raw = values[0]?.textContent;
  if (raw == null) return type === "n" && !child(c, "f") ? blank : undefined;
  if (type === "str") return decodeCellText(raw);
  const value = raw.trim();
  if (type === "e" && value) return { error: value };
  if (type === "b") return xmlBoolean(value);
  if (type === "n") return xmlNumber(value);
}

function decode(root) {
  const names = children(child(root, "sheetNames"), "sheetName").map(sheetName);
  const cache = names.map(() => null);
  const seen = new Set();
  for (const data of children(child(root, "sheetDataSet"), "sheetData")) {
    const index = sheetIndex(data, names);
    if (index < 0) continue;
    const duplicate = seen.has(index);
    seen.add(index);
    const status = data.getAttribute("refreshError")?.trim() ?? "0";
    if (duplicate || !/^(?:0|false)$/.test(status)) {
      cache[index] = null;
      continue;
    }
    const cells = {};
    cache[index] = cells;
    for (const row of children(data, "row"))
      for (const c of children(row, "cell")) {
        const key = c.getAttribute("r")?.toUpperCase();
        if (!point(key)) continue;
        // A duplicate address cannot safely select either cached value.
        cells[key] = Object.hasOwn(cells, key) ? null : cacheValue(c) ?? null;
      }
  }
  return { names, cache };
}
// Only read embedded cache records. Target URIs are opaque and never fetched.
async function externalParts(zip, bookXml) {
  const refs = children(child(xml(bookXml), "externalReferences"), "externalReference");
  if (!refs.length) return;
  const rels = children(await relationships(zip, workbook));
  const books = [], paths = new Set();
  for (const ref of refs) {
    const id = relId(ref);
    const links = rels.filter(r => id && r.getAttribute("Id") === id);
    if (links.length !== 1 || !links[0].getAttribute("Type")?.endsWith("/externalLink") ||
        ![null, "Internal"].includes(links[0].getAttribute("TargetMode"))) return;
    const path = relativePart(workbook, links[0].getAttribute("Target"));
    if (!validPath(path) || paths.has(path)) return;
    paths.add(path);
    const source = await zip.file(path).async("text");
    const relations = await zip.file(relsPath(path)).async("text");
    books.push({ path, source, relations });
  }
  return books;
}

export async function readExternalBooks(zip, model, bookXml) {
  const parts = await externalParts(zip, bookXml);
  if (!parts) return false;
  const books = [];
  for (const part of parts) {
    const root = child(xml(part.source), "externalBook");
    if (!root) return false;
    const id = relId(root);
    const links = children(xml(part.relations)).filter(r => id && r.getAttribute("Id") === id);
    if (links.length !== 1 || links[0].getAttribute("TargetMode") !== "External" ||
        !links[0].getAttribute("Type")?.endsWith("/externalLinkPath")) return false;
    const name = filename(links[0].getAttribute("Target"));
    books.push({ ...part, name, ...decode(root) });
  }
  model.excelExternalBooks = books;
  return true;
}

export async function writeExternalBooks(zip, model, types) {
  if (!model.excelExternalBooks?.length) return;
  const root = xml(await zip.file(workbook).async("text"));
  const rels = await relationships(zip, workbook);
  const refs = add(root, "externalReferences", {}, child(root, "sheets").nextElementSibling);
  for (const { path, source, relations } of model.excelExternalBooks) {
    if (!validPath(path)) throw Error("Invalid external link path");
    const id = relation(rels, "externalLink", path.slice(3));
    add(refs, "externalReference").setAttributeNS(ns, "r:id", id);
    zip.file(path, source);
    zip.file(relsPath(path), relations);
    contentType(types, path, linkType);
  }
  zip.file(workbook, serialize(root));
  zip.file(relsPath(workbook), serialize(rels));
}
// A formula's [n] is a position in externalReferences, independent of
// relationship IDs. Re-read the final package, including untouched link parts.
export async function verifyExternalBooks(zip, model, report) {
  const expected = model.excelExternalBooks;
  if (!expected?.length) return;
  try {
    const links = await externalParts(zip, await zip.file(workbook).async("text"));
    if (links?.length !== expected.length) return report("loss", "externalReferences");
    const types = children(xml(await zip.file("[Content_Types].xml").async("text")), "Override");
    for (const [i, book] of expected.entries()) {
      const saved = links[i], label = "externalReferences [" + (i + 1) + "] / ";
      const entries = types.filter(t => t.getAttribute("PartName") === "/" + book.path);
      if (saved.path !== book.path) report("loss", label + "link order");
      else if (saved.source !== book.source) report("loss", label + "cache");
      else if (saved.relations !== book.relations) report("loss", label + "target");
      if (entries.length !== 1 || entries[0].getAttribute("ContentType") !== linkType)
        report("loss", label + "content type");
    }
  } catch {
    report("loss", "externalReferences");
  }
}

function point(ref) {
  const match = /^([A-Z]{1,3})([1-9]\d{0,6})$/i.exec(ref);
  if (!match) return;
  const col = [...match[1].toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
  const row = +match[2];
  if (col <= 16384 && row <= 1048576) return { row: row - 1, col: col - 1 };
}

function address(row, col) {
  let label = "";
  for (; col; col = Math.floor((col - 1) / 26)) label = String.fromCharCode(65 + ((col - 1) % 26)) + label;
  return label + row;
}

// Keep external sheets out of the local graph's numeric sheet ID space.
// The cache object is shared by aliases of the same sheet until refresh.
const externalSheets = new WeakSet();
export function isExternalSheet(sheet) {
  return externalSheets.has(sheet);
}

export function externalPosition(model, qualifier, ref) {
  const [, id, name] = /^\[([^\]]+)\](.+)$/.exec(qualifier) || [];
  const book = id && externalBook(model, id);
  const index = book?.names.findIndex(n => same(n, name));
  const sheet = book?.cache[index];
  const [a, b = a, ...rest] = String(ref).split(":").map(point);
  if (!sheet || book.names.findLastIndex(n => same(n, name)) !== index || !a || !b || rest.length)
    return new CellError(ErrorType.REF);
  externalSheets.add(sheet);
  return { sheet, row: Math.min(a.row, b.row), col: Math.min(a.col, b.col),
    height: Math.abs(a.row - b.row) + 1, width: Math.abs(a.col - b.col) + 1 };
}

const errors = new Map([
  ["#NUM!", ErrorType.NUM], ["#DIV/0!", ErrorType.DIV_BY_ZERO], ["#REF!", ErrorType.REF],
  ["#N/A", ErrorType.NA], ["#NAME?", ErrorType.NAME], ["#SPILL!", ErrorType.SPILL],
]);

export function externalItem({ sheet, row, col }, i = 0, j = 0) {
  return sheet[address(row + i + 1, col + j + 1)];
}

export function externalRectangle(start, height = start.height, width = start.width, asRange = false) {
  if (start instanceof CellError) return start;
  if (!isExternalSheet(start.sheet) || height * width > 1048576) return new CellError(ErrorType.REF);
  const read = (i, j) => {
    const item = externalItem(start, i, j);
    if (item?.blank) return EmptyValue;
    if (item?.error) return new CellError(errors.get(item.error) ?? ErrorType.VALUE, item.error);
    return item ?? new CellError(ErrorType.REF);
  };
  if (!asRange && height === 1 && width === 1) return read(0, 0);
  return SimpleRangeValue.onlyValues(
    Array.from({ length: height }, (_, i) => Array.from({ length: width }, (_, j) => read(i, j))),
  );
}

// Read only the worksheets and addresses already represented in the
// external cache. Loading through display types would round date serials
// and conflate an empty formula string with a missing calculation result.
async function localSource(zip) {
  const doc = xml(await zip.file(workbook).async("text"));
  const sheets = children(child(doc, "sheets"), "sheet");
  const rels = children(await relationships(zip, workbook));
  const mac = ["true", "1"].includes(child(doc, "workbookPr")?.getAttribute("date1904")?.trim());
  async function part(type, id) {
    const matches = rels.filter(r => id === undefined
      ? r.getAttribute("Type")?.endsWith("/" + type)
      : id && r.getAttribute("Id") === id);
    const link = matches[0];
    if (matches.length !== 1 || !link.getAttribute("Type")?.endsWith("/" + type) ||
        ![null, "Internal"].includes(link.getAttribute("TargetMode"))) throw Error("Invalid " + type);
    const root = xml(await zip.file(relativePart(workbook, link.getAttribute("Target"))).async("text"));
    if (root.localName !== (type === "sharedStrings" ? "sst" : "worksheet")) throw Error("Invalid source part");
    return root;
  }
  let strings;
  function value(c) {
    const type = c.getAttribute("t");
    if (type === "inlineStr") {
      if (child(c, "v") || child(c, "f")) return;
      return stringValue(child(c, "is"));
    }
    if (type === "s") {
      const index = child(c, "v")?.textContent.trim();
      if (!/^\d+$/.test(index)) return;
      return stringValue(strings[+index]);
    }
    if (type === "d") {
      const date = child(c, "v")?.textContent.trim().replace(/Z$/, "");
      return date ? calendarLiteral(date, mac, "en-US")?.serial : undefined;
    }
    return cacheValue(c);
  }
  return async (name, wanted) => {
    const matches = sheets.filter(s => same(s.getAttribute("name"), name));
    if (matches.length !== 1) throw Error("Missing or ambiguous linked worksheet");
    const sheet = await part("worksheet", relId(matches[0]));
    const rows = child(sheet, "sheetData");
    if (!rows) throw Error("Missing worksheet data");
    const found = new Map();
    let r = 0;
    for (const row of children(rows, "row")) {
      r = row.hasAttribute("r") ? +row.getAttribute("r") : r + 1;
      let col = 0;
      for (const c of children(row, "c")) {
        const key = c.hasAttribute("r") ? c.getAttribute("r").toUpperCase() : address(r, col + 1);
        const at = point(key);
        if (!at || at.row + 1 !== r) throw Error("Invalid source coordinate");
        col = at.col + 1;
        if (!wanted.has(key)) continue;
        if (found.has(key) || children(c, "v").length > 1) throw Error("Duplicate source data " + key);
        if (c.getAttribute("t") === "s") strings ??= children(await part("sharedStrings"), "si");
        const item = value(c);
        if (item === undefined) throw Error("Unavailable source value " + key);
        found.set(key, item);
      }
    }
    return found;
  };
}

function writeCache(c, item) {
  if (item.blank) {
    c.removeAttribute("t");
    child(c, "v")?.remove();
    return;
  }
  const type = item.error ? "e" : typeof item === "string" ? "str" : typeof item === "boolean" ? "b" : "n";
  c.setAttribute("t", type);
  (child(c, "v") || add(c, "v")).textContent =
    type === "str" ? encodeCellText(item) : String(item.error ?? (type === "b" ? +item : item));
}

// Stage the replacement in memory. A missing worksheet or uncached formula
// leaves both the original package and the last good cache untouched.
export async function refreshExternalBook(book, zip, fileName, replace) {
  if (!replace && !same(fileName, book.name)) throw Error("File name does not match " + book.name);
  const root = xml(book.source),
    external = child(root, "externalBook");
  const set = child(external, "sheetDataSet");
  if (!set) throw Error("No cached addresses");
  const readSheet = await localSource(zip);
  const seen = new Set();
  let updated = false;
  for (const data of children(set, "sheetData")) {
    const index = sheetIndex(data, book.names);
    if (index < 0 || seen.has(index) || book.names.filter(name => same(name, book.names[index])).length !== 1)
      throw Error("Missing or ambiguous linked worksheet");
    seen.add(index);
    const addresses = new Map();
    for (const row of children(data, "row"))
      for (const c of children(row, "cell")) {
        const key = c.getAttribute("r")?.toUpperCase();
        if (!point(key) || addresses.has(key) || children(c, "v").length > 1) throw Error("Invalid external address");
        addresses.set(key, c);
      }
    if (!addresses.size) continue;
    const values = await readSheet(book.names[index], addresses);
    updated = true;
    for (const [key, c] of addresses) writeCache(c, values.get(key) ?? blank);
    data.removeAttribute("refreshError");
  }
  if (!updated) throw Error("No cached addresses");
  let relations = book.relations;
  if (replace) {
    const links = xml(relations);
    children(links)
      .find((n) => n.getAttribute("Id") === relId(external))
      .setAttribute("Target", encodeURIComponent(fileName));
    relations = serialize(links);
  }
  const source = serialize(root);
  return { ...book, name: fileName, source, relations, ...decode(external) };
}
