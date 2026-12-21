import { CellError, ErrorType, SimpleRangeValue } from "hyperformula";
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

function cacheValue(c) {
  const raw = child(c, "v")?.textContent;
  if (raw == null) return;
  const type = c.getAttribute("t") || "n";
  if (type === "str") return raw;
  const value = raw.trim();
  if (type === "e" && value) return { error: value };
  if (type === "b" && /^(?:0|1|false|true)$/.test(value)) return value === "1" || value === "true";
  if (type === "n" && /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/.test(value) && Number.isFinite(+value))
    return +value;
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

export function externalRectangle(start, height = start.height, width = start.width, asRange = false) {
  if (start instanceof CellError) return start;
  if (!isExternalSheet(start.sheet) || height * width > 1048576) return new CellError(ErrorType.REF);
  const read = (i, j) => {
    const item = start.sheet[address(start.row + i + 1, start.col + j + 1)];
    if (item?.error) return new CellError(errors.get(item.error) ?? ErrorType.VALUE, item.error);
    return item ?? new CellError(ErrorType.REF);
  };
  if (!asRange && height === 1 && width === 1) return read(0, 0);
  return SimpleRangeValue.onlyValues(
    Array.from({ length: height }, (_, i) => Array.from({ length: width }, (_, j) => read(i, j))),
  );
}

// Stage the replacement in memory. A missing worksheet or uncached formula
// leaves both the original package and the last good cache untouched.
export function refreshExternalBook(book, workbook, fileName, replace) {
  if (!replace && !same(fileName, book.name)) throw Error("File name does not match " + book.name);
  const root = xml(book.source),
    external = child(root, "externalBook");
  const set = child(external, "sheetDataSet");
  if (!set) throw Error("No cached addresses");
  const seen = new Set();
  for (const data of children(set, "sheetData")) {
    const index = sheetIndex(data, book.names);
    const matches = workbook.worksheets.filter(s => same(s.name, book.names[index]));
    if (index < 0 || seen.has(index) || matches.length !== 1 ||
        book.names.filter(name => same(name, book.names[index])).length !== 1)
      throw Error("Missing or ambiguous linked worksheet");
    seen.add(index);
    const sheet = matches[0], addresses = new Set();
    data.removeAttribute("refreshError");
    for (const row of children(data, "row"))
      for (const c of children(row, "cell")) {
        const key = c.getAttribute("r")?.toUpperCase();
        if (!point(key) || addresses.has(key)) throw Error("Invalid external address");
        addresses.add(key);
        const cell = sheet.getCell(key);
        let val = cell.formula ? cell.result : cell.value;
        if (val instanceof Date)
          val = val.getTime() / 86400000 + (workbook.properties.date1904 ? 24107 : 25569);
        if (val?.richText || val?.hyperlink) val = cell.text;
        if (typeof val === "number" && !Number.isFinite(val)) throw Error("Invalid numeric value");
        if (val == null && !cell.formula) val = 0;
        const error = typeof val?.error === "string" ? val.error : null;
        if (!error && !["string", "boolean", "number"].includes(typeof val))
          throw Error("Unavailable source value " + cell.address);
        c.setAttribute("t", error ? "e" : typeof val === "string" ? "str" : typeof val === "boolean" ? "b" : "n");
        (child(c, "v") || add(c, "v")).textContent = String(error || (typeof val === "boolean" ? +val : val));
      }
  }
  if (!seen.size) throw Error("No cached worksheets");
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
