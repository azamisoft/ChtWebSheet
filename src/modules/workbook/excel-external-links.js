import { CellError, ErrorType } from "hyperformula";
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
function decode(source) {
  const root = child(xml(source), "externalBook");
  if (!root) throw Error("External source is not a workbook");
  const names = children(child(root, "sheetNames"), "sheetName").map(sheetName);
  const cache = names.map(() => ({}));
  for (const data of children(child(root, "sheetDataSet"), "sheetData")) {
    if (data.getAttribute("refreshError") === "1") continue;
    const cells = cache[Number(data.getAttribute("sheetId"))];
    for (const row of children(data, "row"))
      for (const c of children(row, "cell")) {
        const raw = child(c, "v")?.textContent;
        if (raw == null) continue;
        const type = c.getAttribute("t") || "n";
        if (type === "n" && !Number.isFinite(+raw)) continue;
        cells[c.getAttribute("r")] =
          type === "n" ? +raw : type === "b" ? raw === "1" || raw === "true" : type === "str" ? raw : type === "e" ? { error:raw } : null;
      }
  }
  return { names, cache };
}
// Only read embedded cache records. Target URIs are opaque and never fetched.
export async function readExternalBooks(zip, model, bookXml) {
  const refs = children(child(xml(bookXml), "externalReferences"), "externalReference");
  if (!refs.length) return false;
  const rels = children(await relationships(zip, workbook));
  const books = [];
  for (const ref of refs) {
    const link = rels.find(
      (r) =>
        r.getAttribute("Id") === relId(ref) &&
        r.getAttribute("Type").endsWith("/externalLink") &&
        !r.hasAttribute("TargetMode"),
    );
    if (!link) return false;
    const path = relativePart(workbook, link.getAttribute("Target"));
    if (!validPath(path)) return false;
    const source = await zip.file(path).async("text");
    const relations = await zip.file(relsPath(path)).async("text");
    const id = relId(child(xml(source), "externalBook"));
    const src = children(xml(relations)).find(
      (l) =>
        l.getAttribute("Id") === id &&
        l.getAttribute("TargetMode") === "External" &&
        l.getAttribute("Type").endsWith("/externalLinkPath"),
    );
    if (!src) return false;
    const name = filename(src.getAttribute("Target"));
    books.push({ path, name, source, relations, ...decode(source) });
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
    contentType(types, path, "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml");
  }
  zip.file(workbook, serialize(root));
  zip.file(relsPath(workbook), serialize(rels));
}
function point(ref) {
  const [, letters, r] = ref.toUpperCase().match(/^([A-Z]+)(\d+)$/) || [];
  return [+r, [...(letters || "")].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0)];
}
function address(row, col) {
  let label = "";
  for (; col; col = Math.floor((col - 1) / 26)) label = String.fromCharCode(65 + ((col - 1) % 26)) + label;
  return label + row;
}
export function externalValue(model, qualifier, ref, api) {
  const [, id, sheet] = qualifier.match(/^\[([^\]]+)\](.+)$/) || [];
  const book = id && externalBook(model, id);
  const data = book?.cache[book.names.findIndex((n) => same(n, sheet))];
  if (!data) return api.referenceError();
  const [a, b = a] = ref.split(":").map(point);
  const h = Math.abs(a[0] - b[0]) + 1,
    w = Math.abs(a[1] - b[1]) + 1;
  if (
    !Number.isFinite(h * w) ||
    h * w > 1048576 ||
    Math.max(a[1], b[1]) > 16384 ||
    Math.max(a[0], b[0]) > 1048576
  )
    return api.referenceError();
  const matrix = Array.from({ length: h }, (_, i) =>
    Array.from(
      { length: w },
      (_, j) => {
        const item = data[address(Math.min(a[0], b[0]) + i, Math.min(a[1], b[1]) + j)];
        if (item?.error) {
          const types = {"#NUM!":ErrorType.NUM, "#DIV/0!":ErrorType.DIV_BY_ZERO, "#REF!":ErrorType.REF,
            "#N/A":ErrorType.NA, "#NAME?":ErrorType.NAME, "#SPILL!":ErrorType.SPILL};
          return new CellError(types[item.error] || ErrorType.VALUE,item.error);
        }
        return item ?? api.referenceError();
      },
    ),
  );
  return h * w === 1 ? matrix[0][0] : api.range(matrix);
}

// Stage the replacement in memory. A missing worksheet or uncached formula
// leaves both the original package and the last good cache untouched.
export function refreshExternalBook(book, workbook, fileName, replace) {
  if (!replace && !same(fileName, book.name)) throw Error("File name does not match " + book.name);
  const root = xml(book.source),
    external = child(root, "externalBook");
  const set = child(external, "sheetDataSet");
  if (!set) throw Error("No cached addresses");
  for (const data of children(set, "sheetData")) {
    const sheet = workbook.getWorksheet(book.names[+data.getAttribute("sheetId")]);
    if (!sheet) throw Error("Missing linked worksheet");
    data.removeAttribute("refreshError");
    for (const row of children(data, "row"))
      for (const c of children(row, "cell")) {
        const cell = sheet.getCell(c.getAttribute("r"));
        let val = cell.formula ? cell.result : cell.value;
        if (val instanceof Date)
          val = val.getTime() / 86400000 + (workbook.properties.date1904 ? 24107 : 25569);
        if (val?.richText) val = cell.text;
        if (val == null && !cell.formula) val = 0;
        const error = typeof val?.error === "string" ? val.error : null;
        if (!error && !["string", "boolean", "number"].includes(typeof val))
          throw Error("Unavailable source value " + cell.address);
        c.setAttribute("t", error ? "e" : typeof val === "string" ? "str" : typeof val === "boolean" ? "b" : "n");
        (child(c, "v") || add(c, "v")).textContent = String(error || (typeof val === "boolean" ? +val : val));
      }
  }
  let relations = book.relations;
  if (replace) {
    const links = xml(relations);
    children(links)
      .find((n) => n.getAttribute("Id") === relId(external))
      .setAttribute("Target", encodeURIComponent(fileName));
    relations = serialize(links);
  }
  const source = serialize(root);
  return { ...book, name: fileName, source, relations, ...decode(source) };
}
