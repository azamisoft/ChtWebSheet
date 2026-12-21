import { decodeCellText } from "./excel-cell-text.js";
// Work on individual OOXML parts. Never restore whole worksheets over edited cells.
export function xml(text) {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  if (doc.doctype || doc.getElementsByTagName("parsererror").length) throw new Error("Invalid workbook XML");
  return doc.documentElement;
}

export function serialize(element) {
  return new XMLSerializer().serializeToString(element);
}

export function children(parent, name) {
  return [...(parent?.children || [])].filter((el) => !name || el.localName === name);
}

export function child(parent, name) {
  return children(parent, name)[0];
}

export function descendants(node, name) {
  return Array.from(node?.getElementsByTagNameNS("*", name) || []);
}

export function stringValue(si) {
  // Phonetic guides (<rPh>) are not part of the cell text.
  if (!si) return;
  const direct = child(si, "t");
  if (direct) return decodeCellText(direct.textContent);
  return children(si, "r")
    .map((r) => decodeCellText(child(r, "t")?.textContent ?? ""))
    .join("");
}

export function xmlBoolean(value) {
  const text = value?.trim();
  if (text === "1" || text === "true") return true;
  if (text === "0" || text === "false") return false;
}

// XML doubles do not accept JS-only literals such as 0x10, empty
// strings or Infinity, even when Number() yields the expected result.
export function xmlNumber(value) {
  const text = value?.trim();
  if (!text || !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text)) return;
  const n = Number(text);
  if (Number.isFinite(n)) return n;
}

export function add(parent, tag, attrs = {}, before = null) {
  const el = parent.ownerDocument.createElementNS(parent.namespaceURI, tag);
  for (const [key, value] of Object.entries(attrs)) el.setAttribute(key, String(value));
  parent.insertBefore(el, before);
  return el;
}

export function escapeXml(value) {
  return String(value ?? "")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

export function relativePart(path, target) {
  const stack = target.startsWith("/") ? [] : path.split("/").slice(0, -1);
  for (const item of target.split("/")) {
    if (item === "..") stack.pop();
    else if (item && item !== ".") stack.push(item);
  }
  return stack.join("/");
}

export function relsPath(path) {
  return path.replace(/([^/]+)$/, "_rels/$1.rels");
}

export async function relationships(zip, path) {
  const content = await zip.file(relsPath(path))?.async("text");
  return xml(
    content || '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
  );
}

export function relId(el) {
  return (
    el?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ||
    el?.getAttribute("r:id")
  );
}

export function relation(rels, type, target) {
  const id = uniqueRelId(rels);
  add(rels, "Relationship", {
    Id: id,
    Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + type,
    Target: target,
  });
  return id;
}

export function uniqueRelId(rels) {
  const ids = new Set(children(rels).map((el) => el.getAttribute("Id")));
  let i = 1;
  while (ids.has("rId" + i)) i++;
  return "rId" + i;
}

export function contentType(types, path, value) {
  if (!children(types, "Override").some((el) => el.getAttribute("PartName") === "/" + path)) {
    add(types, "Override", { PartName: "/" + path, ContentType: value });
  }
}

export function signature(value) {
  // Stable across JSON persistence, which can reorder keys and omit undefined values.
  const str = JSON.stringify(value, (_, item) =>
    item && typeof item === "object" && !Array.isArray(item)
      ? Object.fromEntries(
          Object.keys(item)
            .sort()
            .map((k) => [k, item[k]]),
        )
      : item,
  );
  let a = 2166136261,
    b = 5381;
  for (let i = 0; i < str.length; i++) {
    a = Math.imul(a ^ str.charCodeAt(i), 16777619);
    b = Math.imul(b, 33) ^ str.charCodeAt(i);
  }
  return [str.length, a, b].join(".");
}

// OPC part overrides take precedence over extension defaults.
export const typesOf = (types) => {
  const overrides = new Map(
    children(types, "Override").map((n) => [
      n.getAttribute("PartName").slice(1),
      n.getAttribute("ContentType"),
    ]),
  );
  const defaults = new Map(
    children(types, "Default").map((n) => [
      n.getAttribute("Extension").toLowerCase(),
      n.getAttribute("ContentType"),
    ]),
  );
  return (path) => overrides.get(path) || defaults.get(path.split(".").at(-1).toLowerCase());
};
