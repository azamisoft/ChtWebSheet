import { child, children, add, xml, serialize } from "./excel-xml.js";

// Grants belong to a live sheet and are never copied through JSON, undo or export.
const grants = new WeakMap();
function passwordDetails(node) {
  const details = {};
  for (const key of [
    "password",
    "algorithmName",
    "hashValue",
    "saltValue",
    "spinCount",
    "securityDescriptor",
  ]) {
    if (node.hasAttribute(key)) details[key] = node.getAttribute(key);
  }
  if (node.children.length) details.restricted = true;
  return details;
}
function parseCorner(addr) {
  const parts = /^\$?([A-Z]+)\$?(\d+)$/i.exec(addr);
  if (!parts) return null;
  let col = 0;
  for (const c of parts[1].toUpperCase()) col = col * 26 + c.charCodeAt(0) - 64;
  return { row: +parts[2], col };
}
export function readPermissions(sheet, root) {
  const node = child(root, "sheetProtection");
  if (node && sheet.protection?.enabled) {
    sheet.protection.excelLock = passwordDetails(node);
    sheet.protection.allowInsertHyperlinks = /^(0|false)$/i.test(node.getAttribute("insertHyperlinks"));
  }
  const ranges = children(child(root, "protectedRanges"), "protectedRange");
  if (ranges.length)
    sheet.excelEditRanges = ranges.map((n) => ({
      name: n.getAttribute("name"),
      ref: n.getAttribute("sqref") || "",
      xml: serialize(n),
      lock: passwordDetails(n),
    }));
}
export function rangePermitted(sheet, row, col) {
  return (
    sheet?.excelEditRanges?.some((rule) => {
      if (Object.keys(rule.lock).length && !grants.get(sheet)?.has(rule)) return false;
      return rule.ref.split(/\s+/).some((ref) => {
        const [start, end = start] = ref.split(":");
        const a = parseCorner(start),
          b = parseCorner(end);
        return a && b && a.row <= row && row <= b.row && a.col <= col && col <= b.col;
      });
    }) || false
  );
}
export function changeRangeGrant(sheet, range) {
  if (!range) {
    grants.delete(sheet);
    return;
  }
  if (!grants.has(sheet)) grants.set(sheet, new Set());
  grants.get(sheet).add(range);
}
export function shiftPermissionAreas(sheet, context, shift) {
  let changed = false;
  if (sheet.excelEditRanges)
    sheet.excelEditRanges = sheet.excelEditRanges.filter((range) => {
      const next = range.ref
        .split(/\s+/)
        .map((ref) => shift(ref, context))
        .filter((ref) => ref && ref !== "#REF!")
        .join(" ");
      if (next !== range.ref) {
        changed = true;
        range.ref = next;
      }
      return !!next;
    });
  return changed;
}
function legacyPassword(value) {
  let code = 0;
  for (let i = value.length; i >= 0; i--)
    code = (((code << 1) & 0x7fff) | (code >> 14)) ^ (i ? value.charCodeAt(i - 1) : value.length);
  return (code ^ 0xce4b).toString(16).padStart(4, "0").toUpperCase();
}
export async function checkLock(lock, value) {
  if (!lock || !Object.keys(lock).length) return true;
  if (lock.securityDescriptor || lock.restricted) return false;
  if (!lock.hashValue) return !!lock.password && legacyPassword(value) === lock.password.toUpperCase();
  const count = Number(lock.spinCount);
  if (!Number.isInteger(count) || count < 0 || count > 1000000 || !lock.saltValue || !crypto.subtle)
    return false;
  const algorithm = String(lock.algorithmName)
    .toUpperCase()
    .replace(/^SHA(\d)/, "SHA-$1");
  if (!["SHA-1", "SHA-256", "SHA-384", "SHA-512"].includes(algorithm)) return false;
  try {
    const salt = Uint8Array.from(atob(lock.saltValue), (c) => c.charCodeAt(0));
    const payload = new Uint8Array(salt.length + value.length * 2);
    payload.set(salt);
    const view = new DataView(payload.buffer);
    for (let i = 0; i < value.length; i++) view.setUint16(salt.length + i * 2, value.charCodeAt(i), true);
    let digest = await crypto.subtle.digest(algorithm, payload);
    const block = new Uint8Array(digest.byteLength + 4),
      counter = new DataView(block.buffer);
    for (let i = 0; i < count; i++) {
      block.set(new Uint8Array(digest));
      counter.setUint32(digest.byteLength, i, true);
      digest = await crypto.subtle.digest(algorithm, block);
    }
    return btoa(String.fromCharCode(...new Uint8Array(digest))) === lock.hashValue;
  } catch {
    return false;
  }
}
export function writePermissions(sheet, root) {
  const protection = child(root, "sheetProtection");
  if (protection && sheet.protection?.enabled) {
    for (const key of ["password", "hashValue", "saltValue", "spinCount", "algorithmName"]) {
      const value = sheet.protection.excelLock?.[key];
      if (value != null) protection.setAttribute(key, value);
    }
    if (sheet.protection.allowInsertHyperlinks) protection.setAttribute("insertHyperlinks", "0");
  }
  if (!sheet.excelEditRanges?.length) return;
  const next = children(root).find((n) =>
    /^(scenarios|autoFilter|sortState|dataConsolidate|customSheetViews|mergeCells|phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|drawing|legacyDrawing|tableParts|extLst)$/.test(
      n.localName,
    ),
  );
  const list = add(root, "protectedRanges", {}, next || null);
  for (const rule of sheet.excelEditRanges) {
    const node = xml(rule.xml);
    if (node.localName !== "protectedRange") throw Error("Invalid editable range");
    node.setAttribute("sqref", rule.ref);
    list.appendChild(node);
  }
}
