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
// Normalize the entire union before checking access. A malformed part must not
// accidentally grant edit access to a valid-looking prefix of the reference.
const compiled = new WeakMap();
function areas(rule) {
  const cached = compiled.get(rule);
  if (cached?.ref === rule.ref) return cached.areas;
  const list = [];
  for (const token of rule.ref.trim().split(/\s+/)) {
    let parts = token.split(":");
    if (parts.length > 2) return [];
    if (parts.length === 2 && parts.every((p) => /^\$?[a-z]+$/i.test(p)))
      parts = [parts[0] + "1", parts[1] + "1048576"];
    if (parts.length === 2 && parts.every((p) => /^\$?\d+$/.test(p)))
      parts = ["A" + parts[0], "XFD" + parts[1]];
    const [a, b = a] = parts.map(parseCorner);
    if ([a, b].some((p) => !p || p.row < 1 || p.row > 1048576 || p.col < 1 || p.col > 16384)) return [];
    list.push([
      Math.min(a.row, b.row),
      Math.max(a.row, b.row),
      Math.min(a.col, b.col),
      Math.max(a.col, b.col),
    ]);
  }
  compiled.set(rule, { ref: rule.ref, areas: list });
  return list;
}
export function rangePermitted(sheet, row, col) {
  if (!Number.isInteger(row) || !Number.isInteger(col)) return false;
  return (
    sheet?.excelEditRanges?.some((rule) => {
      if (!rule.lock || typeof rule.ref !== "string" || rule.lock.securityDescriptor || rule.lock.restricted)
        return false;
      if (
        Object.keys(rule.lock).length &&
        grants.get(sheet)?.get(rule) !== JSON.stringify([rule.ref, rule.lock])
      )
        return false;
      return areas(rule).some(([t, b, l, r]) => row >= t && row <= b && col >= l && col <= r);
    }) || false
  );
}
export function changeRangeGrant(sheet, range) {
  if (!range) {
    grants.delete(sheet);
    return;
  }
  if (!grants.has(sheet)) grants.set(sheet, new Map());
  grants.get(sheet).set(range, JSON.stringify([range.ref, range.lock]));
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
        grants.get(sheet)?.delete(range);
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
