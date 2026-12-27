import { children, relationships, relativePart } from "./excel-xml.js";

// Only plain strings participate. Preserve rich and phonetic runs verbatim.
function text(d, offset, count, width) {
  let s = "";
  for (let i = 0; i < count; i++)
    s += String.fromCharCode(width === 1 ? d.getUint8(offset + i) : d.getUint16(offset + 2 * i, true));
  return s;
}
export function legacyString(d, offset, limit) {
  const length = d.getUint16(offset, true),
    flags = d.getUint8(offset + 2),
    width = 1 + (flags & 1);
  if (flags > 1 || offset + 3 + length * width > limit) return;
  return {
    value: text(d, offset + 3, length, width),
    length,
    width,
    offset: offset + 3,
    end: offset + 3 + length * width,
  };
}
export function putLegacyString(d, entry, edit) {
  if (!entry || entry.value !== edit.before || entry.length !== edit.after.length) return false;
  if (entry.width === 1 && /[^\u0000-\u00ff]/.test(edit.after)) return false;
  for (let j = 0; j < entry.length; j++) {
    if (entry.width === 1) d.setUint8(entry.offset + j, edit.after.charCodeAt(j));
    else d.setUint16(entry.offset + j * 2, edit.after.charCodeAt(j), true);
  }
  return true;
}
export function legacyTable(d, start, length) {
  const entries = [],
    end = start + length;
  if (length < 8) return;
  const count = d.getUint32(start + 4, true);
  let pos = start + 8;
  for (let i = 0; i < count; i++) {
    const entry = legacyString(d, pos, end);
    if (!entry) return;
    entries.push(entry);
    pos = entry.end;
  }
  if (pos === end) return entries;
}

// Record lengths are base-128, with up to four bytes in XLSB.
export function* records(data) {
  const d = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let pos = 0;
  function variable(bits) {
    let n = 0;
    for (let shift = 0; shift < bits; shift += 7) {
      const b = d.getUint8(pos++);
      n |= (b & 127) << shift;
      if (!(b & 128)) return n;
    }
    throw Error("Invalid binary record");
  }
  while (pos < data.length) {
    const start = pos,
      id = variable(14),
      size = variable(28),
      end = pos + size;
    if (end > data.length) throw Error("Truncated binary record");
    yield { d, id, start, pos, size, end };
    pos = end;
  }
}
export function encode(n) {
  const bytes = [];
  while (n >= 128) {
    bytes.push((n & 127) | 128);
    n >>>= 7;
  }
  bytes.push(n);
  return bytes;
}
function stringRecord(id, style, value) {
  const payload = new Uint8Array(style.length + 4 + value.length * 2);
  payload.set(style);
  const d = new DataView(payload.buffer);
  d.setUint32(style.length, value.length, true);
  for (let i = 0; i < value.length; i++) d.setUint16(style.length + 4 + i * 2, value.charCodeAt(i), true);
  const header = [...encode(id), ...encode(payload.length)];
  const bytes = new Uint8Array(header.length + payload.length);
  bytes.set(header);
  bytes.set(payload, header.length);
  return bytes;
}
export function rewrite(data, edits) {
  const result = new Uint8Array(
    data.length + edits.reduce((n, e) => n + e.bytes.length - (e.end - e.start), 0),
  );
  let off = 0,
    dst = 0;
  for (const { start, end, bytes } of edits) {
    result.set(data.subarray(off, start), dst);
    dst += start - off;
    result.set(bytes, dst);
    dst += bytes.length;
    off = end;
  }
  result.set(data.subarray(off), dst);
  return result;
}
export function inlineString(data, record, skip, edit) {
  const { d, pos, id, end } = record;
  const n = d.getUint32(pos + skip, true);
  if (pos + skip + 4 + n * 2 !== end || text(d, pos + skip + 4, n, 2) !== edit.before) return;
  return stringRecord(id, data.subarray(pos, pos + skip), edit.after);
}
export async function patchShared(z, uses) {
  const path = "xl/sharedStrings.bin",
    part = z.file(path);
  if (!part) return false;
  const data = await part.async("uint8array"),
    entries = [],
    byValue = new Map();
  let header, tail;
  for (const record of records(data)) {
    const { id, d, pos, size } = record;
    if (id === 159 && size === 8) header = record;
    if (id === 160) tail = record;
    if (id !== 19) continue;
    const length = d.getUint32(pos + 1, true);
    if (d.getUint8(pos) === 0 && size === 5 + length * 2) {
      record.value = text(d, pos + 5, length, 2);
      byValue.set(record.value, entries.length);
    }
    entries.push(record);
  }
  if (!header || !tail || header.d.getUint32(header.pos + 4, true) !== entries.length) return false;
  const needed = new Map(),
    alterations = [];
  for (const { index, edit, d, offset } of uses) {
    if (!edit) continue;
    if (entries[index]?.value !== edit.before) return false;
    const next = byValue.get(edit.after);
    if (next !== undefined) d.setUint32(offset, next, true);
    else {
      if (!needed.has(edit.after)) needed.set(edit.after, []);
      needed.get(edit.after).push({ d, offset });
    }
  }
  if (!needed.size) return true;
  // Reclaim an old slot only when all references to it are accounted for.
  const reserved = new Set(
    uses.filter((u) => !u.edit || byValue.has(u.edit.after)).map((u) => u.d.getUint32(u.offset, true)),
  );
  const free =
    header.d.getUint32(header.pos, true) === uses.length
      ? [...new Set(uses.filter((u) => u.edit).map((u) => u.index))].filter((i) => !reserved.has(i))
      : [];
  let count = entries.length;
  for (const [value, refs] of needed) {
    const index = free.pop() ?? count++;
    const item = entries[index];
    alterations.push({
      start: item?.start ?? tail.start,
      end: item?.end ?? tail.start,
      bytes: stringRecord(19, [0], value),
    });
    for (const { d, offset } of refs) d.setUint32(offset, index, true);
  }
  if (count > header.d.getUint32(header.pos, true)) return false;
  header.d.setUint32(header.pos + 4, count, true);
  z.file(
    path,
    rewrite(
      data,
      alterations.sort((a, b) => a.start - b.start),
    ),
  );
  return true;
}

// BrtBundleSh binds logical tab order to rIds. Worksheet part numbers
// are arbitrary, especially after Excel moves or deletes a sheet.
export async function binarySheets(zip, model) {
  const path = "xl/workbook.bin";
  const rels = await relationships(zip, path);
  const byId = new Map();
  for (const link of children(rels, "Relationship")) {
    if (link.getAttribute("TargetMode") === "External" || !link.getAttribute("Type")?.endsWith("/worksheet"))
      continue;
    const id = link.getAttribute("Id");
    if (byId.has(id)) return;
    byId.set(id, relativePart(path, link.getAttribute("Target")));
  }
  const paths = [],
    used = new Set();
  const bytes = await zip.file(path)?.async("uint8array");
  if (!bytes) return;
  for (const { id, d, pos, end } of records(bytes)) {
    if (id !== 0x9c) continue;
    const n = d.getUint32(pos + 8, true),
      next = pos + 12 + 2 * n;
    if (next + 4 > end) return;
    const m = d.getUint32(next, true);
    if (next + 4 + 2 * m !== end || text(d, next + 4, m, 2) !== model.sheets[paths.length]?.name) return;
    const key = text(d, pos + 12, n, 2),
      file = byId.get(key);
    if (!file || used.has(file) || !zip.file(file)) return;
    paths.push(file);
    used.add(file);
  }
  return paths.length === model.sheets.length ? paths : undefined;
}
