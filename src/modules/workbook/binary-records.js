// Patch only recognized scalar records. Keep all formula tokens and opaque streams.
import { compoundWriter } from "./compound-stream.js";
import {
  binarySheets,
  encode,
  legacyString,
  legacyTable,
  putLegacyString,
  records,
  inlineString,
  patchShared,
  rewrite,
} from "./binary-text.js";
import JSZip from "jszip";
const view = (a) => new DataView(a.buffer, a.byteOffset, a.byteLength);
function setCell(d, edits, row, col, type, offset, size) {
  const address = row + 1 + ":" + (col + 1);
  if (!edits.has(address)) return;
  const { before, after } = edits.get(address);
  if (type === 2 && size === 4) {
    const rk = d.getInt32(offset, true),
      mult = rk & 1 ? 100 : 1;
    if (!(rk & 2) || (rk >> 2) / mult !== before) return;
    const factor = Number.isInteger(after) ? 1 : 100,
      n = Math.round(after * factor);
    if (n / factor !== after || n < -536870912 || n >= 536870912) return;
    d.setInt32(offset, (n << 2) | 2 | Number(factor === 100), true);
  } else if (type === 5 && size === 8 && d.getFloat64(offset, true) === before) {
    d.setFloat64(offset, after, true);
  } else if (type === 4 && size === 1 && Boolean(d.getUint8(offset)) === before) {
    d.setUint8(offset, Number(after));
  } else if (
    type === 6 &&
    size === 4 + before.length * 2 &&
    d.getUint32(offset, true) === before.length &&
    before.length === after.length
  ) {
    for (let j = 0; j < before.length; j++)
      if (before.charCodeAt(j) !== d.getUint16(offset + 4 + 2 * j, true)) return;
    for (let j = 0; j < after.length; j++) d.setUint16(offset + 4 + 2 * j, after.charCodeAt(j), true);
  } else return;
  edits.delete(address);
}
function patchLegacy(lib, bytes, changes) {
  const cfb = lib.CFB.read(bytes, { type: "buffer" });
  const stream = lib.CFB.find(cfb, "/Workbook") || lib.CFB.find(cfb, "/Book");
  if (!stream) return;
  const raw = new Uint8Array(stream.content);
  const write = compoundWriter(bytes, cfb, stream, raw);
  if (!write) return;
  const d = view(raw),
    sheets = [],
    uses = new Map();
  let strings;
  for (let pos = 0; pos + 4 <= raw.length; ) {
    const id = d.getUint16(pos, true),
      len = d.getUint16(pos + 2, true);
    pos += 4;
    if (pos + len > raw.length) return;
    if (id === 0xfc) strings = legacyTable(d, pos, len);
    if (id === 0x2f) return; // FILEPASS
    if (id === 0x85) sheets.push(d.getUint32(pos, true));
    if (id === 10) break;
    pos += len;
  }
  if (sheets.length !== changes.length) return;
  for (const [i, pending] of changes.entries()) {
    for (let pos = sheets[i]; pos + 4 <= raw.length; ) {
      const id = d.getUint16(pos, true),
        len = d.getUint16(pos + 2, true);
      pos += 4;
      if (id === 10) break;
      if (pos + len > raw.length) return;
      if (id === 0xfd || id === 0x204) {
        const key = d.getUint16(pos, true) + 1 + ":" + (d.getUint16(pos + 2, true) + 1);
        const edit = pending.get(key);
        if (id === 0xfd && len === 10) {
          const index = d.getUint32(pos + 6, true);
          if (!uses.has(index)) uses.set(index, []);
          uses.get(index).push({ offset: pos + 6, edit });
          if (edit) pending.delete(key);
        } else if (id === 0x204 && edit) {
          if (!putLegacyString(d, legacyString(d, pos + 6, pos + len), edit)) return;
          pending.delete(key);
        }
      }
      if ([0x203, 0x27e, 0xbd, 0x205].includes(id)) {
        const row = d.getUint16(pos, true),
          col = d.getUint16(pos + 2, true);
        if (id === 0xbd) {
          for (let j = 0; j + 12 <= len; j += 6) setCell(d, pending, row, col + j / 6, 2, pos + 6 + j, 4);
        } else if (id === 0x205) {
          if (len === 8 && !d.getUint8(pos + 7)) setCell(d, pending, row, col, 4, pos + 6, 1);
        } else setCell(d, pending, row, col, id === 0x203 ? 5 : 2, pos + 6, len - 6);
      }
      pos += len;
    }
    if (pending.size) return;
  }
  // A shared label may belong to multiple cells and worksheets.
  // Redirect to an existing value first, then update unshared slots.
  const byValue = new Map(strings?.map((s, i) => [s.value, i]));
  const reserved = new Set(),
    replacements = [];
  for (const [index, refs] of uses) {
    for (const { offset, edit } of refs) {
      if (!edit) {
        reserved.add(index);
        continue;
      }
      if (strings?.[index]?.value !== edit.before) return;
      const target = byValue.get(edit.after);
      if (target !== undefined) {
        d.setUint32(offset, target, true);
        reserved.add(target);
      } else replacements.push({ index, edit });
    }
  }
  const applied = new Map();
  for (const { index, edit } of replacements) {
    if (reserved.has(index) || (applied.has(index) && applied.get(index) !== edit.after)) return;
    if (!putLegacyString(d, strings[index], edit)) return;
    applied.set(index, edit.after);
  }
  return write();
}

const errorIds = new Map([
  ["#NULL!",0], ["#DIV/0!",7], ["#VALUE!",15], ["#REF!",23],
  ["#NAME?",29], ["#NUM!",36], ["#N/A",42],
]);

// BrtFmlaString / Num / Bool / Error share an eight-byte cell header.
// The result may change width or type. Copy the flags and all token bytes
// verbatim, including the extra data following the parsed formula.
function formulaRecord(data, record, value) {
  const {id, pos, d, end} = record;
  const offset = pos + 8;
  const tail = offset + (id === 8 ? 4 + 2*d.getUint32(offset,true) : id === 9 ? 8 : 1);
  if (tail + 10 > end || tail + 10 + d.getUint32(tail + 2,true) > end) return;
  let kind, cache;
  if (Number.isFinite(value)) {
    kind = 9;
    cache = new Uint8Array(8);
    view(cache).setFloat64(0,value,true);
  } else if (typeof value === "boolean") {
    kind = 10;
    cache = Uint8Array.of(Number(value));
  } else if (typeof value === "string" && value.length <= 32767) {
    kind = 8;
    cache = new Uint8Array(4 + 2*value.length);
    const out = view(cache);
    out.setUint32(0,value.length,true);
    for (let i=0;i<value.length;i++) out.setUint16(4+2*i,value.charCodeAt(i),true);
  } else if (errorIds.has(value?.error)) {
    kind = 11;
    cache = Uint8Array.of(errorIds.get(value.error));
  } else return;
  const length = 8 + cache.length + end - tail;
  const header = [kind,...encode(length)];
  const result = new Uint8Array(header.length + length);
  result.set(header);
  result.set(data.subarray(pos,offset),header.length);
  result.set(cache,header.length+8);
  result.set(data.subarray(tail,end),header.length+8+cache.length);
  return result;
}

// A compact RK cell cannot represent every double. Promote it to a real
// cell if the value no longer fits and the sheet permits variable offsets.
function promotedNumber(data, record, skip, edit) {
  const { pos, d } = record;
  const rk = d.getInt32(pos + skip, true);
  const payload = new Uint8Array(8);
  const out = view(payload);
  out.setInt32(4, rk & ~3, true);
  const previous = (rk & 2 ? rk >> 2 : out.getFloat64(0, true)) / (rk & 1 ? 100 : 1);
  if (previous !== edit.before || !Number.isFinite(edit.after)) return;
  out.setFloat64(0, edit.after, true);
  const header = data.subarray(pos, pos + skip);
  return Uint8Array.of(skip === 8 ? 5 : 16, skip + 8, ...header, ...payload);
}

async function patchModern(bytes, changes, model, caches) {
  const z = await JSZip.loadAsync(bytes);
  const names = Object.keys(z.files);
  if (names.some((f) => /^_xmlsignatures\//i.test(f))) return;
  const paths = await binarySheets(z, model);
  if (!paths || paths.length !== changes.length) return;
  const indexed = names.some((f) => /binaryIndex/i.test(f));
  const uses = [],
    sheets = [];
  for (const [i, pending] of changes.entries()) {
    const path = paths[i];
    const formulas = caches?.[i] && new Map(caches[i]);
    const part = z.file(path);
    if (!part) {
      if (pending.size || formulas?.size) return;
      continue;
    }
    const data = await part.async("uint8array"),
      edits = [];
    let row = -1,
      col = -1,
      changed = false;
    for (const record of records(data)) {
      const { id, d, pos, size } = record;
      if (id === 0) {
        row = d.getUint32(pos, true);
        col = -1;
        continue;
      }
      if (id < 1 || id > 18) continue;
      const short = id >= 12,
        skip = short ? 4 : 8,
        type = short ? id - 11 : id;
      col = short ? col + 1 : d.getUint32(pos, true);
      const addr = row + 1 + ":" + (col + 1),
        edit = pending.get(addr);
      const offset = pos + skip;
      if (id >= 8 && id <= 11 && formulas) {
        if (edit || !formulas.has(addr)) return;
        const next = formulaRecord(data, record, formulas.get(addr));
        if (!next || (indexed && next.length !== record.end-record.start)) return;
        edits.push({ ...record, bytes: next });
        formulas.delete(addr);
        changed = true;
      } else if (type === 7 && size === skip + 4) {
        uses.push({ index: d.getUint32(offset, true), edit, d, offset });
        if (edit) pending.delete(addr);
      } else if (type === 6 && edit) {
        const next = inlineString(data, record, skip, edit);
        if (!next || (indexed && next.length !== record.end - record.start)) return;
        edits.push({ ...record, bytes: next });
        pending.delete(addr);
      } else if (edit) {
        setCell(d, pending, row, col, type, offset, size - skip);
        if (type === 2 && size === skip + 4 && pending.has(addr) && !indexed) {
          const next = promotedNumber(data, record, skip, edit);
          if (!next) return;
          edits.push({ ...record, bytes: next });
          pending.delete(addr);
        }
      }
      changed ||= !!edit;
    }
    if (pending.size || formulas?.size) return;
    if (changed) sheets.push({ path, data, edits });
  }
  if (uses.some((u) => u.edit) && !(await patchShared(z, uses))) return;
  for (const { path, data, edits } of sheets) z.file(path, edits.length ? rewrite(data, edits) : data);
  return z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

export async function patchBinary(lib, file, format, model, changes, caches) {
  for (const edits of changes)
    for (const { before, after } of edits.values()) {
      if (
        typeof after !== typeof before ||
        (typeof after === "number" && !Number.isFinite(after)) ||
        (typeof after === "string" && (after.length > 32767 || after.includes("\0")))
      )
        return;
    }
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pending = changes.map((m) => new Map(m));
  const result =
    format === "xls" ? patchLegacy(lib, bytes, pending) : await patchModern(bytes, pending, model, caches);
  if (!result) return;
  // Sheet part numbers need not follow visible sheet order. Verify every edit
  // against the decoded workbook before accepting any patched package.
  const check = lib.read(result, { type: "array", cellFormula: true });
  const source = caches?.some(map=>map.size) ? lib.read(bytes,{type:"array",cellFormula:true}) : null;
  for (const [i, map] of changes.entries()) {
    const name = model.sheets[i].name;
    if (name !== check.SheetNames[i]) return;
    for (const [addr,value] of caches?.[i] || []) {
      const [r,c]=addr.split(":").map(Number);
      const ref=lib.utils.encode_cell({r:r-1,c:c-1});
      const saved=check.Sheets[name]?.[ref], original=source.Sheets[name]?.[ref];
      if (original?.f == null || saved?.f !== original.f) return;
      if (value?.error ? saved.t !== "e" || saved.v !== errorIds.get(value.error) : saved.t === "e" || saved.v !== value) return;
    }
    for (const [addr, { after }] of map) {
      const [r, c] = addr.split(":").map(Number);
      const cell = check.Sheets[name][lib.utils.encode_cell({ r: r - 1, c: c - 1 })];
      if (!cell || cell.f || cell.v !== after) return;
    }
  }
  return result;
}
