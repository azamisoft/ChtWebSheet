// In-place scalar edits keep formula token arrays, drawings, OLE streams,
// names and other unmodelled records. Never resize or insert a BIFF record.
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
  // Only modify a contiguous unambiguous stream. Fragmented compound files
  // require a general writer and retain the regular loss warning.
  let start = -1;
  for (let i = 0; i <= bytes.length - raw.length; i += 64) {
    if (bytes[i] !== raw[0] || !raw.every((n, j) => n === bytes[i + j])) continue;
    if (start >= 0) return;
    start = i;
  }
  if (start < 0) return;
  const d = view(bytes.subarray(start, start + raw.length)),
    sheets = [];
  for (let pos = 0; pos + 4 <= raw.length; ) {
    const id = d.getUint16(pos, true),
      len = d.getUint16(pos + 2, true);
    pos += 4;
    if (id === 0x2f) return; // FILEPASS
    if (id === 0x85) sheets.push(d.getUint32(pos, true));
    if (id === 10) break;
    pos += len;
  }
  if (sheets.length !== changes.length) return;
  for (const [i, pending] of changes.entries()) {
    for (let pos = sheets[i]; pending.size && pos + 4 <= raw.length; ) {
      const id = d.getUint16(pos, true),
        len = d.getUint16(pos + 2, true);
      pos += 4;
      if (id === 10) break;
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
  return bytes;
}
async function patchModern(bytes, changes) {
  const z = await JSZip.loadAsync(bytes);
  if (Object.keys(z.files).some((f) => /^_xmlsignatures\//i.test(f))) return;
  for (const [i, pending] of changes.entries()) {
    if (!pending.size) continue;
    const path = "xl/worksheets/sheet" + (i + 1) + ".bin";
    const data = await z.file(path).async("uint8array"),
      d = view(data);
    let row = -1,
      col = -1,
      pos = 0;
    function variable(limit) {
      let n = 0;
      for (let shift = 0; shift < limit; shift += 7) {
        const b = d.getUint8(pos++);
        n |= (b & 127) << shift;
        if (!(b & 128)) return n;
      }
      throw Error("Invalid record");
    }
    while (pos < data.length && pending.size) {
      const id = variable(14),
        size = variable(28);
      if (id === 0) {
        row = d.getUint32(pos, true);
        col = -1;
      } else if (id >= 1 && id <= 18) {
        const short = id >= 12,
          skip = short ? 4 : 8;
        col = short ? col + 1 : d.getUint32(pos, true);
        setCell(d, pending, row, col, short ? id - 11 : id, pos + skip, size - skip);
      }
      pos += size;
    }
    if (pending.size) return;
    z.file(path, data);
  }
  return z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

export async function patchBinary(lib, file, format, model, changes) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const pending = changes.map((m) => new Map(m));
  const result = format === "xls" ? patchLegacy(lib, bytes, pending) : await patchModern(bytes, pending);
  if (!result) return;
  // Sheet part numbers need not follow visible sheet order. Verify every edit
  // against the decoded workbook before accepting any patched package.
  const check = lib.read(result, { type: "array", cellFormula: true });
  for (const [i, map] of changes.entries()) {
    const name = model.sheets[i].name;
    if (name !== check.SheetNames[i]) return;
    for (const [addr, { after }] of map) {
      const [r, c] = addr.split(":").map(Number);
      const cell = check.Sheets[name][lib.utils.encode_cell({ r: r - 1, c: c - 1 })];
      if (!cell || cell.f || cell.v !== after) return;
    }
  }
  return result;
}
