// Retain a native binary source without duplicating the payload in undo/HTML.
// A same-format save can return the exact bytes only for an unedited open.
import { patchBinary } from "./binary-records.js";
const sources = new WeakMap();
function snapshot(model) {
  const values = [];
  // Ignore only transient selections, recalculation buffers and the extra
  // empty viewport rows created when the active cell scrolls into view.
  const { sourceName, saveType, activeSheetIndex, mainWindowView, sheets, ...document } = model;
  const structure = sheets.map((sheet) => {
    const {
      selectedCell,
      selectionRange,
      selectionRanges,
      topLeftCell,
      tabSelected,
      hfData,
      cells,
      rows,
      rowCount,
      ...settings
    } = sheet;
    const raw = new Map(),
      metadata = {};
    for (const [k, cell] of Object.entries(cells)) {
      const { raw: value, ...rest } = cell;
      if (
        !cell.formula &&
        (Number.isFinite(value) || typeof value === "boolean" || typeof value === "string")
      ) {
        raw.set(k, value);
        metadata[k] = rest;
      } else metadata[k] = cell;
    }
    values.push(raw);
    let n = rows.length;
    while (
      n > sheet.baseRowCount &&
      JSON.stringify(rows[n - 1]) === JSON.stringify({ height: sheet.defaultRowHeight, hidden: false })
    )
      n--;
    return { ...settings, rows: rows.slice(0, n), cells: metadata };
  });
  const { selectedCell, selectionRange, selectionRanges, topLeftCell, ...view } = mainWindowView || {};
  return { key: JSON.stringify([document, view, structure]), values };
}
export async function editedBinary(lib, model, type) {
  const source = sources.get(model);
  if (!source || source.format !== type.value || !source.baseline) return;
  try {
    const next = snapshot(model),
      old = source.baseline;
    if (old.key !== next.key) return;
    const changes = [];
    for (const [i, values] of next.values.entries()) {
      const map = new Map();
      if (values.size !== old.values[i].size) return;
      for (const [key, after] of values) {
        const before = old.values[i].get(key);
        if (typeof before !== typeof after) return;
        if (before !== after) map.set(key, { before, after });
      }
      changes.push(map);
    }
    if (!changes.some((m) => m.size)) return;
    const bytes = await patchBinary(lib, source.file, source.format, model, changes);
    if (bytes) return new Blob([bytes], { type: type.mime });
  } catch {
    // Fall through to the conversion confirmation. Never return a partial patch.
  }
}
export function rememberBinary(model, file, revision) {
  const format = /\.(xlsb?)$/i.exec(file.name)?.[1].toLowerCase();
  if (format) {
    const entry = { file, format, revision };
    sources.set(model, entry);
    try {
      entry.baseline = snapshot(model);
    } catch {
      /* The original remains available. */
    }
  }
}
export function originalBinary(model, type, revision) {
  const source = sources.get(model);
  if (source && source.format === type.value && source.revision === revision)
    return source.file.slice(0, source.file.size, type.mime);
}
export function binaryWorkbook(library, buffer, format) {
  const book = library.read(buffer, {
    type: "array",
    cellDates: false,
    cellNF: true,
    cellStyles: true,
    cellFormula: true,
    sheetStubs: true,
  });
  const legacy = format === "xls";
  for (const name of book.SheetNames) {
    const sheet = book.Sheets[name];
    const range = library.utils.decode_range(sheet["!ref"] || "A1");
    if (legacy && (range.e.r >= 65536 || range.e.c >= 256))
      throw Error("XLS の行数または列数の上限を超えています。XLSX を選択してください。");
    // Binary writers can only keep a cached scalar for unsupported formulas.
    // Never silently replace an uncalculated cell with an empty value.
    for (const addr of Object.keys(sheet)) {
      if (addr.startsWith("!")) continue;
      const cell = sheet[addr];
      if (cell.f && cell.v == null)
        throw Error(name + "!" + addr + " に計算結果がありません。XLSX を選択してください。");
    }
  }
  return library.write(book, {
    bookType: legacy ? "biff8" : "xlsb",
    type: "array",
    cellStyles: true,
    compression: true,
  });
}
