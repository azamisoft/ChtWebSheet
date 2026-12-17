// Retain a native binary source without duplicating the payload in undo/HTML.
// A same-format save can return the exact bytes only for an unedited open.
const sources = new WeakMap();
export function rememberBinary(model, file, revision) {
  const format = /\.(xlsb?)$/i.exec(file.name)?.[1].toLowerCase();
  if (format) sources.set(model, { file, format, revision });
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
