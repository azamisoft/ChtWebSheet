// Retain a native binary source without duplicating the payload in undo/HTML.
// A same-format save can return the exact bytes only for an unedited open.
import { patchBinary } from "./binary-records.js";
const sources = new WeakMap();
function snapshot(model) {
  const values = [];
  // Ignore only transient selections, recalculation buffers and the extra
  // empty viewport rows and columns created when the active cell scrolls into view.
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
      columns,
      colCount,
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
    let m = columns.length;
    while (
      m > sheet.baseColCount &&
      JSON.stringify(columns[m - 1]) === JSON.stringify({ width: sheet.defaultColumnWidth, hidden: false })
    ) m--;
    return { ...settings, rows: rows.slice(0, n), columns: columns.slice(0, m), cells: metadata };
  });
  const { selectedCell, selectionRange, selectionRanges, topLeftCell, ...view } = mainWindowView || {};
  return { key: JSON.stringify([document, view, structure]), values };
}
export async function editedBinary(lib, model, type, calculate) {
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
    if (!changes.some((m) => m.size)) return source.file.slice(0, source.file.size, type.mime);
    const caches = [];
    if (type.value === "xlsb") {
      for (const sheet of model.sheets) {
        const map = new Map();
        for (const [address, cell] of Object.entries(sheet.cells)) {
          if (!cell.formula) continue;
          const value = calculate?.(sheet, cell);
          if (value === undefined) return;
          map.set(address, value);
        }
        caches.push(map);
      }
    }
    const bytes = await patchBinary(lib, source.file, source.format, model, changes, caches);
    if (bytes) {
      if (caches.some(map => map.size) && !confirmFormulaUpdate()) return null;
      return new Blob([bytes], { type: type.mime });
    }
  } catch {
    // Fall through to the conversion confirmation. Never return a partial patch.
  }
}
// Preserve the existing cancel action. The native save path has already
// verified the tokens and the recalculated values in the binary package.
function confirmFormulaUpdate() {
  const lang = document.documentElement.lang;
  return window.confirm(lang === "en"
    ? "Keep the original XLSB formulas and save their recalculated results?"
    : lang === "zh-CN" ? "保留 XLSB 原始公式并保存重新计算的结果？"
      : "XLSB の元の数式を保持し、再計算した結果を保存しますか？");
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
export function binaryFormulaWarning() {
  const lang = globalThis.document?.documentElement?.lang;
  return lang === "en" ? "Cannot preserve formulas in this XLSB conversion. Save as XLSX to keep formulas."
    : lang === "zh-CN" ? "本次 XLSB 转换无法保留公式，请另存为 XLSX。"
    : "この XLSB 変換では数式を保持できません。数式を保持するには XLSX 形式で保存してください。";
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
      if (!legacy && (cell.f || cell.F)) throw Error(binaryFormulaWarning());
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

// Called only after the native patcher declined. Never expose cell contents.
export function binaryDifferences(model, type) {
 const locale=globalThis.document?.documentElement?.lang;
 const label=(ja,en,zh)=>locale==="en"?en:locale==="zh-CN"?zh:ja;
 const source=sources.get(model);
 const native=source?.format===type.value && source.baseline;
 const rows=[];
 const address=(name,key)=>{
   const [r,c]=key.split(":").map(Number);let col="";
   for(let n=c;n>0;n=Math.floor((n-1)/26))col=String.fromCharCode(65+(n-1)%26)+col;
   return name+"!"+col+r;
 };
 const formula=label("数式","formula","公式");
 if(native){
  const before=JSON.parse(native.key)[2],after=snapshot(model),current=JSON.parse(after.key)[2];
  for(let i=0;i<Math.max(before.length,current.length);i++){
   const a=before[i],b=current[i];
   if(!a||!b||a.name!==b.name){
     rows.push((a?.name||"—")+" → "+(b?.name||"—")+" · "+label("シート構成","sheet layout","工作表结构"));
     continue;
   }
   for(const k of new Set([...Object.keys(a),...Object.keys(b)]))
    if(k!=="cells"&&JSON.stringify(a[k])!==JSON.stringify(b[k]))rows.push(a.name+" · "+k);
   for(const key of new Set([...Object.keys(a.cells),...Object.keys(b.cells)])){
     const prev=a.cells[key],next=b.cells[key];
     const x=native.values[i].get(key),y=after.values[i].get(key);
     if(x===y&&JSON.stringify(prev)===JSON.stringify(next))continue;
     const kind=prev?.formula!==next?.formula?formula:!prev||!next?label("セルの追加・削除","cell added/deleted","增删单元格"):
       typeof x!==typeof y?label("型の変更","type change","类型变更"):x!==y?label("レコードの再構築","record rewrite","记录重写"):label("書式・属性","style or attributes","样式或属性");
     rows.push(address(a.name,key)+" · "+kind);
   }
  }
 }
 for(const sheet of model.sheets){
  let count=0;
  for(const [key,cell] of Object.entries(sheet.cells)){
   if(!cell.formula && !cell.dataTableFormula)continue;
   if(!count++)rows.push(address(sheet.name,key)+" · "+label("数式の保持に制限あり","formula retention limited","公式保留受限"));
  }
  if(sheet.images?.length)rows.push(sheet.name+" · "+label("図形","objects","图形")+" × "+sheet.images.length);
 }
 return [...new Set(rows)];
}

export function binarySourceFormat(model) {
  return sources.get(model)?.format;
}
