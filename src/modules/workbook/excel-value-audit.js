import { blockedMaster, singleCellMaster } from "../formula/excel-arrays.js";
import { decodeCellText } from "./excel-cell-text.js";
import { scalarArrayFormula } from "../formula/array-context.js";
import { tableBlankCheck, verifySheetTables, verifyRecordSort, verifyTableRules } from "./excel-table-audit.js";
import { invalidFunctionSpelling, functionSpelling } from "../formula/function-spelling.js";
import { editDifference, editIntent } from "./edit-intent.js";
import { numericText } from "../formula/numeric-text.js";
import { storedScalar } from "./cell-content.js";
import { child, children, descendants, stringValue, xml, xmlBoolean, xmlNumber } from "./excel-xml.js";

// Read only cells we care about. Source sheetData can contain millions of
// unrelated numeric cells, and workbook metadata is already parsed separately.
function visitCells(source, wanted, visit, other) {
  const tags = /<(?:[\w.-]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?c\s*>)/g;
  for (const [, attrs, body = ""] of source.matchAll(tags)) {
    const key = /\br\s*=\s*["']([A-Z]+\d+)["']/.exec(attrs)?.[1];
    if (wanted.has(key)) visit(key, attrs, body);
    else other?.(key, body);
  }
}

// ExcelJS parses booleans with parseInt and may convert a formula result
// to Date solely because of its style. Read the declared scalar before
// creating the engine. A formula cache is always in the workbook's epoch.
export function restoreWorksheetScalars(sheet, source, columnName, dateFormat, mac, toModel, warnings) {
  const wanted = new Map();
  // Do not register every shared-string reference on a large worksheet
  // just because one formula returns text. Only escaped values or a
  // possibly double-decoded XML entity need their original spelling.
  const checkText = /\bt\s*=\s*["'](?:inlineStr|str)["']/.test(source);
  for (const cell of Object.values(sheet.cells || {})) {
    const value = cell.formula ? cell.cached : cell.raw;
    if ((checkText && typeof value === "string" && /_x|[<>&"']/.test(value)) ||
        typeof value === "boolean" || (cell.formula && value == null) ||
        ((cell.formula || typeof value === "number") && dateFormat(cell.numFmt)))
      wanted.set(columnName(cell.col) + cell.row, cell);
  }
  if (!wanted.size) return;
  visitCells(source, wanted, (key, attrs, body) => {
    const cell = wanted.get(key);
    const type = /\bt\s*=\s*["']([^"']+)["']/.exec(attrs)?.[1] || "n";
    // ExcelJS already decoded shared strings. Inline text and string caches
    // must be read from the original XML to avoid a second entity decode.
    if (type === "s") return;
    if (type === "inlineStr" && body.includes("_x")) {
      const part = /<((?:[\w.-]+:)?is)\b[^>]*>[\s\S]*?<\/\1\s*>/.exec(body);
      if (!part) return;
      const si = xml(part[0]);
      if (cell.richText?.length) {
        const runs = children(si, "r")
          .map(r => decodeCellText(child(r, "t")?.textContent ?? ""))
          .filter(Boolean);
        if (cell.richText.length !== runs.length) warnings.push("loss");
        else runs.forEach((text, i) => { cell.richText[i].text = text; });
      }
      cell.raw = cell.cached = cell.display = stringValue(si);
      if (/[\r\n]/.test(cell.raw)) cell.css = { ...cell.css, whiteSpace: "pre-wrap", overflowWrap: "anywhere" };
      return;
    }
    const match = /<(?:[\w.-]+:)?v\b[^>]*?(?:\/>|>([^<]*)<)/.exec(body);
    if (!match) return;
    const text = match[1] ?? "";
    const v = /[&\r]/.test(text) ? xml("<v>" + text + "</v>").textContent : text;
    let value;
    if (type === "b") value = xmlBoolean(v);
    else if (type === "str") value = decodeCellText(v);
    else if (cell.formula && type === "e" && v.trim()) value = { error: v.trim() };
    else if (type === "n" && v.trim()) value = xmlNumber(v);
    else return;
    if (value === undefined) {
      warnings.push("loss");
      value = cell.formula ? null : { error: "#VALUE!" };
    }
    if (!cell.formula) {
      if (typeof value === "number") {
        const raw = toModel(value, cell.numFmt, mac);
        cell.excelSerial = { value, raw, format: cell.numFmt, mac };
        value = raw;
      }
      cell.raw = value?.error ?? value;
    }
    cell.cached = value;
    cell.display = "";
  });
}

// Date objects in the reader have millisecond resolution. Keep the original
// serial, including sub-millisecond digits, only while the numeric value,
// epoch and format still agree. Never revive data after an intentional edit.
export function unchangedSerial(cell, mac) {
  const saved = cell.excelSerial;
  if (
    saved &&
    saved.raw === cell.raw &&
    saved.format === cell.numFmt &&
    saved.mac === mac &&
    Number.isFinite(saved.value)
  )
    return saved.value;
}

const on = (node) => !!node && !/^(?:0|false|off)$/i.test(node.getAttribute("val") || "");
const normalized = (s) => String(s ?? "").replace(/\r\n?/g, "\n");

function runsMatch(runs, si) {
  const parts = children(si, "r");
  if (parts.length !== runs.length) return false;
  return runs.every((run, i) => {
    const font = child(parts[i], "rPr");
    const css = run.css || {};
    const position = child(font, "vertAlign")?.getAttribute("val") || "baseline";
    const script =
      css.verticalAlign === "super" ? "superscript" : css.verticalAlign === "sub" ? "subscript" : "baseline";
    const decoration = css.textDecoration || "";
    const u = child(font, "u");
    if (
      decodeCellText(child(parts[i], "t")?.textContent ?? "") !== run.text ||
      position !== script ||
      on(child(font, "strike")) !== decoration.includes("line-through") ||
      on(child(font, "b")) !== /^(700|bold)$/i.test(css.fontWeight || "") ||
      on(child(font, "i")) !== (css.fontStyle === "italic") ||
      on(u) !== decoration.includes("underline") ||
      /double/i.test(u?.getAttribute("val") || "") !== decoration.includes("double")
    )
      return false;
    const extra = run.excelFont;
    if (extra?.color && extra.renderedColor === css.color) {
      const color = child(font, "color");
      for (const k of ["theme", "indexed", "tint"]) {
        if (extra.color[k] != null && (!color?.hasAttribute(k) || +color.getAttribute(k) !== extra.color[k]))
          return false;
      }
    }
    return true;
  });
}

function valueMatches(node, expected, strings) {
  const type = node.getAttribute("t") || "n";
  const value = child(node, "v")?.textContent;
  if (typeof expected === "number") return type === "n" && xmlNumber(value) === expected;
  if (typeof expected === "boolean") return type === "b" && xmlBoolean(value) === expected;
  if (typeof expected === "string") {
    if (type === "s" || type === "inlineStr") {
      const si = type === "s" ? (/^\d+$/.test(value) && strings[+value]) : child(node, "is");
      // A missing shared-string record is not the same as a present empty string.
      return !!si && stringValue(si) === expected;
    }
    return type === "str" && value != null && decodeCellText(value) === expected;
  }
  return !!expected?.error && type === "e" && value === expected.error;
}

// A type-correct XML literal and a matching formula cache can still be
// inconsistent if the running graph parsed the literal differently.
function sameOperand(expected, actual, errorCode) {
  if (expected?.error) return expected.error === errorCode(actual);
  if (typeof expected !== "number") return actual === expected;
  // HF exposes numbers rounded to 15 significant digits. XML is checked
  // independently against the exact workbook double below.
  return typeof actual === "number" && Number.isFinite(actual) &&
    (actual === expected || Math.abs(actual - expected) <= Math.abs(expected) * 1e-14);
}

// Compare the final serialized parts, not the in-memory ExcelJS worksheet.
// Spill dimensions come from the live calculation, never a stale source ref.
export async function verifyValueSemantics(zip, model, report, api, parse = xml) {
  const { columnName, mac, expectedSerial, spillFor, errorCode } = api;
  let strings, metadata, epoch;
  const tableOwners = new Set();
  const names = (model.definedNames || []).filter(n => n.name && n.refersTo && !/^_xlnm\./i.test(n.name));
  if (names.length || (api.serializeFormula && model.definedNames)) {
    const book = parse(await zip.file("xl/workbook.xml").async("text"));
    const order = children(child(book, "sheets"), "sheet");
    if (order.length && (order.length !== model.sheets.length ||
        order.some((node,i) => node.getAttribute("name") !== model.sheets[i].name)))
      report("loss", "workbook / sheet order");
    const bindings = new Map();
    for (const node of descendants(book, "definedName")) {
      const name = node.getAttribute("name");
      if (/^_xlnm\./i.test(name)) continue;
      const key = (node.getAttribute("localSheetId") ?? "book") + ":" + name;
      if (bindings.has(key)) report("loss", key + " / duplicate defined name");
      bindings.set(key, node.textContent);
    }
    const seen = new Set();
    for (const n of names) {
      const key = (n.scope === "sheet" ? n.sheetIndex : "book") + ":" + n.name;
      if (seen.has(key) || (n.scope === "sheet" && !model.sheets[n.sheetIndex]))
        report("loss", key + " / defined name scope");
      seen.add(key);
      const source = bindings.get(key);
      bindings.delete(key);
      if (source == null && n.scope !== "sheet" && /^=?#N\/A$/.test(n.refersTo) && api.retiredNames?.has(n.name)) continue;
      const invalid = source && invalidFunctionSpelling(source);
      if (invalid) report("loss", key + " / function prefix " + invalid);
      const planned = n[editIntent] ?? n.refersTo;
      if (n.refersTo !== planned || source !== (api.serializeFormula?.(planned.trim().replace(/^=/, "")) ??
          functionSpelling(planned.trim().replace(/^=/, ""), "xlsx")))
        report("loss", key + " / defined name reference edit");
    }
    // Generated control names are workbook-level #N/A placeholders. Accept
    // them only when owned by a real cache in the output package.
    if (bindings.size) {
      for (const part of zip.file(/^xl\/(?:slicerCaches|timelineCaches)\/[^/]+\.xml$/i)) {
        const root = parse(await part.async("text"));
        if (!/^(slicer|timeline)CacheDefinition$/.test(root.localName)) continue;
        const key = "book:" + root.getAttribute("name");
        if (bindings.get(key) === "#N/A") bindings.delete(key);
      }
      for (const key of bindings.keys()) report("loss", key + " / unexpected defined name");
    }
  }
  for (const [index, sheet] of model.sheets.entries()) {
    const expected = new Map();
    const loss = (a, property) => report("loss", sheet.name + "!" + a + " / " + property);
    let hasRules = !!sheet.deferredDataValidations?.length || !!sheet.excelConditions?.length;
    let needStrings = false,
      arrays = false,
      dates = false;
    try {
      for (const cell of Object.values(sheet.cells || {})) {
        if (cell.validation) hasRules = true;
        if (cell[editIntent]) {
          const mismatch = editDifference(cell, c => unchangedSerial(c, mac) ?? expectedSerial(c) ?? c.raw);
          if (mismatch) loss(columnName(cell.col) + cell.row, mismatch);
        }
        if (api.readOperand && !cell.formula && cell.raw != null && !cell.dataTableFormula) {
          const value = storedScalar(cell);
          const scalar = typeof value === "number" ? unchangedSerial(cell, mac) ?? expectedSerial(cell) ?? value : value;
          // IFERROR can conceal a failed conversion behind a plausible
          // numeric cache. Check the live interpreter without changing the
          // original literal, including strings explicitly formatted as text.
          if (typeof value === "string" && api.convertText) {
            const scalarValue = numericText(value, mac);
            if (scalarValue != null && !sameOperand(scalarValue, api.convertText(value), errorCode))
              loss(columnName(cell.col) + cell.row, "numeric text conversion");
          }
          const actual = api.readOperand(sheet, cell);
          if (!sameOperand(api.precision?.(cell, scalar) ?? scalar, actual, errorCode)) {
            loss(columnName(cell.col) + cell.row, "calculation input");
          }
        }
        if (!cell.formula && typeof cell.raw === "number") {
          const serial = unchangedSerial(cell, mac) ?? expectedSerial(cell);
          if (serial != null) dates = true;
          if (!cell.hyperlink)
            expected.set(columnName(cell.col) + cell.row, { number: serial ?? cell.raw, date: serial != null });
        } else if (!cell.formula && cell.raw != null && (!cell.hyperlink || typeof cell.raw === "string")) {
          const value = storedScalar(cell);
          if (typeof value === "string") needStrings = true;
          expected.set(columnName(cell.col) + cell.row, { value, kind: "literal" });
        }
        if (!cell.formula && cell.richText?.length) {
          const runs = cell.richText.filter((run) => run?.text);
          if (runs.length) {
            needStrings = true;
            expected.set(columnName(cell.col) + cell.row, { runs });
          }
        }
        if (!cell.formula) continue;
        const key = columnName(cell.col) + cell.row;
        const formula = api.expectedFormula?.(cell);
        if (api.currentReads?.(sheet, cell) === false) loss(key, "stale formula dependency");
        const matrix = spillFor(sheet, cell.row, cell.col, cell.formula);
        if (!matrix) {
          const value = api.expectedCache?.(sheet, cell);
          const singleMaster = singleCellMaster(sheet, cell, value);
          if (cell.excelArray?.formula === cell.formula && !singleMaster) loss(key, "array " + cell.excelArray.ref);
          const ref = singleMaster || (api.arrayFormula?.(cell.formula, index) ?? scalarArrayFormula(cell.formula))
            ? key + ":" + key : undefined;
          if (ref) arrays = true;
          if (ref || value !== undefined || formula !== undefined)
            expected.set(key, { formula, value, ref, blocked: blockedMaster(sheet, cell), kind: "formula cache" });
          continue;
        }
        arrays = true;
        const start = columnName(cell.col) + cell.row;
        const ref = start + ":" + columnName(cell.col + matrix[0].length - 1) + (cell.row + matrix.length - 1);
        matrix.forEach((line, y) =>
          line.forEach((item, x) => {
            const code = errorCode(item);
            if (typeof item === "string") needStrings = true;
            expected.set(columnName(cell.col + x) + (cell.row + y), {
              ref: x || y ? null : ref,
              formula: x || y ? undefined : formula,
              value: code ? { error: code } : item,
            });
          }),
        );
      }
      if (!hasRules && !expected.size && !sheet.tables?.length && !sheet.sortState) continue;
      if (dates && epoch == null) {
        const book = parse(await zip.file("xl/workbook.xml").async("text"));
        epoch = /^(1|true)$/i.test(child(book, "workbookPr")?.getAttribute("date1904"));
      }
      if (arrays && metadata == null) {
        const part = await zip.file("xl/metadata.xml")?.async("text");
        metadata =
          !!part &&
          descendants(parse(part), "dynamicArrayProperties").some((node) =>
            /^(1|true)$/i.test(node.getAttribute("fDynamic")),
          );
      }
      if (needStrings && !strings) {
        const part = await zip.file("xl/sharedStrings.xml")?.async("text");
        strings = part ? children(parse(part), "si") : [];
      }
      const source = await zip.file("xl/worksheets/sheet" + (index + 1) + ".xml").async("text");
      verifyRecordSort(sheet, source, loss, columnName, parse);
      await verifySheetTables(zip, sheet, index, source, loss, columnName, parse, api.serializeFormula, tableOwners);
      if ((sheet.tables?.length || hasRules) && api.validationBlock)
        verifyTableRules(sheet, source, api.validationBlock, loss, parse);
      // Parse bounded batches of relevant rich / array cells. A per-cell
      // DOMParser call is expensive for a long spill, and full worksheet
      // parsing would duplicate large sparse workbooks.
      let batch = [];
      const flush = () => {
        if (!batch.length) return;
        const nodes = children(parse("<row>" + batch.join("") + "</row>"), "c");
        if (nodes.length !== batch.length) throw new Error("Missing cell");
        for (const node of nodes) inspect(node);
        batch = [];
      };
      visitCells(source, expected, (key, attrs, body) => {
        const entry = expected.get(key);
        if ("number" in entry) {
          expected.delete(key);
          const raw = /<v>([^<]+)<\/v>/.exec(body)?.[1];
          if (
            (entry.date && epoch !== mac) ||
            xmlNumber(raw) !== entry.number ||
            /\bt="(?!n")/.test(attrs) ||
            /<f\b/.test(body)
          )
            loss(key, entry.date ? "date/time serial" : "numeric literal");
          return;
        }
        batch.push("<c" + attrs + ">" + body + "</c>");
        if (batch.length >= 1024) flush();
      }, tableBlankCheck(sheet, columnName, loss));
      flush();
      function inspect(node) {
        const key = node.getAttribute("r");
        const entry = expected.get(key);
        expected.delete(key);
        if (entry.runs) {
          const si =
            node.getAttribute("t") === "s" ? strings[+child(node, "v")?.textContent] : child(node, "is");
          if (child(node, "f") || !runsMatch(entry.runs, si)) loss(key, "rich text");
          return;
        }
        const f = child(node, "f");
        const invalid = f && invalidFunctionSpelling(f.textContent);
        if (invalid) loss(key, "function prefix " + invalid);
        if (entry.formula !== undefined && (!f || normalized(f.textContent) !== normalized(entry.formula)))
          loss(key, "formula source");
        if (
          entry.ref &&
          (!metadata ||
            node.getAttribute("cm") !== "1" ||
            f?.getAttribute("t") !== "array" ||
            f.getAttribute("ref") !== entry.ref ||
            !f.textContent)
        )
          loss(key, "array " + entry.ref);
        if (entry.kind) {
          if (entry.blocked && (child(node, "v") || child(node, "is"))) loss(key, "blocked array cache");
          if (entry.value === undefined) return;
          if (
            (entry.kind === "formula cache" ? !f?.textContent : !!f) ||
            !valueMatches(node, entry.value, strings)
          )
            loss(key, entry.kind);
          return;
        }
        if ((!entry.ref && f) || !valueMatches(node, entry.value, strings)) loss(key, "array value");
      }
      for (const [key, item] of expected)
        loss(
          key,
          item.kind ??
            (item.runs
              ? "rich text"
              : item.date
                ? "date/time serial"
                : "number" in item
                  ? "numeric literal"
                  : "array member"),
        );
    } catch {
      loss("sheet", "value verification");
    }
  }
}
