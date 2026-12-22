import { relsPath } from "./excel-xml.js";
import { offlineFormula,readHostState } from "./excel-host-state.js";
import { printRanges } from "./object-references.js";
import { layoutNames, verifyObjects } from "./excel-object-audit.js";
import { modelLiteral } from "./typed-values.js";
import { excelWorksheetDataValidationsXml } from "./export-model-and-measurement.js";
import { nativePropertyReader, restoreNativeProperties, verifyNativeProperties } from "./excel-native-properties.js";
import { spillFor } from "../formula/excel-arrays.js";
import { restoreWorksheetScalars, verifyValueSemantics } from "./excel-value-audit.js";
import {verifyExportedStyles} from "./excel-style-audit.js";
import { explicitTableData } from "./table-identity.js";
import { excelFunctionNames } from "../formula/excel-functions.js";
import { trustedCalculation, formulaReadsCurrent } from "../formula/calculation-state.js";
import { errorCode } from "../formula/excel-values.js";
import { precisionInput, roundDisplayed } from "../formula/display-precision.js";
import { readPrivateXml } from "./excel-private-xml.js";
import { readBookMetadata, readSheetMetadata, restoreMetadata } from "./excel-metadata.js";
import { readExternalBooks, writeExternalBooks, verifyExternalBooks } from "./excel-external-links.js";
import { iterationStatus } from "../formula/iterations.js";
import { readModelManifest, writeModelManifest } from "./pivot-model.js";
import {readOriginals,restoreAndCheck} from "./excel-original-parts.js";
import {prepareChartNames,readPivotCharts} from "./excel-pivot-charts.js";
import {overlappingHiddenRows,readHiddenRows,writeHiddenRows} from "./excel-row-visibility.js";
import { writePivotLayouts, readPivotLayouts, adoptLocalPivots } from "./excel-pivot-layout.js";
import { readTableSlicers,writeTableSlicers } from "./excel-slicer-writer.js";
import { writeNewPivots } from "./excel-pivot-writer.js";
import { capturePivots, restorePivots } from "./excel-pivots.js";
import { excelArrayFormulaCheck } from "./formulas-and-sheet-tabs.js";
import { markDynamicArrays } from "./excel-arrays.js";
import { columnName, decodeCell, isDateFormat, isCalendarFormat, workbookUses1904DateSystem, excelSerial1900To1904 } from "../ui/help-and-utilities.js";
import {readPermissions, writePermissions} from "./excel-permissions.js";
import {readQueries,writeQueries} from "./excel-queries.js";
import {readDiscussions, writeDiscussions} from "./excel-discussions.js";
import {readPackage} from "./excel-package-reader.js";
import { JSZip, state, XLSX } from "../../app-core.js";
import { add, child, children, serialize, signature, xml, descendants } from "./excel-xml.js";
import { workbookSheetPaths } from "./ooxml-drawings.js";
import { readConditions, restoreConditions } from "./excel-conditions.js";
import { readDrawings, writeDrawings } from "./excel-drawings.js";
import { getSheetId } from "./saving-and-export.js";
import { calculatedCellValue } from "../editing/pointers-and-formula-evaluation.js";

function printSignature(sheet) {
  const {
    margins,
    orientation,
    scale,
    fitToPage,
    fitToWidth,
    fitToHeight,
    pageOrder,
    paperSize,
    firstPageNumber,
    centerHorizontal,
    centerVertical,
    printHeadings,
    printGridLines,
    blackAndWhite,
    draftQuality,
    comments,
    cellErrors,
  } = sheet.pageLayout || {};
  return signature({
    margins,
    orientation,
    scale,
    fitToPage,
    fitToWidth,
    fitToHeight,
    pageOrder,
    paperSize,
    firstPageNumber,
    centerHorizontal,
    centerVertical,
    printHeadings,
    printGridLines,
    blackAndWhite,
    draftQuality,
    comments,
    cellErrors,
  });
}

function printSource(sheet, root) {
  const result = { setupKey: printSignature(sheet), footerKey: signature(sheet.headerFooter || {}) };
  for (const tag of ["pageSetup", "pageMargins", "printOptions", "headerFooter"]) {
    const node = child(root, tag);
    if (!node) continue;
    // Match the original device settings by relationship, then allocate a
    // fresh ID on the output worksheet even if the sheet order has changed.
    if (tag === "pageSetup") {
      const id = node.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
      if (id) result.printerId = id;
    }
    node.removeAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    result[tag] = serialize(node);
  }
  // ExcelJS does not expose both axes on every import. Indexes in CWS mark
  // the first row/column of the next page. Preserve partial and automatic
  // breaks in the file, but only manual breaks are user-editable guides.
  const breaks = { rows: [], cols: [] };
  for (const [tag, axis] of [
    ["rowBreaks", "rows"],
    ["colBreaks", "cols"],
  ]) {
    const node = child(root, tag);
    if (!node) continue;
    result[tag] = serialize(node);
    const manual = children(node, "brk").filter((entry) => /^(1|true)$/.test(entry.getAttribute("man")));
    breaks[axis] = [
      ...new Set(
        manual
          .map((entry) => Number(entry.getAttribute("id")) + 1)
          .filter((index) => Number.isInteger(index) && index > 1),
      ),
    ].sort((a, b) => a - b);
  }
  if ((result.rowBreaks || result.colBreaks) && sheet.pageLayout) {
    sheet.pageLayout.pageBreaks = breaks;
    result.breaksKey = signature(breaks);
  }
  return result;
}

export async function captureExcelParts(buffer, model, theme) {
  const zip = await readPackage(buffer,JSZip);
  const originalTheme = await zip.file("xl/theme/theme1.xml")?.async("text");
  if (originalTheme && xml(originalTheme).localName === "theme") model.excelTheme = originalTheme;
  const bookXml = await zip.file("xl/workbook.xml").async("text");
  const paths = workbookSheetPaths(bookXml, await zip.file("xl/_rels/workbook.xml.rels").async("text"));
  const styleXml = await zip.file("xl/styles.xml")?.async("text");
  const styles = styleXml ? xml(styleXml) : null;
  const captureProperties = nativePropertyReader(styles, decodeCell);
  const dxfs = children(child(styles, "dxfs"), "dxf");
  const fonts = children(child(styles, "fonts"), "font");
  const sheets = new Map(model.sheets.map((s) => [s.name, s]));
  const pivotOwners = [];
  const bookRoot = xml(bookXml);
  model.excelMetadata = readBookMetadata(bookRoot);
  const names = descendants(bookRoot, "definedName").filter(
    (node) =>
      node.hasAttribute("localSheetId") &&
      ["_xlnm.Print_Area", "_xlnm.Print_Titles"].includes(node.getAttribute("name")),
  );
  for (const { name, path } of paths) {
    const sheet = sheets.get(name);
    if (!sheet) continue;
    const warnings = [];
    try {
      const text = await zip.file(path)?.async("text");
      if (!text) throw new Error("Missing sheet");
      // Avoid building a second DOM for potentially millions of cells.
      const root = xml(text.replace(/<((?:[\w.-]+:)?sheetData)\b[^>]*>[\s\S]*?<\/\1\s*>/, ""));
      pivotOwners.push({path, name, root});
      readHiddenRows(root,sheet);
      readPermissions(sheet,root);
      sheet.excelMetadata = readSheetMetadata(root, fonts);
      captureProperties(sheet, text);
      restoreWorksheetScalars(sheet, text, columnName, isDateFormat, workbookUses1904DateSystem(model), modelLiteral, warnings);
      // ExcelJS reads a link's target but discards its tooltip.
      for (const link of children(child(root,"hyperlinks"),"hyperlink")) {
        if (!link.hasAttribute("tooltip")) continue;
        const at=decodeCell(link.getAttribute("ref")?.split(":")[0] || "");
        const cell=at && sheet.cells[at.row+":"+at.col];
        if(cell?.hyperlink) cell.excelLink={target:String(cell.hyperlink),tooltip:link.getAttribute("tooltip")};
        else warnings.push("objects");
      }
      sheet.excelPrint = printSource(sheet, root);
      const local = names.filter((node) => paths[Number(node.getAttribute("localSheetId"))]?.name === name);
      if (local.length) {
        sheet.excelPrint.names = local.map(serialize);
        sheet.excelPrint.nameKey = printNameSignature(sheet);
      }
      const conditions = readConditions(root, dxfs, theme);
      if (conditions.length) sheet.excelConditions = conditions;
      if (descendants(child(root, "extLst"), "conditionalFormatting").length > conditions.filter(g=>g.extended).length) warnings.push("extended");
      await readDrawings(zip, sheet, root, path, warnings);
    } catch (err) {
      console.warn("Cannot capture all Excel features", name, err);
      warnings.push("parts");
    }
    if (warnings.length) sheet.excelWarnings = [...new Set(warnings)];
  }
  const capturedAssets = new Set(model.sheets.flatMap(s=>(s.excelAnchors || []).flatMap(a=>(a.assets?.files || []).map(f=>f.path))));
  const pathsInZip = Object.keys(zip.files).filter(path=>!path.endsWith("/") && !capturedAssets.has(path));
  let hasLinks=false;
  try { hasLinks=await readExternalBooks(zip,model,bookXml); } catch { /* reported below */ }
  await readOriginals(zip,model,styleXml,pivotOwners);
  const capturedHost = new Set([...(model.excelOriginal?.dependencies || []),
    ...model.sheets.flatMap(sheet => sheet.hostControls || [])].flatMap(record =>
    record.graph.flatMap(part => part.rels ? [part.key, relsPath(part.key)] : [part.key])));
  const unsupported = [
    ["links", hasLinks ? /^xl\/(connections\.xml|queryTables\/|model\/)/i : /^xl\/(connections\.xml|queryTables\/|externalLinks\/|model\/)/i],
    ["objects", /^xl\/(activeX|embeddings|ctrlProps|diagrams|webextensions)\//i],
    ["signature", /^_xmlsignatures\//i],
  ];
  model.excelWarnings = unsupported
    .filter(([, re]) => pathsInZip.some((p) => !capturedHost.has(p) && re.test(p)))
    .map(([key]) => key);
  try {await readQueries(zip,model,JSZip,pivotOwners);} catch {model.excelWarnings.push("links");}
  try {
    await readPrivateXml(zip, model);
  } catch {
    model.excelOriginal.loss.push("workbook / customXml");
  }
  try {await readDiscussions(zip,model,pivotOwners);} catch {model.excelWarnings.push("objects");}
  try {await readHostState(zip,model)} catch {model.excelWarnings.push("parts")}
  readModelManifest(model, bookXml);
  await capturePivots(zip, model, bookXml, pivotOwners);
  try { await readTableSlicers(zip,model,pivotOwners); adoptLocalPivots(model); } catch { model.excelWarnings.push("pivot"); }
  for (const { name, root } of pivotOwners) {readPivotLayouts(root, sheets.get(name), model);readPivotCharts(sheets.get(name))}
}

function printNameSignature(sheet, legacy = false) {
  // Switching tabs or extending the used range can change sheetIndex and
  // the unused axis of repeating titles. Only their actual bounds matter.
  const areas = printRanges(sheet.pageLayout?.printArea);
  const { rows, cols } = sheet.pageLayout?.printTitles || {};
  return signature([
    sheet.name,
    legacy ? areas[0] && [areas[0].top, areas[0].left, areas[0].bottom, areas[0].right]
      : areas.map(area => [area.top, area.left, area.bottom, area.right, !!area.fullRow, !!area.fullColumn]),
    rows && [rows.top, rows.bottom],
    cols && [cols.left, cols.right],
  ]);
}

// Old standalone files kept the full union only in the original name.
// Never reinstate a range explicitly changed or cleared by the user.
export function recoverPrintAreas(sheet, decode) {
  const saved = sheet.excelPrint;
  if (!saved?.names?.length || !sheet.pageLayout?.printArea?.range ||
      saved.nameKey !== printNameSignature(sheet, true)) return;
  try {
    const area = saved.names.map(xml).find(n => n.getAttribute("name") === "_xlnm.Print_Area");
    if (!area) return;
    const restored = decode(area.textContent);
    if (!restored) return;
    sheet.pageLayout.printArea = restored;
    saved.nameKey = printNameSignature(sheet);
  } catch {
    saved.invalidArea = true;
  }
}

// ExcelJS rebuilds print areas from a single range. Keep unions, absolute
// references and repeating titles as written when the user did not edit them.
async function restorePrintNames(zip, model) {
  const root = xml(await zip.file("xl/workbook.xml").async("text"));
  let names = child(root, "definedNames");
  let updated = false;
  model.sheets.forEach((sheet, index) => {
    const source = sheet.excelPrint;
    const same = source?.names?.length && source.nameKey === printNameSignature(sheet);
    const refs = layoutNames(sheet, columnName);
    if (!source?.names?.length && !Object.values(refs).some(Boolean)) return;
    if (!names)
      names = add(
        root,
        "definedNames",
        {},
        children(root).find((n) =>
          /^(calcPr|oleSize|customWorkbookViews|pivotCaches|extLst)$/.test(n.localName),
        ),
      );
    for (const [name, ref] of Object.entries(refs)) {
      const original = source?.names?.map(xml).find(n =>
        n.localName === "definedName" && n.getAttribute("name") === name);
      for (const old of children(names, "definedName")) {
        if (old.getAttribute("name") === name && old.getAttribute("localSheetId") === String(index)) {
          old.remove();
          updated = true;
        }
      }
      if (!ref && !(same && original)) continue;
      const node = original || add(names, "definedName", { name });
      if (!same || !original) node.textContent = ref;
      node.setAttribute("localSheetId", index);
      if (original) names.appendChild(node);
      updated = true;
    }
  });
  if (updated) zip.file("xl/workbook.xml", serialize(root));
}

function restorePrint(sheet, root) {
  const original = sheet.excelPrint;
  if (!original) return;
  const sameLayout = original.setupKey === printSignature(sheet);
  const sameText = original.footerKey === signature(sheet.headerFooter || {});
  const order = [
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
  ];
  const sameBreaks = original.breaksKey === signature(sheet.pageLayout?.pageBreaks || {});
  for (const tag of order.slice(0, 6)) {
    const unchanged = tag === "headerFooter" ? sameText : tag.endsWith("Breaks") ? sameBreaks : sameLayout;
    if (!unchanged || !original[tag]) continue;
    const source = xml(original[tag]);
    if (source.localName !== tag) throw new Error("Invalid page settings");
    const existing = child(root, tag);
    if (existing) existing.replaceWith(source);
    else
      root.insertBefore(
        source,
        children(root).find((el) => order.indexOf(el.localName) > order.indexOf(tag)) || null,
      );
  }
}

// ExcelJS emits font properties in mapping order. Preserve font indexes and
// every property value, but serialize CT_Font children in SDK schema order.
function orderFontProperties(styles) {
  const names = "b i strike condense extend outline shadow u vertAlign sz color name family charset scheme".split(" ");
  let changed = false;
  for (const font of children(child(styles, "fonts"), "font")) {
    const nodes = children(font);
    if (nodes.some(n => !names.includes(n.localName))) continue;
    const sorted = [...nodes].sort((a, b) => names.indexOf(a.localName) - names.indexOf(b.localName));
    if (nodes.every((node, i) => node === sorted[i])) continue;
    for (const node of sorted) font.appendChild(node);
    changed = true;
  }
  return changed;
}

export async function writeExcelParts(zip, model, report, newPivots) {
  if (model.excelTheme && xml(model.excelTheme).localName === "theme") zip.file("xl/theme/theme1.xml", model.excelTheme);
  await restorePrintNames(zip, model);
  const types = xml(await zip.file("[Content_Types].xml").async("text"));
  const styles = xml(await zip.file("xl/styles.xml").async("text"));
  const retiredNames = new Set();
  const pivots = await restorePivots(zip, model, types, report,
    (sheet,cell)=>liveFormulaResult(sheet, getSheetId(sheet.name), cell, {report}), retiredNames);
  await prepareChartNames(zip,newPivots);
  const styleIds = new Map();
  for (const [index, sheet] of model.sheets.entries()) {
    const overlapping = overlappingHiddenRows(sheet);
    if (
      !overlapping.length &&
      !sheet.tables?.some(t => t.pivotSource) &&
      !sheet.excelSlicerAnchors?.length &&
      !sheet.excelPrint && !sheet.protection && !sheet.excelEditRanges?.length &&
      !sheet.excelConditions?.length &&
      !sheet.images?.length &&
      !sheet.excelAnchors?.length &&
      !sheet.inkStrokes?.length
    )
      continue;
    const path = "xl/worksheets/sheet" + (index + 1) + ".xml";
    const text = await zip.file(path).async("text");
    // Do not reserialize cell data, phonetic runs or ExcelJS's inline XML.
    const data = text.match(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/)?.[0];
    const root = xml(data ? text.replace(data, "<sheetData/>") : text);
    writeHiddenRows(root,overlapping);
    writePermissions(sheet,root);
    writePivotLayouts(root, sheet, newPivots, model);
    restorePrint(sheet, root);
    restoreConditions(sheet, root, styles, styleIds);
    await writeDrawings(zip, sheet, path, root, types, index, (key, object) =>
      report?.(key, sheet.name + " / " + object),
      pivots,newPivots,
    );
    let result = serialize(root);
    if (data) result = result.replace(/<sheetData\s*\/>/, () => data);
    if (data && !result.includes(data)) throw new Error("Failed to restore sheet data");
    zip.file(path, result);
  }
  await writeNewPivots(zip, model, newPivots, types);
  await writeTableSlicers(zip,model,types,report);
  const arrayFormula = excelArrayFormulaCheck(model);
  await markDynamicArrays(zip, model, types, arrayFormula);
  await writeExternalBooks(zip,model,types);
  await writeModelManifest(model, zip, report);
  await writeQueries(zip,model,types,report);
  await writeDiscussions(zip,model,types);
  const changedStyles=await restoreAndCheck(zip,model,types,styles,report);
  const changedFonts = await restoreMetadata(zip, model, report, styles);
  const originals = await restoreNativeProperties(zip, model, styles, columnName);
  if (orderFontProperties(styles) || styleIds.size || changedStyles || changedFonts || originals.length) zip.file("xl/styles.xml", serialize(styles));
  zip.file("[Content_Types].xml", serialize(types));
  if (report) {
    await verifyObjects(zip, model, report, columnName);
    await verifyExternalBooks(zip, model, report);
    await verifyNativeProperties(zip, originals, report);
    const mac = workbookUses1904DateSystem(model);
    await verifyValueSemantics(zip, model, report, {
      arrayFormula,
      retiredNames,
      columnName, mac, spillFor, errorCode, validationBlock: excelWorksheetDataValidationsXml,
      ...(state.hf && !state.formulaEngineFallback && model.calcProperties?.calcMode !== "manual" && {
        convertText(text) {
          const value = state.hf.evaluator.interpreter.arithmeticHelper.coerceToMaybeNumber(text);
          return value?.val ?? value;
        },
        readOperand(sheet, cell) {
          return state.hf.getCellValue({sheet: getSheetId(sheet.name), row: cell.row - 1, col: cell.col - 1});
        },
        precision: (cell, value) => typeof value === "number" ? precisionInput(model, cell, value) : value,
      }),
      serializeFormula: text => excelFunctionNames(explicitTableData(text, model), true),
      expectedFormula(cell) {
        if (!cell.dataTableFormula) return excelFunctionNames(explicitTableData(cell.formula.replace(/^=/, ""), model), true);
      },
      currentReads(sheet, cell) {
        return model.calcProperties?.calcMode === "manual" || formulaReadsCurrent(state.hf, {
          sheet: getSheetId(sheet.name), row: cell.row - 1, col: cell.col - 1,
        });
      },
      expectedCache(sheet, cell) {
        // Manual calculation may intentionally retain an older result.
        if (cell.dataTableFormula) return;
        if (model.calcProperties?.calcMode === "manual" && model.calcProperties.calcOnSave === false)
          return exportableCache(cell.cached ?? undefined);
        return liveFormulaResult(sheet, getSheetId(sheet.name), cell, {});
      },
      expectedSerial(cell) {
        if (!isDateFormat(cell.numFmt)) return;
        return mac && isCalendarFormat(cell.numFmt) ? excelSerial1900To1904(cell.raw) : cell.raw;
      },
    });
  }
  if(report) await verifyExportedStyles(zip,model,report,columnName,XLSX?.SSF?.get_table?.());
}

// A manual workbook exposes the last computed values until an explicit
// calculation (or a save with calcOnSave). Do not copy the formatted label.
export function refreshManualResults(sheets = state.model?.sheets) {
  if (state.model?.calcProperties?.calcMode !== "manual" || !state.hf) return;
  for (const sheet of sheets) {
    const sheetId = state.hf.getSheetId(sheet.name);
    for (const cell of Object.values(sheet.cells || {})) {
      if (!cell.formula) continue;
      const value = liveFormulaResult(sheet, sheetId, cell, { recalculate: true });
      if (value === undefined) continue;
      cell.cached = value;
      cell.display = "";
    }
  }
}

// V1 can return half a surrogate pair. Keep the in-memory value for
// dependent formulas but never encode it as a replacement character.
export function exportableCache(value, report, address) {
  if (typeof value === "string" && /[\uD800-\uDFFF]/u.test(value)) {
    report?.("formula", address);
    return undefined;
  }
  return value;
}

export function liveFormulaResult(sheet, sheetId, cell, options) {
  const address = sheet.name + "!" + columnName(cell.col) + cell.row;
  const host=offlineFormula(cell,state.model);
  if(host){
    options.report?.("offline",address+" · "+host.names.join(", "));
    return exportableCache(host.value??undefined,options.report,address);
  }
  if (!options.recalculate && state.model?.calcProperties?.calcMode === "manual" &&
      state.model.calcProperties.calcOnSave === false && cell.cached != null)
    return exportableCache(cell.cached, options.report, address);
  // Use raw values, not formatted canvas strings or the old Excel cache.
  let value;
  if (state.hf && sheetId != null && !state.formulaEngineFallback) {
    try {
      const at={sheet:sheetId,row:cell.row-1,col:cell.col-1};
      if(iterationStatus(state.hf,at)==="failed" || !trustedCalculation(state.hf,at,state.model)){
        options.report?.("formula",address);
        return undefined;
      }
      value = calculatedCellValue(sheet, sheetId, cell);
    } catch {
      value = null;
    }
  }
  if (!options.recalculate && typeof value === "string")
    return exportableCache(value, options.report, address);
  if (
    ["number", "boolean", "string"].includes(typeof value) &&
    (typeof value !== "number" || Number.isFinite(value))
  )
    return state.model?.calcProperties?.fullPrecision === false ? roundDisplayed(value, cell.numFmt) : value;
  const error = errorCode(value);
  if (["#DIV/0!", "#N/A", "#REF!", "#NUM!", "#NULL!", "#VALUE!", "#CALC!"].includes(error)) return { error };
  options.report?.("formula", address);
  // A cache we cannot verify is more dangerous than an absent one.
  return undefined;
}

export function excelReport() {
  const problems = new Map();
  const record = (code, detail = "") => {
    if (!problems.has(code)) problems.set(code, new Set());
    problems.get(code).add(detail);
  };
  function check(model, type) {
    if (["xls","xlsb"].includes(type.value)) record("legacy");
    if (["xls","xlsb"].includes(type.value)) {
      for (const path of model.excelOriginal?.inventory || []) record("loss",path);
      for (const item of [model, ...model.sheets]) {
        for (const name of Object.keys(item.excelMetadata || {})) record("loss", (item.name || "workbook") + " / " + name);
      }
    }
    if (model.ooxmlPackage?.hasVbaProject && !["xlsm","xltm"].includes(type.value)) record("macro");
    for (const key of model.excelWarnings || []) record(key);
    for (const sheet of model.sheets) {
      for (const key of sheet.excelWarnings || []) record(key, sheet.name);
      if (sheet.images?.some((i) => ["slicer", "timeline"].includes(i.objectKind || i.shape?.objectKind)))
        record("pivot", sheet.name);
    }
    if (!problems.size) return true;
    const language = document.documentElement.lang;
    const pick = (ja, en, zh) => (language === "en" ? en : language === "zh-CN" ? zh : ja);
    const messages = {
      loss: pick("保存できない Excel オブジェクト", "Excel objects that could not be preserved", "未能保留的 Excel 对象"),
      binary: pick("元のレコードに書き戻せない変更", "Changes requiring binary conversion", "无法按原始记录写回的变更"),
      offline: pick("保存時の値を保持します。オンライン更新はできません", "Original cached values retained. Online refresh unavailable", "保留原有缓存，未在线刷新"),
      legacy: pick(
        "XLS / XLSB では数式が計算値になり、書式・図形・マクロなどが失われることがあります",
        "XLS / XLSB may replace formulas with values and discard styles, drawings and macros",
        "XLS / XLSB 可能把公式转成计算值并丢失样式、图形和宏",
      ),
      macro: pick(
        "マクロは XLSM で保存してください",
        "Use XLSM to keep VBA macros",
        "请保存为 XLSM 以保留宏",
      ),
      pivotSnapshot: pick(
        "複数テーブルのピボットはスナップショットです。元データの更新には CWS を使用してください",
        "Multi-table pivots use a snapshot. Refresh the joined data in CWS",
        "多表透视表使用快照，请在 CWS 刷新关联数据",
      ),
      pivotRefresh: pick(
        "元データが変更されています。Excel でピボットテーブルを更新してください",
        "Source data changed. Refresh the PivotTable in Excel",
        "源数据已更改，请在 Excel 中刷新数据透视表",
      ),
      pivot: pick(
        "ピボット・スライサーの更新機能",
        "Pivot or slicer interactivity",
        "透视表或切片器的刷新和交互",
      ),
      links: pick("外部接続・データモデル", "External connections and data models", "外部连接或数据模型"),
      signature: pick("電子署名", "Digital signatures", "数字签名"),
      objects: pick(
        "埋め込みオブジェクト・コメント・SmartArt",
        "Embedded objects, threaded comments or SmartArt",
        "嵌入对象、线程批注或 SmartArt",
      ),
      formula: pick(
        "未計算の数式はキャッシュを省略し、Excel で再計算します",
        "Unverified formula caches omitted. Recalculate in Excel",
        "部分公式无法验证，已省略旧缓存，请在 Excel 重算",
      ),
      drawing: pick(
        "図形の一部・グループ・リンク",
        "Drawing details, groups or links",
        "部分图形细节、组合或链接",
      ),
      chartExtras: pick(
        "グラフの種類または拡張スタイル",
        "Chart type or extended styling",
        "图表类型或扩展样式",
      ),
      image: pick("書き込めない画像", "Images that cannot be written", "无法写入的图片"),
      extended: pick("条件付き書式の拡張機能", "Conditional formatting extensions", "扩展条件格式"),
      parts: pick("読めなかった Excel オブジェクト", "Unreadable workbook objects", "未能解析的工作簿对象"),
    };
    const summary = [...problems].map(([key, set]) => {
      const details = [...set].filter(Boolean);
      return (
        "• " +
        (messages[key] || messages.parts) +
        (details.length
          ? " — " + (key === "binary" ? details.join("\n") : details.slice(0, 5).join(", ") + (details.length > 5 ? " … (" + details.length + ")" : ""))
          : "")
      );
    });
    return window.confirm(
      [
        pick(
          "Excel 互換性の確認。次の機能は完全には保存できません。",
          "Excel compatibility check. These features may change or be lost.",
          "Excel 兼容性检查。以下内容可能发生变化或丢失。",
        ),
        ...summary,
        pick("保存を続けますか？", "Continue saving?", "继续保存吗？"),
      ].join("\n"),
    );
  }
  return { record, check };
}
