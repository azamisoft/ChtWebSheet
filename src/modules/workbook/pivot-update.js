import { ensureTableColumnMetadata } from "./tables-and-validation.js";
import { resolvePivotSheet, bindPivotSource, tableControl } from "./pivot-dependencies.js";
import {
  activateAutoFilterTable,
  reapplyVisibleTableAutoFilters,
  syncAutoFilterStateToMatchingTable,
} from "../data/sort-and-autofilter.js";
import { decodeCell } from "../ui/help-and-utilities.js";
import { state } from "../../app-core.js";
import { getSheetId } from "./saving-and-export.js";
import {
  formulaScalarValueForCell,
  activeSelectionRange,
  activeSelectionRanges,
  updateCellModel,
} from "../editing/pointers-and-formula-evaluation.js";
import {
  captureSheetsForHistory,
  restoreSheetsFromHistory,
  pushHistory,
} from "../editing/structure-and-history.js";
import { refreshWorkbookChartsFromSources } from "../editing/autofill.js";
import { buildFormulaEngine, renderWorkbook } from "./formulas-and-sheet-tabs.js";
import { scheduleWorkbookPersistence } from "./import-model.js";
import { ensureSheetSize, applyExcelTableStyle } from "../ui/ribbon-and-links.js";
import { isSheetProtected } from "../ui/sheet-protection-and-translation.js";
import { arrayCell } from "../formula/excel-arrays.js";
import {
  bounded,
  sourceKey,
  intersects,
  reportStamp,
  reportMatrix,
  validLayout,
  initialLayout,
} from "./pivot-layout.js";

export function readPivotSource(spec) {
  const source = resolvePivotSheet(state.model, spec);
  const r = spec.range;
  if (!source || !bounded(r, source) || r.bottom <= r.top) return null;
  const id = getSheetId(source.name);
  const records = [];
  for (let row = r.top; row <= r.bottom; row++) {
    const values = [];
    for (let col = r.left; col <= r.right; col++) {
      const x = formulaScalarValueForCell(source, id, row, col);
      values.push(x == null || x === "" ? null : typeof x === "object" ? String(x.value ?? x) : x);
    }
    records.push(values);
  }
  const headers = records.shift().map((x, i) => String(x ?? "Field " + (i + 1)));
  return { headers, records, source };
}

function prepare(sheet, table, index, layout, data, label, create = false) {
  if (isSheetProtected(sheet)) throw Error(label("locked"));
  const old = table.range;
  if ((!create && !bounded(old, sheet)) || !validLayout(layout, data.headers.length))
    throw Error(label("invalid"));
  if (!create && (!table.pivotStamp || reportStamp(sheet, old) !== table.pivotStamp))
    throw Error(label("changed"));
  const output = reportMatrix(layout, data.headers, data.records, label);
  if (!output) throw Error(label("invalid"));
  const range = {
    ...old,
    sheetIndex: index,
    bottom: old.top + output.length - 1,
    right: old.left + output[0].length - 1,
  };
  if (
    range.bottom > 1048576 ||
    range.right > 16384 ||
    (data.source === sheet && intersects(range, table.pivotSource.range)) ||
    sheet.tables?.some((t) => t !== table && t.range && intersects(range, t.range)) ||
    sheet.merges?.some((m) => intersects(range, m))
  )
    throw Error(label("occupied"));
  for (let i = range.top; i <= range.bottom; i++)
    for (let j = range.left; j <= range.right; j++) {
      if (i <= old.bottom && j <= old.right) continue;
      const cell = sheet.cells[i + ":" + j];
      if (cell?.formula || (cell?.raw != null && cell.raw !== "") || arrayCell(sheet, i, j))
        throw Error(label("occupied"));
    }
  return { sheet, table, index, layout, range, output, create };
}
function writeReport({ sheet, table, layout, range, output, create }) {
  if (create) (sheet.tables ??= []).push(table);
  const old = table.range;
  ensureSheetSize(sheet, range.bottom, range.right);
  for (let i = old.top; i <= old.bottom; i++)
    for (let j = old.left; j <= old.right; j++) {
      if (i > range.bottom || j > range.right) delete sheet.cells[i + ":" + j];
    }
  output.forEach((row, i) =>
    row.forEach((v, j) => updateCellModel(sheet, range.top + i, range.left + j, v, { literal: true })),
  );
  applyExcelTableStyle(sheet, range);
  for (let col = range.left; col <= range.right; col++) {
    const column = sheet.columns[col - 1];
    column.width = Math.max(
      column.width,
      Math.min(280, Math.max(100, Array.from(output[0][col - range.left]).length * 10 + 32)),
    );
  }
  // Imported table column descriptors take precedence over the header cells
  // during Excel export. Rebuild the descriptors along with the report.
  table.columns = output[0].map((name, index) => ({ id: index + 1, name }));
  Object.assign(table, { range, pivotLayout: layout, pivotStamp: reportStamp(sheet, range) });
}

// Validate every destination before writing a single cell. Only slicer
// edits propagate across reports, never field order or aggregation changes.
export function updateReport(target, next, link, label) {
  const data = readPivotSource(target.pivotSource);
  if (!data) throw Error(label("invalid"));
  const plans = [];
  state.model.sheets.forEach((sheet, index) => {
    for (const table of sheet.tables || []) {
      if (
        table !== target &&
        (!link || !table.pivotSource || sourceKey(table.pivotSource) !== sourceKey(target.pivotSource))
      )
        continue;
      let layout = next;
      if (table !== target) {
        layout = structuredClone(table.pivotLayout || initialLayout(table.pivotSource));
        if (link !== true) {
          const { field, report, enabled } = link;
          if (report && report !== table) continue;
          const connected = layout.slicers.includes(field);
          const existing = (target.pivotLayout || initialLayout(target.pivotSource)).slicers.includes(field);
          if (!report && !connected && existing) continue;
          if (enabled === false || !next.slicers.includes(field)) {
            layout.slicers = layout.slicers.filter((i) => i !== field);
            delete layout.selections[field];
          } else {
            if (!connected) layout.slicers.push(field);
            if (next.selections[field]) layout.selections[field] = [...next.selections[field]];
            else delete layout.selections[field];
          }
        }
      }
      const plan = prepare(sheet, table, index, layout, data, label);
      if (plans.some((p) => p.sheet === sheet && intersects(plan.range, p.range)))
        throw Error(label("occupied"));
      plans.push(plan);
    }
  });
  if (!plans.some((p) => p.table === target)) throw Error(label("invalid"));
  applyPlans(plans, label);
}

export function copyToSource(target, address, label) {
  const pos = decodeCell(address.trim());
  const data = readPivotSource(target.pivotSource);
  if (
    !pos ||
    !data ||
    !Number.isSafeInteger(pos.row) ||
    !Number.isSafeInteger(pos.col) ||
    pos.row < 1 ||
    pos.col < 1
  )
    throw Error(label("invalid"));
  const sheet = data.source;
  const index = state.model.sheets.indexOf(sheet);
  const { sheet: name, range, valueIndex } = target.pivotSource;
  const layout = structuredClone(target.pivotLayout || initialLayout(target.pivotSource));
  const table = {
    pivotSource: bindPivotSource(sheet, { sheet: name, range: { ...range }, valueIndex }),
    name: "Pivot_" + crypto.randomUUID().replaceAll("-", ""),
    id: crypto.randomUUID(),
    range: { top: pos.row, left: pos.col, bottom: pos.row - 1, right: pos.col - 1 },
    showHeaderRow: true,
    showFilterButton: false,
    style: "PivotStyleMedium9",
  };
  applyPlans([prepare(sheet, table, index, layout, data, label, true)], label);
  return { index, ...pos };
}

function applyPlans(plans, label) {
  const indexes = [...new Set(plans.map((p) => p.index))];
  changeSheets(indexes, label, () => plans.forEach(writeReport));
}

export function updateTableSlicer(table, field, selected, label) {
  const sheet = state.model.sheets[state.activeSheetIndex];
  if (isSheetProtected(sheet)) throw Error(label("locked"));
  if (
    !sheet.tables?.includes(table) ||
    table.pivotSource ||
    !Number.isInteger(field) ||
    field < 0 ||
    field > table.range.right - table.range.left ||
    table.showHeaderRow === false
  )
    throw Error(label("invalid"));
  changeSheets([state.activeSheetIndex], label, () => {
    ensureTableColumnMetadata(sheet, table);
    const controls = (table.tableSlicers ??= []);
    if (!controls.some((s) => s.field === field)) controls.push(tableControl(table, field));
    if (selected !== undefined) {
      const filter = activateAutoFilterTable(sheet, table);
      const col = table.range.left + field;
      if (selected.length) filter.criteria[col] = selected;
      else delete filter.criteria[col];
      syncAutoFilterStateToMatchingTable(sheet);
      reapplyVisibleTableAutoFilters(sheet);
    }
  });
}

function changeSheets(indexes, label, change) {
  const sheetsBefore = captureSheetsForHistory(indexes);
  const range = activeSelectionRange(),
    ranges = activeSelectionRanges();
  try {
    change();
    state.hf = buildFormulaEngine(state.model);
    refreshWorkbookChartsFromSources();
    pushHistory({
      sheetIndex: state.activeSheetIndex,
      sheetsBefore,
      sheetsAfter: captureSheetsForHistory(indexes),
      selectionBefore: range,
      selectionAfter: range,
      selectionBeforeRanges: ranges,
      selectionAfterRanges: ranges,
      label: label("title"),
    });
  } catch (err) {
    restoreSheetsFromHistory(sheetsBefore);
    state.hf = buildFormulaEngine(state.model);
    renderWorkbook();
    throw err;
  }
  renderWorkbook();
  scheduleWorkbookPersistence();
}
