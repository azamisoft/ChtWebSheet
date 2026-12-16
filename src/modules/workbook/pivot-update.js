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
  const source = state.model.sheets.find((s) => s.name === spec.sheet);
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

function prepare(sheet, table, index, layout, data, label) {
  if (isSheetProtected(sheet)) throw Error(label("locked"));
  const old = table.range;
  if (!bounded(old, sheet) || !validLayout(layout, data.headers.length)) throw Error(label("invalid"));
  if (!table.pivotStamp || reportStamp(sheet, old) !== table.pivotStamp) throw Error(label("changed"));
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
    sheet.tables.some((t) => t !== table && t.range && intersects(range, t.range)) ||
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
  return { sheet, table, index, layout, range, output };
}
function writeReport({ sheet, table, layout, range, output }) {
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
      const layout =
        table === target
          ? next
          : {
              ...(table.pivotLayout || initialLayout(table.pivotSource)),
              slicers: [...next.slicers],
              selections: structuredClone(next.selections),
            };
      const plan = prepare(sheet, table, index, layout, data, label);
      if (plans.some((p) => p.sheet === sheet && intersects(plan.range, p.range)))
        throw Error(label("occupied"));
      plans.push(plan);
    }
  });
  if (!plans.some((p) => p.table === target)) throw Error(label("invalid"));
  const indexes = plans.map((p) => p.index);
  const sheetsBefore = captureSheetsForHistory(indexes);
  const range = activeSelectionRange(),
    ranges = activeSelectionRanges();
  try {
    plans.forEach(writeReport);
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
