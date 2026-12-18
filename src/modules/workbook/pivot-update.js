import { projectModel } from "./pivot-model.js";
import { rowWidth } from "./pivot-analytics.js";
import { ensureTableColumnMetadata } from "./tables-and-validation.js";
import { resolvePivotSheet, livePivotRange, bindPivotSource, tableControl } from "./pivot-dependencies.js";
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
  itemKey,
  intersects,
  reportStamp,
  reportMatrix,
  validLayout,
  initialLayout,
} from "./pivot-layout.js";

export function readPivotSource(spec) {
  const source = resolvePivotSheet(state.model, spec);
  const r = livePivotRange(source, spec);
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
  const ids = new Map();
  const edges = projectModel(state.model, spec, headers, records, (s, row, col) => {
    if (!ids.has(s)) ids.set(s, getSheetId(s.name));
    const value = formulaScalarValueForCell(s, ids.get(s), row, col);
    return value === "" || value == null
      ? null
      : typeof value === "object"
        ? String(value.value ?? value)
        : value;
  });
  // A malformed, unrelated lookup should not prevent using the base
  // table. A pinned relationship, however, must never silently disappear.
  if (!edges && !spec.modelEdges?.length) {
    headers.length = r.right - r.left + 1;
    for (const row of records) row.length = headers.length;
    return { headers, records, edges: [], source, range: r };
  }
  return edges && { headers, records, edges, source, range: r };
}

function prepare(sheet, table, index, layout, data, label, create = false) {
  if (isSheetProtected(sheet)) throw Error(label("locked"));
  const old = table.range;
  if ((!create && !bounded(old, sheet)) || !validLayout(layout, data.headers.length))
    throw Error(label("invalid"));
  if (!create && (!table.pivotStamp || reportStamp(sheet, old) !== table.pivotStamp))
    throw Error(label("changed"));
  // Do not widen an entirely missing selection to all items on refresh.
  for (const key of ["filters", "selections"]) {
    for (const [field, chosen] of Object.entries(layout[key] || {})) {
      const live = new Set(data.records.map((row) => itemKey(row[field])));
      const kept = chosen.filter((item) => live.has(item));
      if (kept.length && kept.length !== chosen.length)
        layout = { ...layout, [key]: { ...layout[key], [field]: kept } };
    }
  }
  let chartMembers;
  const output = reportMatrix(layout, data.headers, data.records, label, (rows, columns, detail) => {
    if (!rows.length) return;
    const indexes = (groups) => groups.flatMap((g, i) => (g.totalLevel == null ? [i] : []));
    const row = detail || indexes(rows),
      col = indexes(columns);
    chartMembers = { row, col };
  });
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
    (data.source === sheet && intersects(range, data.range)) ||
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
  return {
    sheet,
    table,
    index,
    layout,
    range,
    output,
    create,
    chartMembers,
    sourceRange: data.range,
    edges:
      data.edges?.length && !validLayout(layout, data.range.right - data.range.left + 1) ? data.edges : [],
  };
}
function writeReport({ sheet, table, layout, range, output, create, chartMembers, sourceRange, edges }) {
  if (create) (sheet.tables ??= []).push(table);
  table.pivotSource.range = { ...sourceRange };
  if (edges?.length) table.pivotSource.modelEdges = edges;
  else delete table.pivotSource.modelEdges;
  table.pivotMembers = chartMembers;
  const old = table.range;
  ensureSheetSize(sheet, range.bottom, range.right);
  for (let i = old.top; i <= old.bottom; i++)
    for (let j = old.left; j <= old.right; j++) {
      if (i > range.bottom || j > range.right) delete sheet.cells[i + ":" + j];
    }
  output.forEach((row, i) =>
    row.forEach((v, j) => updateCellModel(sheet, range.top + i, range.left + j, v, { literal: true })),
  );
  const oldLayout = table.pivotLayout || table.pivotSource.layout;
  const oldLabels = oldLayout ? rowWidth(oldLayout) : undefined;
  const labelCount = rowWidth(layout);
  for (let i = 1; i < output.length; i++)
    for (let j = 0; j < output[0].length; j++) {
      const cell = sheet.cells[range.top + i + ":" + (range.left + j)];
      if (!cell) continue;
      const mode = j >= labelCount ? layout.values[(j - labelCount) % layout.values.length]?.show : null;
      if (["totalPct", "rowPct", "columnPct", "changePct", "yoy","parentRowPct","parentColumnPct","runningPct"].includes(mode)) {
        if (!cell.pivotPercent) cell.pivotPercent = { previous: cell.numFmt };
        cell.numFmt = "0.00%";
      } else if (
        cell.pivotPercent ||
        (cell.numFmt === "0.00%" &&
          oldLayout &&
          j >= oldLabels &&
          ["totalPct", "rowPct", "columnPct", "changePct", "yoy","parentRowPct","parentColumnPct","runningPct"].includes(
            oldLayout.values[(j - oldLabels) % oldLayout.values.length]?.show,
          ))
      ) {
        cell.numFmt = cell.pivotPercent?.previous || "General";
        delete cell.pivotPercent;
      }
    }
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

// Validate every destination before writing a single cell. Only linked
// controls propagate across reports, never field order or aggregations.
export function updateReport(target, next, link, label) {
  const data = readPivotSource(target.pivotSource);
  if (!data) throw Error(label("invalid"));
  const plans = [];
  const key = (t) => JSON.stringify([t.pivotSource.sourceTable, t.pivotSource.modelEdges]);
  const projections = new Map([[key(target), data]]);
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
        if (link.timeline != null) {
          const i = link.timeline;
          const previous = target.pivotLayout || initialLayout(target.pivotSource);
          if (link.report && link.report !== table) continue;
          if (!link.report && previous.timelines?.[i] && !layout.timelines?.[i]) continue;
          if (link.enabled === false || !next.timelines?.[i]) delete layout.timelines?.[i];
          else (layout.timelines ??= {})[i] = { ...next.timelines[i] };
        } else if (link !== true) {
          const { field, report, enabled } = link;
          if (report && report !== table) continue;
          const connected = layout.slicers.includes(field);
          const existing = (target.pivotLayout || initialLayout(target.pivotSource)).slicers.includes(field);
          if (!report && !connected && existing) continue;
          if (enabled === false || !next.slicers.includes(field)) {
            layout.slicers = layout.slicers.filter((i) => i !== field);
            delete layout.selections[field];
            delete layout.slicerStyles?.[field];
          } else {
            if (!connected) layout.slicers.push(field);
            if (next.selections[field]) layout.selections[field] = [...next.selections[field]];
            else delete layout.selections[field];
          }
        }
      }
      const id = key(table);
      if (!projections.has(id)) projections.set(id, readPivotSource(table.pivotSource));
      const projection = projections.get(id);
      if (!projection) throw Error(label("invalid"));
      // Connected reports can pin different joins. Never use another report's rows.
      const field = link?.timeline ?? link?.field;
      if (table !== target && field != null && projection.headers[field] !== data.headers[field])
        throw Error(label("invalid"));
      const plan = prepare(sheet, table, index, layout, projection, label);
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
  const { sheet: name, valueIndex } = target.pivotSource;
  const layout = structuredClone(target.pivotLayout || initialLayout(target.pivotSource));
  const table = {
    pivotSource: bindPivotSource(sheet, { sheet: name, range: { ...data.range }, valueIndex }),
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

export function styleTableSlicer(table, field, style, label) {
  const sheet = state.model.sheets[state.activeSheetIndex];
  const control = table.tableSlicers?.find((s) => s.field === field);
  if (!control || !sheet.tables.includes(table) || isSheetProtected(sheet)) throw Error(label("locked"));
  changeSheets([state.activeSheetIndex], label, () => {
    control.style = style;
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
