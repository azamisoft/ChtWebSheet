import { axisIds, needsAnalysis, analyze, matchesTime, validOptions } from "./pivot-analytics.js";
import { groupedMatrix } from "../formula/grouping.js";
export const pivotLabels = {
  empty: ["該当なし", "No matches", "无匹配数据"],
  blank: ["(空白)", "(blank)", "(空白)"],
};
export const summaries = ["SUM", "COUNT", "COUNTA", "AVERAGE", "MIN", "MAX", "PRODUCT", "MEDIAN"];
export const zones = ["rows", "columns", "values", "slicers"];
export const itemKey = (value) => JSON.stringify(typeof value === "string" ? value.toLowerCase() : value);
export const sourceKey = ({ sheet, range: r, sourceTable }) =>
  sourceTable
    ? JSON.stringify([sheet, sourceTable])
    : JSON.stringify([sheet, r.top, r.left, r.bottom, r.right]);
export const intersects = (a, b) =>
  a.top <= b.bottom && a.bottom >= b.top && a.left <= b.right && a.right >= b.left;
export function bounded(r, sheet) {
  return (
    r &&
    [r.left, r.top, r.right, r.bottom].every(Number.isSafeInteger) &&
    r.left > 0 &&
    r.top > 0 &&
    r.left <= r.right &&
    r.top <= r.bottom &&
    r.right <= Math.min(16384, sheet.colCount) &&
    r.bottom <= Math.min(1048576, sheet.rowCount)
  );
}

// Fingerprint the generated cells, independent of formatting, to protect
// manual edits if an operation shrinks or replaces the report.
export function reportStamp(sheet, r) {
  let code = 2166136261;
  for (let row = r.top; row <= r.bottom; row++)
    for (let col = r.left; col <= r.right; col++) {
      const cell = sheet.cells[row + ":" + col];
      const token = JSON.stringify(cell?.formula ?? (cell?.raw === "" ? null : (cell?.raw ?? null)));
      for (let i = 0; i < token.length; i++) code = Math.imul(code ^ token.charCodeAt(i), 16777619);
      code = Math.imul(code ^ 31, 16777619);
    }
  return (code >>> 0).toString(36);
}

export function initialLayout(source) {
  if (source.layout) return structuredClone(source.layout);
  return {
    rows: [0],
    columns: [],
    values: [
      { field: 0, op: "COUNTA" },
      ...(source.valueIndex >= 0 ? [{ field: source.valueIndex, op: "SUM" }] : []),
    ],
    slicers: [],
    selections: {},
  };
}
export function validLayout(layout, count) {
  const index = (x) => Number.isInteger(x) && x >= 0 && x < count;
  if (!layout || !zones.every((zone) => Array.isArray(layout[zone]))) return false;
  const { rows, columns, values, slicers, selections } = layout;
  const axes = [...rows, ...columns];
  return (
    axes.every(index) &&
    new Set(axes).size === axes.length &&
    axes.length <= 256 &&
    values.length > 0 &&
    values.every((v) => index(v?.field) && summaries.includes(v.op)) &&
    validOptions(layout, index) &&
    slicers.every(index) &&
    new Set(slicers).size === slicers.length &&
    !!selections &&
    typeof selections === "object" &&
    !Array.isArray(selections) &&
    Object.entries(selections).every(
      ([field, list]) =>
        slicers.includes(Number(field)) &&
        Array.isArray(list) &&
        list.length &&
        list.every((x) => typeof x === "string"),
    )
  );
}

// Dragging a source field adds a reference. Dragging an assigned chip
// moves that instance; measures may legitimately reuse the same field.
export function moveField(layout, from, index, zone, at, field, numeric) {
  const next = structuredClone(layout);
  const remove = (area, i) => {
    const [v] = next[area].splice(i, 1);
    if (area === zone && i < at) at--;
    if (area === "slicers" && area !== zone) {
      delete next.selections[v];
      delete next.slicerStyles?.[v];
    }
    return v;
  };
  const old = from && remove(from, index);
  if (zone) {
    const unique = zone === "slicers" ? ["slicers"] : zone === "values" ? [] : ["rows", "columns"];
    for (const area of unique) {
      const i = next[area].indexOf(field);
      if (i >= 0) remove(area, i);
    }
    next[zone].splice(
      at,
      0,
      zone === "values" ? (from === "values" ? old : { field, op: numeric ? "SUM" : "COUNTA" }) : field,
    );
  }
  for (const v of next.values)
    if (v.base != null && ![...next.rows, ...next.columns].includes(v.base)) {
      delete v.base;
      delete v.show;
    }
  return next;
}

// Table column names are case-insensitively unique in Excel. Reusing a
// measure or displaying two distinct keys as the same text is legitimate.
function uniqueNames(names) {
  const used = new Set();
  return names.map((value) => {
    const base = String(value);
    let candidate = base;
    let suffix = 2;
    while (used.has(candidate.toLowerCase())) candidate = base + " (" + suffix++ + ")";
    used.add(candidate.toLowerCase());
    return candidate;
  });
}

export function reportMatrix(layout, headers, records, label, onGroups) {
  const { rows, columns, values, selections } = layout;
  const filters = Object.entries(selections).map(([i, list]) => [i, new Set(list)]);
  for (const [i, list] of Object.entries(layout.filters || {}))
    if (list.length) filters.push([i, new Set(list)]);
  const times = Object.entries(layout.timelines || {});
  const selected = records.filter(
    (row) =>
      filters.every(([i, set]) => set.has(itemKey(row[i]))) &&
      times.every(([i, t]) => matchesTime(row[i], t)),
  );
  const labels =
    layout.display === "compact" && rows.length
      ? [rows.map((i) => headers[i]).join(" / ")]
      : axisIds(rows, layout).map((i) =>
          typeof i === "string" ? headers[i.split("/")[0]] + " (" + i.split("/")[1] + ")" : headers[i],
        );
  const valueNames = values.map(
    (v) =>
      (v.show && v.show !== "normal" ? label(v.show) + " · " : "") +
      (v.caption || label(v.op) + " / " + headers[v.field]),
  );
  if (!selected.length) {
    // Empty intersections still have a valid report, source and cache.
    onGroups?.([], columns.length ? [] : [{ items: [] }]);
    return [
      uniqueNames([...labels, ...valueNames]),
      [label("empty"), ...Array(labels.length + values.length - 1).fill("")],
    ];
  }
  const keys = (fields) => selected.map((row) => fields.map((i) => row[i] ?? label("blank")));
  const totals = (grand) => ({
    grand,
    subtotals: !!layout.totals?.subtotals,
    labels(prefix, levels) {
      const text = prefix.length ? prefix.at(-1) + " Total" : "Grand Total";
      return [...prefix.slice(0, -1), text, ...Array(levels - Math.max(1, prefix.length)).fill("")];
    },
  });
  if (needsAnalysis(layout))
    return analyze(layout, selected, label, totals, labels, valueNames, uniqueNames, onGroups);
  const matrix = groupedMatrix(
    {
      rows: keys(rows),
      columns: columns.length ? keys(columns) : undefined,
      values: selected,
      onGroups,
      measures: values.map((v) => ({ index: v.field, op: v.op })),
      headers: 0,
      rowTotals: totals(layout.totals?.bottom),
      colTotals: totals(layout.totals?.right),
      rowDepth: 0,
      colDepth: 0,
    },
    null,
  );
  if (!matrix) return null;
  // Use a single, unambiguous header row for both the worksheet table and
  // the export. Include all column-field levels, including repeated labels.
  const levels = matrix.splice(0, columns.length);
  const names = [...labels];
  for (let j = rows.length; j < matrix[0].length; j++) {
    const offset = (j - rows.length) % values.length;
    names.push([...levels.map((level) => level[j - offset]), valueNames[offset]].join(" · "));
  }
  return [uniqueNames(names), ...matrix];
}

export function tableDataRange(table) {
  const r = table.range;
  return {
    top: r.top,
    left: r.left,
    right: r.right,
    bottom: r.bottom - Number(table.showTotalsRow === true),
  };
}
