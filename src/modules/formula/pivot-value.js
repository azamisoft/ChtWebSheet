import { initialLayout } from "../workbook/pivot-layout.js";
const key = (v) =>
  String(v ?? "")
    .trim()
    .toLowerCase();
const same = (a, b) => key(a) === key(b);
const total = (v) => /^(?:grand total|総計|总计|合計|合计)$/iu.test(String(v));
const subtotal = (v) => String(v).replace(/ (?:total|合計|小計|汇总)$/iu, "");

// Use the actual visible report. Re-aggregating source rows would ignore its
// filters, calculated items, grouping, display mode and refresh state.
export function pivotValue(model, sheetName, row, col, measure, pairs, invalid) {
  const sheet = model.sheets.find((s) => s.name === sheetName);
  const table = sheet?.tables?.find(
    ({ pivotSource, range: r }) =>
      pivotSource && r && row >= r.top && row <= r.bottom && col >= r.left && col <= r.right,
  );
  if (!table || pairs.length % 2) return invalid;
  const { range: r, pivotSource: spec } = table;
  const layout = table.pivotLayout || initialLayout(spec);
  const source = model.sheets.find((s) => s.name === spec.sheet);
  const get = (s, i, j) => {
    const c = s?.cells[i + ":" + j];
    return c?.formula ? c.cached : c?.raw;
  };
  const field = (i) => get(source, spec.range.top, spec.range.left + i);
  const { rows, columns, values } = layout;
  const filters = new Map();
  for (let i = 0; i < pairs.length; i += 2) {
    const id = [...rows, ...columns].find((n) => same(field(n), pairs[i]));
    if (id === undefined || filters.has(id)) return invalid;
    filters.set(id, pairs[i + 1]);
  }
  const depth = table.pivotLayout ? 1 : table.pivotHeaderDepth || 1;
  const compact = layout.display === "compact" && rows.length > 1;
  const start = r.left + (compact ? 1 : rows.length);
  function matches(axis, items) {
    for (let i = 0; i < axis.length; i++) {
      const item = items[i];
      if (!filters.has(axis[i]))
        return (
          (i === 0 ? total(item) : !key(item) && subtotal(items[i - 1]) !== items[i - 1]) &&
          axis.slice(i).every((n) => !filters.has(n))
        );
      if (!same(subtotal(item), filters.get(axis[i]))) return false;
    }
    return true;
  }
  const headers = [],
    hits = [],
    labels = [];
  for (let j = start; j <= r.right; j++) {
    const idx = (j - start) % values.length,
      v = values[idx];
    const parts = String(get(sheet, r.top + depth - 1, j) ?? "").split(/\s+·\s+/);
    const caption = parts.at(-1);
    if (columns.length && depth > 1) {
      for (let k = 0; k < columns.length; k++) {
        const x = get(sheet, r.top + depth - 1 - columns.length + k, j);
        if (key(x)) headers[k] = x;
      }
    }
    if (!matches(columns, depth > 1 ? headers : parts)) continue;
    if (
      (!v.calc && same(measure, field(v.field))) ||
      (v.caption && same(measure, v.caption)) ||
      same(measure, caption) ||
      same(measure, caption.split(" / ").at(-1))
    )
      hits.push(j);
  }
  if (hits.length !== 1) return invalid;
  const answers = [];
  for (let i = r.top + depth; i <= r.bottom; i++) {
    if (compact) labels.splice(0, labels.length, ...String(get(sheet, i, r.left)).split(/\s+\/\s+/));
    else
      for (let k = 0; k < rows.length; k++) {
        const label = get(sheet, i, r.left + k);
        if (key(label)) {
          labels[k] = label;
          labels.length = k + 1;
        }
      }
    if (matches(rows, labels)) answers.push(get(sheet, i, hits[0]));
  }
  return answers.length === 1 ? (answers[0] ?? 0) : invalid;
}
