import { storedFormula } from "./cell-content.js";

// A total has two representations in XLSX. Only the worksheet can express
// explicit blanks, zeroes, typed values and overrides. Derive the active
// column properties from it, including after a cell-only undo or a paste.
export function totalColumn(sheet, table, offset) {
  const source = table.columns?.[offset] || {};
  if (!table.showTotalsRow) return source;
  const { bottom, left } = table.range;
  const cell = sheet.cells?.[bottom + ":" + (left + offset)];
  const formula = storedFormula(cell).replace(/^=/, "");
  const clean = withoutTotal(source);
  if (!formula) {
    if (typeof cell?.raw === "string" && cell.raw && !cell.cached?.error) clean.totalsRowLabel = cell.raw;
    return clean;
  }
  const subtotal = formula.match(/^SUBTOTAL\(\s*(\d+)\s*,\s*(.+?)\s*\)$/i);
  const codes = {
    average: 101,
    countNums: 102,
    count: 103,
    max: 104,
    min: 105,
    stdDev: 107,
    sum: 109,
    var: 110,
  };
  const fn = source.totalsRowFunction;
  if (subtotal && codes[fn] === Number(subtotal[1])) {
    const name = String(source.name || "").replace(/['#@[\]]/g, "'$&");
    const ref = subtotal[2].toLowerCase();
    for (const prefix of ["", table.name, table.displayName]) {
      if (prefix == null) continue;
      if (
        ["[" + name + "]", "[[#Data],[" + name + "]]"].some((field) => (prefix + field).toLowerCase() === ref)
      )
        return { ...clean, totalsRowFunction: fn };
    }
  }
  return { ...clean, totalsRowFunction: "custom", totalsRowFormula: formula };
}

function withoutTotal(column) {
  return { ...column, totalsRowFunction: "none", totalsRowFormula: "", totalsRowLabel: "" };
}

export function activeTable(sheet, table) {
  if (!table?.range || !table.showTotalsRow || !table.columns) return table;
  return { ...table, columns: table.columns.map((_, offset) => totalColumn(sheet, table, offset)) };
}

// Called before the workbook-wide structural reference transform. Translate
// the template to the first surviving record in OLD coordinates first. A
// relative B5 then tracks old B6; an absolute $B$5 still refers to deleted data.
export function deleteTableRows(table, start, count, translate) {
  const { top, bottom } = table.range,
    end = start + count - 1;
  const first = top + Number(table.showHeaderRow !== false);
  const last = bottom - Number(!!table.showTotalsRow);
  const removeTotals = table.showTotalsRow && start <= bottom && end >= bottom;
  const lost = start <= first && first <= end ? Math.max(0, Math.min(end, last) - first + 1) : 0;
  if (!removeTotals && !lost) return table;
  const columns = (table.columns || []).map((column) => {
    const next = removeTotals ? withoutTotal(column) : { ...column };
    if (lost && next.calculatedColumnFormula) {
      const formula = "=" + next.calculatedColumnFormula.replace(/^=/, "");
      next.calculatedColumnFormula = translate(formula, lost, 0).replace(/^=/, "");
    }
    return next;
  });
  return { ...table, columns, ...(removeTotals && { showTotalsRow: false }) };
}
