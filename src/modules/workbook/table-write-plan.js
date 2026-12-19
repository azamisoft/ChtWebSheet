import { writableRange } from "./write-policy.js";
import { intersectingSpills } from "../formula/excel-arrays.js";
import { storedFormula } from "./cell-content.js";

// Optional ListObject writes cannot extend a user's permission to edit one
// cell. Check the whole derived operation before the first metadata/style
// change. If it is blocked, keep the explicit input as an ordinary edit.
export function canWriteTableArea(sheet, range) {
  if (!writableRange(sheet, range)) return false;
  for (const { data } of intersectingSpills(sheet, range))
    if (data.length > 1 || data[0].length > 1) return false;
  return true;
}

export function canExtendTable(sheet, old, next) {
  return (
    (old.right >= next.right ||
      canWriteTableArea(sheet, {
        ...old,
        left: old.right + 1,
        right: next.right,
      })) &&
    (old.bottom >= next.bottom || canWriteTableArea(sheet, { ...next, top: old.bottom + 1 }))
  );
}

// A template is relative to the FIRST data row. Never infer a template
// from a single trailing override. A blank in a populated column is also
// an exception. Keep exceptions in the actual worksheet, so a record
// move, cut, undo or re-import cannot associate them with the wrong row.
export function uniformColumn(cells, { top, bottom }, col, shift, address = (row) => row) {
  const first = storedFormula(cells[address(top) + ":" + col]);
  if (!first || bottom < top) return "";
  for (let row = top + 1; row <= bottom; row++)
    if (storedFormula(cells[address(row) + ":" + col]) !== shift(first, row - top, 0)) return "";
  return first;
}

export function columnEditPlan(sheet, before, rows, col, row, input, template, shift) {
  const cells = before.cells;
  const previous = template || uniformColumn(cells, rows, col, shift);
  const writes = [];
  const next = shift(input, rows.top - row, 0);
  // A formula referring above row 1 cannot be rebased as a template.
  if (next !== input && next.includes("#REF!") && !input.includes("#REF!")) return;
  for (let i = rows.top; i <= rows.bottom; i++) {
    const prior = cells[i + ":" + col];
    if (previous) {
      // Once exceptions exist the column is no longer uniform. A
      // single-cell edit is a new exception, not a change of template.
      if (storedFormula(prior) !== shift(previous, i - rows.top, 0)) return;
    } else if (prior?.formula || prior?.hyperlink || (prior?.raw != null && prior.raw !== "")) {
      return;
    }
    if (i === row) continue;
    const formula = shift(input, i - row, 0);
    if (storedFormula(prior) === formula) continue;
    if (!canWriteTableArea(sheet, { top: i, bottom: i, left: col, right: col })) return;
    writes.push({ row: i, formula });
  }
  return { template: next.slice(1), writes };
}
