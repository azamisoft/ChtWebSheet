import { storedScalar } from "./cell-content.js";

// Keep the planned result across style compaction and undo/redo. Symbols
// don't enter HTML/JSON, clipboard text, agent context or Excel metadata.
// A later explicit content edit supersedes the earlier plan.
export const editIntent = Symbol("workbook edit");

export function planFormula(cell, formula) {
  cell[editIntent] = { formula };
}

export function planOperation(cell, result) {
  cell[editIntent] = result?.error ? { error: result.error } : { number: result };
}

export function editDifference(cell, workbookValue) {
  const plan = cell[editIntent];
  if (!plan) return;
  if (plan.formula !== undefined) {
    if (cell.formula !== plan.formula) return "formula reference edit";
    return;
  }
  if (cell.formula) return "paste operation type";
  const value = storedScalar(cell);
  if (plan.error) return value?.error === plan.error ? undefined : "paste operation error";
  if (typeof value !== "number") return "paste operation type";
  const actual = workbookValue(cell);
  if (actual !== plan.number) return "paste operation value";
}

export function checkEdit(cell, workbookValue) {
  const mismatch = editDifference(cell, workbookValue);
  if (mismatch) throw new Error("Excel / " + mismatch);
}
