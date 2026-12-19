import { storedScalar } from "./cell-content.js";
import { unchangedSerial } from "./excel-value-audit.js";
import {
  excelSerial1900To1904,
  excelSerial1904To1900,
  isCalendarFormat,
  workbookUses1904DateSystem,
} from "../ui/help-and-utilities.js";

// Only calendar literals use the editor's 1900 timeline. Clipboard numbers,
// calculation results and file values are in workbook units, including times.
export function modelLiteral(value, format, mac = workbookUses1904DateSystem()) {
  return typeof value === "number" && mac && isCalendarFormat(format)
    ? excelSerial1904To1900(value)
    : value;
}

export function workbookLiteral(cell, value = storedScalar(cell)) {
  if (typeof value !== "number") return value;
  const mac = workbookUses1904DateSystem();
  if (value === cell?.raw) {
    const original = unchangedSerial(cell, mac);
    if (original !== undefined) return original;
  }
  return mac && isCalendarFormat(cell?.numFmt) ? excelSerial1900To1904(value) : value;
}

// Changing presentation never parses text or rebases a formula cache.
// Preserve the exact input serial even if the epoch shift costs a low bit.
export function setNumberFormat(cell, format) {
  if (!cell) return;
  const next = String(format || "");
  delete cell.inferredFormat;
  if (cell.numFmt === next) return;
  if (
    !cell.formula &&
    typeof cell.raw === "number" &&
    (isCalendarFormat(cell.numFmt) || isCalendarFormat(next))
  ) {
    const value = workbookLiteral(cell);
    cell.raw = modelLiteral(value, next);
    if (cell.cached != null) cell.cached = cell.raw;
    cell.excelSerial = { value, raw: cell.raw, format: next, mac: workbookUses1904DateSystem() };
  }
  cell.numFmt = next;
  if (cell.formula || cell.raw != null || cell.cached != null) cell.display = "";
}
