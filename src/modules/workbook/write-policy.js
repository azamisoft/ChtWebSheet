import { splitsSpill } from "../formula/excel-arrays.js";
import { protectionAt } from "./excel-style-state.js";
import { rangePermitted } from "./excel-permissions.js";

export class WriteDenied extends Error {
  constructor(message = "保護されたシート上のロックされたセルは変更できません。") {
    super(message);
    this.name = "WriteDenied";
  }
}

export function workbookStructureLocked(model) {
  return /^(1|true|on)$/i.test(model?.excelMetadata?.workbookProtection?.lockStructure || "");
}

export function assertStructureWritable(model) {
  if (workbookStructureLocked(model)) throw new WriteDenied("ブックの構成が保護されています。");
}

export function lockedCell(sheet, row, col) {
  return protectionAt(sheet,row,col)?.locked !== false && !rangePermitted(sheet, row, col);
}

// Missing cells inherit the axis protection, then Excel’s locked default. Check even the parts
// outside the current used range, before expanding or clearing the sheet.
export function writableRange(sheet, range, permission) {
  if (!sheet?.protection?.enabled) return true;
  if (permission) return sheet.protection[permission] === true;
  if (!range) return false;
  for (let row = range.top; row <= range.bottom; row++) {
    for (let col = range.left; col <= range.right; col++) if (lockedCell(sheet, row, col)) return false;
  }
  return true;
}

export function assertWritable(sheet, range, permission) {
  if (!permission && splitsSpill(sheet, range)) throw new WriteDenied("配列の一部は変更できません。");
  if (!writableRange(sheet, range, permission))
    throw new WriteDenied(permission ? "保護されたシートではこの操作は許可されていません。" : undefined);
}
