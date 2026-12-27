import {
  workbookStructuredTableRefs,
  structuredReferenceTokenAt,
  parseStructuredReferenceSpec,
  consumeFormulaDoubleQuotedText,
  consumeFormulaSingleQuotedSheetName,
} from "../workbook/formulas-and-sheet-tabs.js";
import {
  rewriteStructuredReferenceTokenColumn,
  escapeStructuredReferenceColumnName,
} from "../workbook/tables-and-validation.js";

// Excel advances a qualified single-column specifier on horizontal fill.
// Ordinary clipboard copy, row specifiers and explicit spans keep their names.
export function shiftFillFields(formula, delta, model) {
  const tables = new Map(
    workbookStructuredTableRefs(model).map((ref) => [ref.name.toLowerCase(), ref.columns]),
  );
  let output = "",
    cursor = 0;
  for (let i = 0; i < formula.length; ) {
    if (formula[i] === '"') {
      i = consumeFormulaDoubleQuotedText(formula, i);
      continue;
    }
    if (formula[i] === "'") {
      i = consumeFormulaSingleQuotedSheetName(formula, i);
      continue;
    }
    if (formula[i] !== "[") {
      i++;
      continue;
    }
    const token = structuredReferenceTokenAt(formula, i);
    if (!token) break;
    const start = i;
    i = token.end;
    const name = /[\p{L}\p{M}\p{N}_.\\]+$/u.exec(formula.slice(0, start))?.[0];
    const columns = tables.get(name?.toLowerCase());
    if (!columns?.length || formula[start - name.length - 1] === "]" || /\]\s*:\s*\[/.test(token.text))
      continue;
    const field = parseStructuredReferenceSpec(token.text)?.colStart;
    if (!field) continue;
    const index = columns.findIndex((c) => c.toLowerCase() === field.toLowerCase());
    if (index < 0) continue;
    const target = columns[(((index + delta) % columns.length) + columns.length) % columns.length];
    const next =
      /^\[[^\[\]@#]+\]$/.test(token.text) && /^[\p{L}\p{N}]+$/u.test(target)
        ? { changed: true, text: "[" + escapeStructuredReferenceColumnName(target) + "]" }
        : rewriteStructuredReferenceTokenColumn(token.text, field, target);
    if (!next.changed) continue;
    output += formula.slice(cursor, start) + next.text;
    cursor = i;
  }
  return cursor ? output + formula.slice(cursor) : formula;
}
