import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";

// HyperFormula has no separate CALC type. Retain an error through IFERROR,
// COUNT and nested expressions, with the Excel error code at the boundary.
const codes = {
  [ErrorType.DIV_BY_ZERO]: "#DIV/0!",
  [ErrorType.VALUE]: "#VALUE!",
  [ErrorType.NUM]: "#NUM!",
  [ErrorType.NA]: "#N/A",
  [ErrorType.REF]: "#REF!",
  [ErrorType.NAME]: "#NAME?",
  [ErrorType.SPILL]: "#SPILL!",
};

export function calculationError() {
  return new CellError(ErrorType.VALUE, "#CALC!");
}

export function errorCode(value) {
  if (value?.type === ErrorType.VALUE && value.message === "#CALC!") return value.message;
  if (value instanceof CellError) return codes[value.type];
  return value?.error ?? value?.value;
}

// In a variadic aggregate, a bare A1 has the same provenance as A1:A1.
// Literal arguments, including logical values and numeric text, stay scalar.
export function statisticInputs(ast, args) {
  return args.map((value, i) => {
    let arg = ast.args[i];
    while (arg?.type === "PARENTHESIS") arg = arg.expression;
    if (value instanceof SimpleRangeValue || arg?.type !== "CELL_REFERENCE") return value;
    return SimpleRangeValue.onlyValues([[value]]);
  });
}

// Exact lookups keep identifiers such as "0012", "12" and 12 distinct.
// Excel sorts numbers before text before logicals in a sorted lookup vector.
export function compareLookup(a, b) {
  const rank = (v) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
  if (a === EmptyValue || a == null) a = 0;
  if (b === EmptyValue || b == null) b = 0;
  if (typeof a !== typeof b) return rank(a) - rank(b);
  if (typeof a === "string") return a.localeCompare(b, undefined, { sensitivity: "accent", numeric: false });
  return a === b ? 0 : a > b ? 1 : -1;
}
