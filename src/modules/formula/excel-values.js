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
  if (value?.type === ErrorType.VALUE && (value.message === "#CALC!" || value.message === "#NULL!"))
    return value.message;
  if (value instanceof CellError) return codes[value.type];
  return value?.error ?? value?.value;
}

// In a variadic aggregate, a bare A1 has the same provenance as A1:A1.
// Literal arguments, including logical values and numeric text, stay scalar.
export function unwrapArgument(node) {
  while (node?.type === "PARENTHESES" || node?.type === "PARENTHESIS") node = node.expression;
  return node;
}

function computedReference(node) {
  node = unwrapArgument(node);
  return ["CWSINDEX", "CWSOFFSET", "CWSRANGE", "INDIRECT"].includes(node?.procedureName);
}

// The evaluator unwraps one-cell ranges before its numeric reducer sees
// them. Preserve reference coercion (ignore text/empty, count errors for
// COUNTA) while retaining the engine's normal reduction and range caching.
export function registerReferenceAggregates(engine) {
  const Numeric = engine.getFunctionPlugin("AVERAGE");
  class ReferenceAggregates extends Numeric {
    evaluateAst(node, context) {
      const value = super.evaluateAst(node, context);
      const base = unwrapArgument(node);
      const enclosed = base !== node && (base?.type === "CELL_REFERENCE" || base?.type === "CELL_RANGE");
      if ((!enclosed && !computedReference(base)) || value instanceof SimpleRangeValue) return value;
      return SimpleRangeValue.onlyValues([[value]]);
    }
  }
  for (const name of ["SUM", "SUMSQ", "MIN", "MAX", "COUNT", "COUNTA", "AVERAGE", "PRODUCT"]) {
    if (engine.getFunctionPlugin(name) !== Numeric) continue;
    const method = Numeric.implementedFunctions[name].method;
    ReferenceAggregates.prototype[method] = function (ast, context) {
      return Numeric.prototype[method].call(this, ast, context);
    };
    engine.registerFunction(name, ReferenceAggregates);
  }
}

export function statisticArgument(arg, value) {
  if (value instanceof SimpleRangeValue) return value;
  arg = unwrapArgument(arg);
  // A 1x1 range or array can also arrive as an unwrapped value. A failed
  // lookup (e.g. INDIRECT with an invalid address) is still a scalar error.
  if (arg?.type === "CELL_REFERENCE" || arg?.type === "CELL_RANGE" || arg?.type === "ARRAY" ||
      (computedReference(arg) && !(value instanceof CellError))) {
    return SimpleRangeValue.onlyValues([[value]]);
  }
  return value;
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
