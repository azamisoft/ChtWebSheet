import { lexicalCall, referenceProducer } from "./reference-compiler.js";
import { referenceOwner } from "./calculation-state.js";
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
  return !!node?.boundPosition || (node?.procedureName !== "XLOOKUP" && referenceProducer(node?.procedureName));
}

// Preserve a lookup's reference only for consumers that request one.
// Value-only arrays and scalar fallbacks have no source cell identity.
export function referenceArgument(plugin, node, context) {
  const base = unwrapArgument(node);
  if (base?.procedureName === "XLOOKUP" || lexicalCall(base?.procedureName))
    return plugin.interpreter.evaluateAstWithoutPostprocessing(base, context);
  return plugin.evaluateAst(node, context);
}

// The evaluator unwraps one-cell ranges before its numeric reducer sees
// them. Preserve reference coercion (ignore text/empty, count errors for
// COUNTA) while retaining the engine's normal reduction and range caching.
export function registerReferenceAggregates(engine) {
  const Numeric = engine.getFunctionPlugin("AVERAGE");
  // A calculated criterion is re-evaluated at virtual row offsets. Its
  // translated ranges have no dedicated cached range vertex. Parentheses
  // select the native value reducer without altering the stored formula.
  const preserveReferences = new Set(["SUM", "SUMSQ", "MIN", "MAX", "COUNT", "COUNTA", "AVERAGE", "PRODUCT"]);
  class VirtualAggregates extends Numeric {}
  class ReferenceAggregates extends Numeric {
    // Preserve the difference between no numeric operands and a genuine
    // product of one. Keep the engine's scalar coercion and range cache.
    doProduct(args, context) {
      return this.reduce(args, context, null, "CWS_PRODUCT",
        (a, b) => a === null ? b : b === null ? a : a * b,
        value => value.val ?? value,
        value => value instanceof CellError || typeof (value?.val ?? value) === "number" ? value : undefined,
      ) ?? 0;
    }

    evaluateAst(node, context) {
      const base = unwrapArgument(node);
      // The lookup returns a one-cell range only for a reference hit.
      // Keep it until reduction, without changing scalar fallbacks.
      if (base?.procedureName === "XLOOKUP" || lexicalCall(base?.procedureName))
        return this.interpreter.evaluateAstWithoutPostprocessing(base, context);
      const value = super.evaluateAst(node, context);
      const enclosed = base !== node && ["CELL_REFERENCE", "CELL_RANGE", "COLUMN_RANGE", "ROW_RANGE"].includes(base?.type);
      // A one-element array must retain the same coercion as a larger
      // array. In particular, {TRUE} and {"42"} are not scalar literals.
      if (value instanceof SimpleRangeValue) return value;
      if (!enclosed && base?.type !== "ARRAY" && !computedReference(base)) return value;
      return SimpleRangeValue.onlyValues([[value]]);
    }
  }
  for (const name of Object.keys(Numeric.implementedFunctions)) {
    if (engine.getFunctionPlugin(name) !== Numeric) continue;
    const method = Numeric.implementedFunctions[name].method;
    const Plugin = preserveReferences.has(name) ? ReferenceAggregates : VirtualAggregates;
    Plugin.prototype[method] = function (ast, context) {
      if (referenceOwner(this.dependencyGraph, context.formulaAddress) !== context.formulaAddress) {
        const args = ast.args.map((arg) =>
          ["CELL_RANGE", "ROW_RANGE", "COLUMN_RANGE"].includes(arg.type)
            ? { type: "PARENTHESES", expression: arg }
            : arg,
        );
        ast = { ...ast, args };
      }
      return Numeric.prototype[method].call(this, ast, context);
    };
    engine.registerFunction(name, Plugin);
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
  const emptyA = a === EmptyValue || a == null;
  const emptyB = b === EmptyValue || b == null;
  if (emptyA || emptyB) return Number(emptyA) - Number(emptyB);
  if (typeof a !== typeof b) return rank(a) - rank(b);
  if (typeof a === "string") return a.localeCompare(b, undefined, { sensitivity: "accent", numeric: false });
  return a === b ? 0 : a > b ? 1 : -1;
}
