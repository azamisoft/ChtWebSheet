import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";
import { graphRectangle, referencePosition } from "./runtime-references.js";
import { lexicalCall, referenceProducer } from "./reference-compiler.js";
import { branchResult } from "./conditional-arrays.js";
import { validArraySize } from "./array-context.js";
import { calculationError, unwrapArgument } from "./excel-values.js";

// Helpers that populate one cell per invocation cannot store an inner
// matrix as a cell. Stop before publishing any partial result. Ordinary
// errors remain local to their element. REDUCE can carry a whole matrix.
export function lambdaGrid(height, width, compute) {
  if (!validArraySize(height, width)) return new CellError(ErrorType.SPILL);
  const rows = [];
  for (let r = 0; r < height; r++) {
    const row = [];
    for (let c = 0; c < width; c++) {
      const value = compute(r, c);
      if (value instanceof SimpleRangeValue || value?.procedureName === "LAMBDA") return calculationError();
      row.push(value);
    }
    rows.push(row);
  }
  return SimpleRangeValue.onlyValues(rows);
}

export function acceptsArguments(spec, count) {
  return !!spec && spec.required <= count && count <= spec.names.length;
}

// A function returned to a worksheet is not a displayable value. Only
// follow result positions, never operands or callbacks consumed by MAP etc.
export function cellExpression(node) {
  const root = unwrapArgument(node);
  const fn = root?.procedureName;
  if (fn === "LAMBDA") return { ...root, procedureName: "CWSCALCERROR", args: [] };
  if (!["IF", "IFERROR", "IFNA", "IFS", "SWITCH", "CHOOSE"].includes(fn)) return node;
  const args = root.args.map((arg, i) => {
    const result = fn === "IFS" ? i % 2 === 1
      : fn === "SWITCH" ? i > 0 && (i % 2 === 0 || i === root.args.length - 1)
      : fn === "IFERROR" || fn === "IFNA" || i > 0;
    return result ? cellExpression(arg) : arg;
  });
  return args.every((arg, i) => arg === root.args[i]) ? node : { ...root, args };
}

// An explicit empty argument and a missing optional argument share a
// marker. A supplied blank cell remains an ordinary EmptyValue.
export const omittedArgument = Symbol("omitted LAMBDA argument");
// Keep addresses until the consumer decides whether it needs coordinates,
// cell metadata or values. Never attach an address to a computed scalar.
const referenceBinding = Symbol("lexical reference");
export function lexicalValue(node, ctx, plugin, mode) {
  const base = unwrapArgument(node);
  if (mode && lexicalCall(base?.procedureName)) return plugin.lexicalResult(base, ctx, mode);
  if (mode === "address") return referencePosition(plugin, base, ctx);
  if (base?.procedureName === "LAMBDA") return base;
  const direct = ["CELL_REFERENCE", "CELL_RANGE", "ROW_RANGE", "COLUMN_RANGE"].includes(base?.type);
  if (mode === "binding") {
    if (direct || base?.boundPosition) return { [referenceBinding]: base };
    if (referenceProducer(base?.procedureName)) {
      // Resolve a computed selector once per binding. A named local may be
      // read repeatedly or captured by an inner function.
      const at = referencePosition(plugin, base, ctx);
      if (at && !(at instanceof CellError)) {
        const { sheet, row, col, height = 1, width = 1, axis } = at;
        const value = graphRectangle(plugin, ctx, { sheet, row, col }, height, width, undefined, axis);
        return { [referenceBinding]: { type: "NUMBER", value, boundPosition: at } };
      }
    }
  }
  if (mode === "return" && base?.procedureName === "XLOOKUP")
    return plugin.interpreter.evaluateAstWithoutPostprocessing(base, ctx);
  const result = plugin.evaluateAst(node, ctx);
  // Preserve reference coercion for reducers. HF unwraps single cells
  // for ordinary arithmetic, but SUM and COUNT can request the raw result.
  if (mode === "return" && !(result instanceof SimpleRangeValue) &&
      (direct || base?.boundPosition || referenceProducer(base?.procedureName)))
    return SimpleRangeValue.onlyValues([[result]]);
  return result;
}

function argumentsForCall(nodes, ctx, plugin) {
  return nodes.map(node => node.type === "EMPTY" || unwrapArgument(node)?.omitted
    ? omittedArgument : lexicalValue(node, ctx, plugin, "binding"));
}

// Bind into fresh syntax nodes. Never mutate HF's shared parsed formula or
// stringify values (which would lose errors, ranges and quoted strings).
const key = (n) => n?.toUpperCase();
const named = (node) =>
  node?.procedureName === "CWSNAMED" ? { ...node.args[1], self: key(node.args[0].value) } : node;
export function bindExpression(node, env) {
  if (!node || typeof node !== "object") return node;
  if (Array.isArray(node)) return node.map((n) => bindExpression(n, env));
  if (node.type === "NAMED_EXPRESSION" && env.has(key(node.expressionName))) {
    const value = env.get(key(node.expressionName));
    if (value?.[referenceBinding]) return value[referenceBinding];
    if (value === omittedArgument) return { type: "NUMBER", value: EmptyValue, omitted: true };
    if (value?.procedureName === "LAMBDA") return value;
    return { type: typeof value === "string" ? "STRING" : "NUMBER", value };
  }
  if (node.type === "FUNCTION_CALL") {
    const fn = key(node.procedureName);
    if (fn === "CWSNAMED") return bindExpression(named(node), env);
    if (fn === "LAMBDA" || fn === "LET") return { ...node, scope: new Map(env) };
    const args = node.args.map((n) => bindExpression(n, env));
    const closure = env.get(fn);
    if (closure?.procedureName === "LAMBDA") return { ...node, procedureName: "CWSAPPLY", args, closure };
    if (fn === "IF" || fn === "IFS") return { ...node, procedureName: "CWSBRANCH", args, conditional: fn };
    return { ...node, args };
  }
  if (node.type === "ARRAY") return { ...node, args: bindExpression(node.args, env) };
  if (node.left)
    return { ...node, left: bindExpression(node.left, env), right: bindExpression(node.right, env) };
  if (node.value?.type) return { ...node, value: bindExpression(node.value, env) };
  if (node.expression) return { ...node, expression: bindExpression(node.expression, env) };
  return node;
}

export function registerClosures(Plugin, api) {
  const defs = {};
  const register = (name, evaluate) => {
    defs[name] = { method: name, parameters: [api.any], repeatLastArgs: 1, vectorizationForbidden: true };
    Plugin.prototype[name] = function (ast, context) {
      return evaluate(ast, context, this, (node) => this.evaluateAst(node, context));
    };
  };
  register("ISOMITTED", ({ args }) =>
    args.length === 1 ? !!unwrapArgument(args[0])?.omitted : api.valueError());
  register("CWSBRANCH", ({ args, conditional }, ctx, plugin, evaluate) => {
    if (conditional === "IFS") return plugin.ifs({ args }, ctx);
    if (args.length !== 2 && args.length !== 3) return api.valueError();
    // Coerce the predicate exactly as the worksheet does. Evaluate only
    // the selected arm for a scalar condition, including recursive calls.
    const test = plugin.runFunction([args[0]], ctx, { parameters: [api.bool] }, value => value);
    if (test instanceof CellError) return test;
    const arm = i => args[i]?.procedureName === "LAMBDA" ? args[i] : evaluate(args[i]);
    if (!(test instanceof SimpleRangeValue)) return test ? arm(1) : args.length === 3 ? arm(2) : false;
    return branchResult(i => i === 0 ? test : arm(i), get => {
      const condition = get(0);
      if (condition instanceof CellError) return condition;
      return condition ? get(1) : args.length === 3 ? get(2) : false;
    });
  });
  Plugin.prototype.lexicalResult = function (node, ctx, mode) {
    if (node.procedureName === "LET") return this.letFunction(node, ctx, mode);
    const { args, closure } = node;
    if (!closure && args[1]?.procedureName !== "LAMBDA") return api.valueError();
    const lambda = closure ?? { ...args[1], self: key(args[0].value) };
    const values = argumentsForCall(closure ? args : args.slice(2), ctx, this);
    return api.webSheetFormulaApplyLambda(lambda, values, ctx, this, mode);
  };
  for (const fn of ["CWSAPPLY", "CWSINVOKE"])
    register(fn, (node, ctx, plugin) => plugin.lexicalResult(node, ctx, "return"));
  return defs;
}
