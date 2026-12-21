import { CellError, ErrorType, SimpleRangeValue } from "hyperformula";
import { validArraySize } from "./array-context.js";
import { calculationError } from "./excel-values.js";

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
  register("CWSBRANCH", ({ args, conditional }, ctx, plugin, evaluate) => {
    if (conditional === "IF" && ![2, 3].includes(args.length)) return api.valueError();
    for (let i = 0; i + 1 < args.length; i += 2) {
      const test = evaluate(args[i]);
      if (test?.type) return test;
      if (test?.data)
        return plugin.evaluateAst({ type: "FUNCTION_CALL", procedureName: conditional, args }, ctx);
      if (test) return evaluate(args[i + 1]);
      if (conditional === "IF") return args.length === 3 ? evaluate(args[2]) : false;
    }
    return api.notFound();
  });
  register("CWSAPPLY", ({ args, closure }, ctx, plugin, evaluate) =>
    api.webSheetFormulaApplyLambda(closure, args.map(evaluate), ctx, plugin),
  );
  register("CWSINVOKE", ({ args }, ctx, plugin, evaluate) => {
    if (args[1]?.procedureName !== "LAMBDA") return api.valueError();
    const lambda = { ...args[1], self: key(args[0].value) };
    return api.webSheetFormulaApplyLambda(lambda, args.slice(2).map(evaluate), ctx, plugin);
  });
  return defs;
}
