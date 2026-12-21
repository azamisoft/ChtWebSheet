import { acceptsArguments } from "./lexical.js";
import { groupedMatrix } from "./grouping.js";

// A bare function name in these argument positions is a reducer, not a
// defined name. Evaluating it as a range first would produce #NAME?.
function operation(node, plugin, context, api) {
  if (node?.type === "NAMED_EXPRESSION") return node.expressionName.replace(/^_(?:xlfn|xleta)\./i, "");
  if (node?.procedureName === "CWSNAMED") node = { ...node.args[1], self: node.args[0].value };
  const lambda = api.webSheetFormulaLambdaSpec(node);
  if (lambda) {
    const binary = acceptsArguments(lambda, 2);
    if (!binary && !acceptsArguments(lambda, 1)) return null;
    return {
      binary,
      label: "LAMBDA",
      applyGroup(values, base) {
        const inputs = (binary ? [values, base] : [values]).map((a) => api.range(a.map((v) => [v])));
        const value = api.webSheetFormulaApplyLambda(node, inputs, context, plugin);
        return value?.data ? api.valueError() : value;
      },
    };
  }
  if (node?.type === "STRING") return node.value;
  return null;
}

export function evaluateGroup(plugin, ast, context, api, pivot) {
  const args = ast.args,
    pos = pivot ? 3 : 2;
  const invalid = api.valueError();
  if (args.length < pos + 1 || args.length > (pivot ? 11 : 8)) return invalid;
  const input = (i) => {
    const a = args[i];
    if (!a || a.type === "EMPTY") return undefined;
    const v = plugin.evaluateAst(a, context);
    return v?.data ?? [[v]];
  };
  const number = (i) => {
    const arr = input(i);
    return arr == null ? undefined : arr.length === 1 && arr[0].length === 1 ? arr[0][0] : NaN;
  };
  const fn = args[pos];
  let nodes = [[fn]];
  if (fn.type === "ARRAY") nodes = fn.args;
  const flatten = (node) => (node?.procedureName === fn.procedureName ? node.args.flatMap(flatten) : [node]);
  if (fn.procedureName === "HSTACK") nodes = [flatten(fn)];
  if (fn.procedureName === "VSTACK") nodes = flatten(fn).map((x) => [x]);
  if (nodes.length > 1 && nodes.some((row) => row.length !== 1)) return invalid;
  const ops = nodes.flat().map((node) => operation(node, plugin, context, api));
  if (ops.some((x) => !x)) return invalid;
  const sort = (i) => {
    const matrix = input(i);
    if (matrix?.length > 1 && matrix[0].length !== 1) return NaN;
    return matrix;
  };
  return groupedMatrix(
    {
      rows: input(0),
      columns: pivot ? input(1) : undefined,
      values: input(pos - 1),
      operation: ops,
      vertical: nodes.length > 1,
      headers: number(pos + 1),
      rowDepth: number(pos + 2),
      rowSort: sort(pos + 3),
      ...(pivot
        ? { colDepth: number(7), colSort: sort(8), filter: input(9), relative: number(10) }
        : { filter: input(6), relationship: number(7) }),
    },
    invalid,
  );
}
