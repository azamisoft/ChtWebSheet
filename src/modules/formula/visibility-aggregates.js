import { unwrapArgument } from "./excel-values.js";
import { CellError, ErrorType, SimpleRangeValue } from "hyperformula";
import { visibilityVersion } from "../data/row-visibility.js";

// Visibility is not an input to HyperFormula's dependency graph. Only engines
// that have evaluated a visibility-dependent reference need invalidation.
const revisions = new WeakMap();
export function syncVisibility(state, rebuild) {
  const model = state.model;
  if (!model || !state.hf || !revisions.has(model) || revisions.get(model) === visibilityVersion()) return;
  revisions.delete(model);
  state.hf = rebuild(model);
}

export function referenceAggregate(plugin, ast, context, model, subtotal, aggregate, raw) {
  const offset = subtotal ? 1 : 2;
  if (ast.args.length <= offset) return new CellError(ErrorType.NA);
  const args = ast.args.map((a) => plugin.evaluateAst(a, context));
  const scalar = (v) => (v instanceof SimpleRangeValue ? v.data[0]?.[0] : v);
  for (const v of args.slice(0, offset)) if (scalar(v) instanceof CellError) return scalar(v);
  const value = Math.trunc(Number(raw(scalar(args[0]))));
  const code = subtotal && value > 100 ? value - 100 : value;
  const option = subtotal ? (value > 100 ? 1 : 0) : Math.trunc(Number(raw(scalar(args[1]))));
  if (subtotal && (code < 1 || code > 11)) return new CellError(ErrorType.VALUE);
  const skipNested = subtotal || option < 4;
  const skipHidden = [1, 3, 5, 7].includes(option);
  const ignoreErrors = [2, 3, 6, 7].includes(option);
  const inputs = [];
  for (let i = offset; i < args.length; ++i) {
    const node = unwrapArgument(ast.args[i]);
    const v = args[i];
    const range = v instanceof SimpleRangeValue;
    const start = range
      ? v.range?.start
      : node?.type === "CELL_REFERENCE"
        ? node.reference.toSimpleCellAddress(context.formulaAddress)
        : null;
    if (!start || (code >= 14 && i > offset)) {
      inputs.push(code >= 14 && i > offset ? raw(scalar(v)) : v);
      continue;
    }
    const name = plugin.dependencyGraph.sheetMapping.getSheetName(start.sheet);
    const sheet = model?.sheets?.find((s) => s.name === name);
    if (sheet && (subtotal || skipHidden) && !revisions.has(model)) revisions.set(model, visibilityVersion());
    const data = range ? v.data : [[v]];
    const values = [];
    for (let y = 0; y < data.length; y++) {
      const row = sheet?.rows?.[start.row + y];
      if ((skipHidden && row?.hidden) || (subtotal && row?.filterHidden)) continue;
      for (let x = 0; x < data[y].length; x++) {
        const formula = skipNested && sheet?.cells[start.row + y + 1 + ":" + (start.col + x + 1)]?.formula;
        if (formula && /\b(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(formula.replace(/"(?:[^"]|"")*"/g, "")))
          continue;
        const n = raw(data[y][x]);
        if (n instanceof CellError && (ignoreErrors || code === 2)) continue;
        if (code === 3) {
          if (typeof n !== "symbol" && n != null) values.push(1);
        } else if (typeof n === "number" || n instanceof CellError) values.push(n);
      }
    }
    inputs.push(values);
  }
  return aggregate(code, option, inputs);
}
