import { CellError, ErrorType, FunctionArgumentType, SimpleRangeValue } from "hyperformula";
import { referencePosition } from "./runtime-references.js";
import { validArraySize } from "./array-context.js";

// Repeat singleton axes only. A missing position in a multi-cell argument
// is an error, not an omitted criterion or a match against a blank cell.
function at(value, row, col) {
  if (!(value instanceof SimpleRangeValue)) return value;
  return value.data[value.height() === 1 ? 0 : row]?.[value.width() === 1 ? 0 : col] ?? new CellError(ErrorType.NA);
}

// Preserve whole data ranges, including sparse axes and computed anchors.
// Only parameters declared as scalar criteria determine the output grid.
export function conditionalResult(plugin, nodes, state, name, compute) {
  const meta = plugin.metadata(name);
  const params = plugin.buildMetadataForEachArgumentValue(nodes.length, meta);
  if (!plugin.isNumberOfArgumentValuesValid(params, nodes.length)) return new CellError(ErrorType.NA);
  const args = plugin.evaluateArguments(nodes, state, meta);
  const flags = args.map(([, ignore]) => ignore);
  const values = args.map(([value], i) => {
    // An error in a one-cell range is data. An error in a criterion or
    // a failed address calculation must still propagate to the caller.
    if (value instanceof CellError && params[i].argumentType !== FunctionArgumentType.SCALAR) {
      const at = referencePosition(plugin, nodes[i], state);
      if (at && !(at instanceof CellError)) return SimpleRangeValue.onlyValues([[value]]);
    }
    return value;
  });
  if (!state.arraysFlag)
    return plugin.calculateSingleCellOfResultArray(state, values, params, flags, compute, meta.returnNumberType);
  const criteria = values.map((value, i) =>
    params[i].argumentType === FunctionArgumentType.SCALAR && value instanceof SimpleRangeValue);
  const [height, width] = plugin.calculateSizeOfVectorizedResultArray(values, params);
  if (!validArraySize(height, width)) return new CellError(ErrorType.SPILL);
  function element(row, col) {
    const inputs = values.map((v, i) => criteria[i] ? at(v, row, col) : v);
    return plugin.calculateSingleCellOfResultArray(state, inputs, params, flags, compute, meta.returnNumberType);
  }
  if (height === 1 && width === 1) return element(0, 0);
  return SimpleRangeValue.onlyValues(
    Array.from({ length: height }, (_, r) => Array.from({ length: width }, (_, c) => element(r, c))),
  );
}

// HF unwraps a one-cell grid before a parent expression sees it. Record
// which operands participated in this evaluation so the spill owner can
// recover the shape without evaluating a selector or fallback twice.
const branchReads = new WeakMap();
export function traceBranches(context, reads, evaluate) {
  const key = context.formulaAddress;
  const outer = branchReads.get(key);
  branchReads.set(key, reads);
  try {
    return evaluate();
  } finally {
    if (outer) branchReads.set(key, outer);
    else branchReads.delete(key);
  }
}

// A selected result or later predicate can add a second axis to IFS or
// SWITCH. Discover it on demand, without evaluating unused branches.
// Each argument is evaluated at most once. Widen earlier rows only when
// a later row selected a previously unseen, wider branch.
// A scalar decision can forward the selected operand as a reference.
// An array of decisions is a new value grid, even when all positions
// happen to select the same operand.
export function branchResult(context, args, evaluate, choose, select, mode) {
  const reads = branchReads.get(context.formulaAddress);
  const active = reads && new Set();
  reads?.set(args, active);
  const cache = new Map();
  const rows = [];
  let height = 1, width = 1;
  function element(row, col) {
    const get = i => {
      if (!cache.has(i)) {
        active?.add(args[i]);
        const value = evaluate(i);
        if (value instanceof SimpleRangeValue) {
          height = Math.max(height, value.height());
          width = Math.max(width, value.width());
          if (!validArraySize(height, width)) return new CellError(ErrorType.SPILL);
        }
        cache.set(i, value);
      }
      return at(cache.get(i), row, col);
    };
    return choose(get, i => {
      if (height > 1 || width > 1) return get(i);
      active?.add(args[i]);
      return select(i);
    });
  }
  do {
    for (let r = 0; r < height; r++) {
      const row = rows[r] ??= [];
      while (row.length < width) {
        const value = element(r, row.length);
        if (mode === "address" && (height > 1 || width > 1)) return undefined;
        if (!validArraySize(height, width)) return new CellError(ErrorType.SPILL);
        row.push(value);
      }
    }
  } while (rows.some(row => row.length < width));
  return height === 1 && width === 1 ? rows[0][0] : SimpleRangeValue.onlyValues(rows);
}
