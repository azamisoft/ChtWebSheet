import { unwrapArgument } from "./excel-values.js";
import { observeReference, referenceOwner } from "./calculation-state.js";
import { CellError, ErrorType, SimpleRangeValue } from "hyperformula";

const badRef = () => new CellError(ErrorType.REF);

export function originOf(node, context) {
  const address = node?.reference || node?.start;
  return address?.toSimpleCellAddress?.(context.formulaAddress);
}

// Coordinates in the evaluator are zero-based. Reading the model here
// would use the previous edit and dates in the display epoch.
export function graphRectangle(plugin, context, start, height, width, shape) {
  if (shape && shape !== "address") {
    height = shape.height();
    width = shape.width();
  }
  if (
    !start ||
    !(start.row >= 0 && start.col >= 0 && height > 0 && width > 0) ||
    start.row + height > 1048576 ||
    start.col + width > 16384
  )
    return badRef();
  if (shape === "address") return start;
  const origin = referenceOwner(plugin.dependencyGraph, context.formulaAddress);
  if (
    origin.sheet === start.sheet &&
    origin.row >= start.row &&
    origin.row < start.row + height &&
    origin.col >= start.col &&
    origin.col < start.col + width
  )
    return new CellError(ErrorType.CYCLE);
  const graph = plugin.dependencyGraph;
  observeReference(graph, origin, start, height, width);
  const data = [];
  for (let i = 0; i < height; i++) {
    const values = [];
    for (let j = 0; j < width; j++) {
      const address = { sheet: start.sheet, row: start.row + i, col: start.col + j };
      // During discovery, a later formula may not have been evaluated yet.
      // Never consume its workbook cache. The new edge schedules a fresh read.
      if (graph.getCell(address)?.isComputed?.() === false) return badRef();
      values.push(graph.getCellValue(address));
    }
    data.push(values);
  }
  if (!shape && height === 1 && width === 1) return data[0][0];
  return SimpleRangeValue.onlyValues(data);
}

export function selectedReference(plugin, ast, context, shape) {
  const name = ast.procedureName;
  return plugin.runFunction(ast.args, context, plugin.metadata(name), (source, row, col, h, w) => {
    const base = source.range?.start || originOf(ast.args[0], context);
    if (!base) return badRef();
    let i = Math.trunc(row),
      j = Math.trunc(col ?? 0);
    let height = source.height(),
      width = source.width();
    if (name === "CWSOFFSET") {
      height = Math.trunc(h ?? height);
      width = Math.trunc(w ?? width);
    } else {
      if (col == null) {
        if (height === 1 && width > 1) [i, j] = [1, i];
        else j = 1;
      }
      if (i < 0 || j < 0 || i > height || j > width) return badRef();
      // A zero selector retains the corresponding axis.
      if (i) {
        height = 1;
        i--;
      }
      if (j) {
        width = 1;
        j--;
      }
    }
    return graphRectangle(
      plugin,
      context,
      { sheet: base.sheet, row: base.row + i, col: base.col + j },
      height,
      width,
      shape,
    );
  });
}

export function referencePosition(plugin, node, context) {
  node = unwrapArgument(node);
  if (node?.procedureName === "INDIRECT") return plugin.indirect(node, context, "address");
  if (["CWSINDEX", "CWSOFFSET"].includes(node?.procedureName))
    return selectedReference(plugin, node, context, "address");
  return originOf(node, context);
}
export function betweenReferences(plugin, ast, context) {
  const [a, b] = ast.args.map((node) => referencePosition(plugin, node, context));
  if (!a || !b || a instanceof CellError || b instanceof CellError || a.sheet !== b.sheet) return badRef();
  const start = { sheet: a.sheet, row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) };
  return graphRectangle(plugin, context, start, Math.abs(a.row - b.row) + 1, Math.abs(a.col - b.col) + 1);
}
