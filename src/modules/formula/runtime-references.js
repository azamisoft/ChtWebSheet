import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";

const badRef = () => new CellError(ErrorType.REF);

export function originOf(node, context) {
  const address = node?.reference || node?.start;
  return address?.toSimpleCellAddress?.(context.formulaAddress);
}

// Coordinates in the evaluator are zero-based. Reading the model here
// would use the previous edit and dates in the display epoch.
export function graphRectangle(plugin, context, start, height, width, shape) {
  if (shape) {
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
  const origin = context.formulaAddress;
  if (
    origin.sheet === start.sheet &&
    origin.row >= start.row &&
    origin.row < start.row + height &&
    origin.col >= start.col &&
    origin.col < start.col + width
  )
    return new CellError(ErrorType.CYCLE);
  const graph = plugin.dependencyGraph;
  const data = [];
  for (let i = 0; i < height; i++) {
    const values = [];
    for (let j = 0; j < width; j++) {
      values.push(graph.getCellValue({ sheet: start.sheet, row: start.row + i, col: start.col + j }));
    }
    data.push(values);
  }
  if (!shape && height === 1 && width === 1) return data[0][0] === EmptyValue ? 0 : data[0][0];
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
