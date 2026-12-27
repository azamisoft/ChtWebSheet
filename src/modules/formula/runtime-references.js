import { isExternalSheet, externalRectangle } from "../workbook/excel-external-links.js";
import { validArraySize } from "./array-context.js";
import { indexWindow, lexicalCall, referenceProducer } from "./reference-compiler.js";
import { unwrapArgument } from "./excel-values.js";
import { observeReference, referenceOwner } from "./calculation-state.js";
import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";

const badRef = () => new CellError(ErrorType.REF);

export function originOf(node, context) {
  const address = node?.reference || node?.start;
  return address?.toSimpleCellAddress?.(context.formulaAddress);
}

// Coordinates in the evaluator are zero-based. Reading the model here
// would use the previous edit and dates in the display epoch.
export function graphRectangle(plugin, context, start, height, width, shape, axis) {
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
  if (shape === "address") {
    const position = { ...start, height, width };
    if (height === 1048576 || width === 16384) {
      position.axis = {
        start,
        height: () => height === 1048576 ? Infinity : height,
        width: () => width === 16384 ? Infinity : width,
      };
    }
    return position;
  }
  if (isExternalSheet(start.sheet)) return externalRectangle(start, height, width, !!shape);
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
  // A whole axis must remain open to future edits. Ask the evaluator
  // for its lazy range instead of allocating a million empty cells.
  if (height === 1048576 || width === 16384) {
    const columns = height === 1048576;
    const sheet = start.sheet;
    const endpoint = offset => columns
      ? { sheet, toSimpleColumnAddress: () => ({ sheet, col: start.col + offset }) }
      : { sheet, toSimpleRowAddress: () => ({ sheet, row: start.row + offset }) };
    // A dynamically discovered axis may contain precedents that have not
    // run yet. Wait for settleReferences to install the edge before the
    // interpreter tries to read a lazy range. Never enumerate the full axis.
    const bound = observeReference(graph, origin, start, columns ? Infinity : height, columns ? width : Infinity);
    if (!bound && graph.getCell(origin)?.isComputed?.() === false) return badRef();
    return plugin.interpreter.evaluateAstWithoutPostprocessing({
      type: columns ? "COLUMN_RANGE" : "ROW_RANGE",
      start: endpoint(0), end: endpoint((columns ? width : height) - 1),
    }, context);
  }
  // Binding a distant cell such as B1048576 as a new graph vertex would
  // inflate every whole-column aggregate on a sparse sheet. The parent
  // axis already includes this cell, including any future writes to it.
  if (axis) observeReference(graph, origin, axis.start, axis.height(), axis.width());
  else observeReference(graph, origin, start, height, width);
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

// Area references are independent ASTs. Validate their sheets before
// selecting one, without reading the values in the other rectangles.
function areaPosition(plugin, ast, context) {
  const areas = [ast.args[0], ...ast.args.slice(4)].map(arg => referencePosition(plugin, arg, context));
  for (const area of areas) {
    if (area instanceof CellError) return area;
    if (!area || area.sheet !== areas[0].sheet) return new CellError(ErrorType.VALUE);
  }
  const number = plugin.metadata("CWSINDEX").parameters[1];
  return plugin.runFunction([ast.args[3]], context, { parameters: [number], vectorizationForbidden: true },
    n => areas[Math.trunc(n) - 1] ?? badRef());
}

// Only INDEX's selectors broadcast. Keep its source intact, including the
// address of an error cell. A scalar zero retains an entire axis, whereas
// each position of a selector array contributes just one value.
function selectIndex(plugin, ast, context, shape, height, width, read) {
  const number = plugin.metadata("CWSINDEX").parameters[1];
  const selectors = ast.args.slice(1, 3).map(node => plugin.evaluateAst(node, context));
  const ranges = selectors.filter(value => value instanceof SimpleRangeValue);
  const h = Math.max(1, ...ranges.map(value => value.height()));
  const w = Math.max(1, ...ranges.map(value => value.width()));
  const multiple = h > 1 || w > 1;
  if (multiple && shape === "address") return new CellError(ErrorType.VALUE);
  if (!validArraySize(h, w)) return new CellError(ErrorType.SPILL);
  const at = (value, i, j) => {
    if (value instanceof SimpleRangeValue)
      value = value.data[value.height() === 1 ? 0 : i]?.[value.width() === 1 ? 0 : j] ?? new CellError(ErrorType.NA);
    return plugin.coerceToType(value, number, context) ?? new CellError(ErrorType.VALUE);
  };
  function element(i, j) {
    const row = at(selectors[0], i, j);
    if (row instanceof CellError) return row;
    const col = selectors.length === 2 ? at(selectors[1], i, j) : undefined;
    if (col instanceof CellError) return col;
    const box = indexWindow(height, width, row, col);
    return box ? read(box, multiple) : badRef();
  }
  if (!multiple) return element(0, 0);
  return SimpleRangeValue.onlyValues(
    Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => element(i, j))),
  );
}

export function selectedReference(plugin, ast, context, shape) {
  const name = ast.procedureName;
  const index = name === "CWSINDEX";
  const grouped = index && ast.args.length >= 4;
  const root = unwrapArgument(ast.args[0]);
  // A source error cell still has an address. Resolve location before
  // evaluating its contents so OFFSET, ISREF and CELL see the same cell.
  let anchor = grouped ? areaPosition(plugin, ast, context) : referencePosition(plugin, root, context);
  if (anchor instanceof CellError) {
    // A value-only lookup (array result or scalar fallback) can be indexed
    // but has no address to expose to a reference consumer.
    if (!index || grouped || shape === "address" || anchor.type !== ErrorType.VALUE) return anchor;
    anchor = null;
  }
  if (!anchor && !index) {
    const value = root && plugin.evaluateAst(root, context);
    return value instanceof CellError ? value : new CellError(ErrorType.VALUE);
  }
  // INDEX can slice a computed value grid. It has no address, but that
  // does not make it a broken reference. An outer INDEX can still select
  // from its values. Actual address and bounds errors propagate above.
  if (!anchor && shape === "address") return undefined;
  const args = [anchor ? { type: "NUMBER", value: 0 } : root];
  let metadata = plugin.metadata(name);
  // Numeric argument coercion would intersect a selector with the formula
  // cell before we can see its dimensions. Coerce it per position instead.
  if (index) metadata = { ...metadata, parameters: [metadata.parameters[0]] };
  else args.push(...ast.args.slice(1, 5));
  return plugin.runFunction(args, context, metadata, (source, row, col, h, w) => {
    const height = anchor ? anchor.height ?? 1 : source.height();
    const width = anchor ? anchor.width ?? 1 : source.width();
    function read(box, singleValue) {
      if (!anchor) {
        if (singleValue) return source.data[box.row][box.col];
        const rows = source.data.slice(box.row, box.row + box.height);
        return SimpleRangeValue.onlyValues(rows.map(values => values.slice(box.col, box.col + box.width)));
      }
      const start = { sheet: anchor.sheet, row: anchor.row + box.row, col: anchor.col + box.col };
      if (singleValue) return graphRectangle(plugin, context, start, 1, 1, undefined, anchor.axis);
      return graphRectangle(plugin, context, start, box.height, box.width, shape, index && anchor.axis);
    }
    if (index) return selectIndex(plugin, ast, context, shape, height, width, read);
    return read({
      row: Math.trunc(row), col: Math.trunc(col),
      height: Math.trunc(h ?? height), width: Math.trunc(w ?? width),
    });
  });
}

export function computedPosition(node) {
  const base = unwrapArgument(node);
  return !!base?.boundPosition || referenceProducer(base?.procedureName) || lexicalCall(base?.procedureName);
}

export function referencePosition(plugin, node, context) {
  node = unwrapArgument(node);
  if (node?.boundPosition) return node.boundPosition;
  if (lexicalCall(node?.procedureName)) return plugin.lexicalResult(node, context, "address");
  if (node?.procedureName === "CWSEXTERNAL") return plugin.externalPosition(node);
  if (node?.procedureName === "CWSSPILL") return plugin.spillRange(node, context, "address");
  if (node?.procedureName === "XLOOKUP") return plugin.xlookup(node, context, "address");
  if (node?.procedureName === "CWSRANGE") return betweenReferences(plugin, node, context, "address");
  if (node?.procedureName === "INDIRECT") return plugin.indirect(node, context, "address");
  if (["CWSINDEX", "CWSOFFSET"].includes(node?.procedureName))
    return selectedReference(plugin, node, context, "address");
  if (node?.type === "COLUMN_RANGE" || node?.type === "ROW_RANGE") {
    const source = plugin.interpreter.evaluateAstWithoutPostprocessing(node, context);
    if (source instanceof CellError) return source;
    if (!source.range) return badRef();
    const { start, end } = source.range;
    return { ...start, axis: source.range, height: end.row === Infinity ? 1048576 : end.row - start.row + 1,
      width: end.col === Infinity ? 16384 : end.col - start.col + 1 };
  }
  const start = originOf(node, context);
  const end = node?.end?.toSimpleCellAddress?.(context.formulaAddress);
  if (!start || !end) return start;
  return {
    sheet: start.sheet, row: Math.min(start.row, end.row), col: Math.min(start.col, end.col),
    height: Math.abs(end.row - start.row) + 1, width: Math.abs(end.col - start.col) + 1,
  };
}

// @ intersects a one-dimensional reference with the formula's position.
// A calculated array has no sheet coordinates and selects its first item.
export function intersectValue(plugin, node, context) {
  const source = unwrapArgument(node);
  const position = referencePosition(plugin, source, context);
  const scalar = value => value === EmptyValue ? 0 : value;
  if (position && !(position instanceof CellError)) {
    const { sheet, row, col, height = 1, width = 1, axis } = position;
    const r = height === 1 ? row : context.formulaAddress.row;
    const c = width === 1 ? col : context.formulaAddress.col;
    if ((height > 1 && width > 1) || r < row || r >= row + height || c < col || c >= col + width)
      return new CellError(ErrorType.VALUE);
    return scalar(graphRectangle(plugin, context, { sheet, row: r, col: c }, 1, 1, undefined, axis));
  }
  // INDEX of a value array and XLOOKUP with a scalar fallback need not
  // produce a reference. Let their ordinary evaluators resolve those cases.
  if (position instanceof CellError && !["CWSINDEX", "XLOOKUP"].includes(source?.procedureName)) return position;
  const value = plugin.evaluateAst(node, context);
  return scalar(value instanceof SimpleRangeValue ? value.data[0][0] : value);
}

export function betweenReferences(plugin, ast, context, shape) {
  const [a, b] = ast.args.map((node) => referencePosition(plugin, node, context));
  if (a instanceof CellError) return a;
  if (b instanceof CellError) return b;
  if (!a || !b || a.sheet !== b.sheet) return badRef();
  const start = { sheet: a.sheet, row: Math.min(a.row, b.row), col: Math.min(a.col, b.col) };
  // Both endpoints can be entire rows or columns of a lookup result.
  // Enclose both rectangles even if the caller reverses their order.
  const height = Math.max(a.row + (a.height ?? 1), b.row + (b.height ?? 1)) - start.row;
  const width = Math.max(a.col + (a.width ?? 1), b.col + (b.width ?? 1)) - start.col;
  return graphRectangle(plugin, context, start, height, width, shape);
}
