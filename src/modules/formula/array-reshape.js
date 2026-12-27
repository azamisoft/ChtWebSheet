import { CellError, ErrorType } from "hyperformula";
import { validArraySize } from "./array-context.js";
import { calculationError } from "./excel-values.js";

// Work out both the source offset and the output extent before allocating.
// A missing axis keeps the original extent. An explicit zero is a count.
function axis(size, count, drop) {
  if (count === undefined) return [0, size];
  const n = Math.min(size, Math.abs(count));
  if (drop) return [count > 0 ? n : 0, size - n];
  return [count < 0 ? size - n : 0, n];
}

export function reshapeDimensions(name, height, width, rows, columns) {
  let top = 0,
    left = 0;
  if (name === "WRAPROWS" || name === "WRAPCOLS") {
    if (height > 1 && width > 1) return new CellError(ErrorType.VALUE);
    if (!(rows >= 1)) return new CellError(ErrorType.NUM);
    const length = height * width;
    const count = Math.min(length, rows);
    const groups = Math.ceil(length / count);
    [height, width] = name === "WRAPROWS" ? [groups, count] : [count, groups];
  } else if (name === "EXPAND") {
    if ((rows !== undefined && rows < height) || (columns !== undefined && columns < width))
      return new CellError(ErrorType.VALUE);
    height = rows ?? height;
    width = columns ?? width;
  } else {
    [top, height] = axis(height, rows, name === "DROP");
    [left, width] = axis(width, columns, name === "DROP");
    if (!height || !width) return calculationError();
  }
  if (!validArraySize(height, width)) return new CellError(ErrorType.NUM);
  return { height, width, top, left };
}

// Both the live graph and the fallback evaluator pass in typed cells.
// Errors in the source and the padding belong to their individual cells.
// Errors in a dimension prevent the entire operation.
export function reshapeArray(name, data, args, toNumber) {
  const wrap = name === "WRAPROWS" || name === "WRAPCOLS";
  const dimensions = wrap ? 1 : 2;
  if (!args.length || args.length > (name === "EXPAND" ? 3 : 2)) return new CellError(ErrorType.VALUE);
  const counts = [];
  for (const arg of args.slice(0, dimensions)) {
    if (arg === undefined) {
      counts.push(undefined);
      continue;
    }
    const number = typeof arg === "symbol" || arg === null ? 0 : toNumber(arg);
    if (number instanceof CellError) return number;
    if (!Number.isFinite(number)) return new CellError(ErrorType.VALUE);
    counts.push(Math.trunc(number));
  }
  if (!data[0]?.length) return calculationError();
  const shape = reshapeDimensions(name, data.length, data[0].length, ...counts);
  if (shape instanceof CellError) return shape;
  const { height, width, top, left } = shape;
  const pad = args[dimensions] === undefined ? new CellError(ErrorType.NA) : args[dimensions];
  return Array.from({ length: height }, (_, r) =>
    Array.from({ length: width }, (_, c) => {
      if (!wrap) return data[top + r]?.[left + c] ?? pad;
      const i = name === "WRAPROWS" ? r * width + c : c * height + r;
      return (data.length === 1 ? data[0][i] : data[i]?.[0]) ?? pad;
    }),
  );
}
