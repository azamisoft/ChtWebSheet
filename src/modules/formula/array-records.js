import { CellError, EmptyValue, ErrorType } from "hyperformula";
import { calculationError, compareLookup, errorCode } from "./excel-values.js";

const invalid = () => new CellError(ErrorType.VALUE);
const blank = (value) => value === EmptyValue || value == null;
const positions = (data, byCol) => Array.from({ length: byCol ? data[0].length : data.length }, (_, i) => i);
const select = (data, indices, byCol) =>
  byCol ? data.map((row) => indices.map((i) => row[i])) : indices.map((i) => data[i]);

// A bad include value cannot silently exclude one record. Validate the
// whole vector before selecting values or evaluating the empty branch.
export function includeFlag(value) {
  if (value instanceof CellError) return value;
  if (blank(value)) return false;
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  return invalid();
}

export function filterFormulaMatrix(data, include, ifEmpty) {
  const byRow = include.length === data.length && include[0]?.length === 1;
  const byCol = !byRow && include.length === 1 && include[0].length === data[0]?.length;
  if (!byRow && !byCol) return [[invalid()]];
  const kept = [];
  for (let i = 0; i < (byRow ? include.length : include[0].length); i++) {
    const flag = includeFlag(byRow ? include[i][0] : include[0][i]);
    if (flag instanceof CellError) return [[flag]];
    if (flag) kept.push(i);
  }
  if (kept.length) return select(data, kept, byCol);
  return [[ifEmpty === undefined ? calculationError() : ifEmpty]];
}

// No separator can safely delimit arbitrary Excel text. Encode record
// boundaries and distinguish Excel errors even where the engine shares
// an internal error type (e.g. #VALUE! and #CALC!).
function keyPart(value) {
  if (value instanceof CellError) return ["error", errorCode(value) ?? value.type];
  if (blank(value)) return null;
  return typeof value === "string" ? value.toLowerCase() : value;
}

export function uniqueFormulaMatrix(data, byCol = false, exactlyOnce = false) {
  if (!data[0]?.length) return [[calculationError()]];
  const seen = new Map();
  for (const i of positions(data, byCol)) {
    const parts = byCol ? data.map((row) => keyPart(row[i])) : data[i].map(keyPart);
    const key = JSON.stringify(parts);
    if (!seen.has(key)) seen.set(key, i);
    else if (exactlyOnce) seen.set(key, -1);
  }
  const kept = [...seen.values()].filter((i) => i >= 0);
  return kept.length ? select(data, kept, byCol) : [[calculationError()]];
}

function compareKey(a, b, direction) {
  // A true blank sorts last in both directions. Empty text is a string.
  if (blank(a) || blank(b)) return Number(blank(a)) - Number(blank(b));
  if (a instanceof CellError || b instanceof CellError)
    return direction * (Number(a instanceof CellError) - Number(b instanceof CellError));
  return direction * compareLookup(a, b);
}

function ordered(data, byCol, keys) {
  const indices = positions(data, byCol);
  indices.sort((a, b) => {
    for (const { read, direction } of keys) {
      const diff = compareKey(read(a), read(b), direction);
      if (diff) return diff;
    }
    return a - b;
  });
  return select(data, indices, byCol);
}

function vector(matrix) {
  if (matrix.length === 1) return matrix[0];
  if (matrix[0]?.length === 1) return matrix.map((row) => row[0]);
  return null;
}

function integer(value) {
  if (value instanceof CellError) return value;
  if (blank(value)) return invalid();
  const n = Number(value);
  return Number.isInteger(n) ? n : invalid();
}

export function sortFormulaMatrix(data, indexes = [[1]], orders = [[1]], byCol = false) {
  const fields = vector(indexes),
    directions = vector(orders);
  if (!fields?.length || !directions || (directions.length !== 1 && directions.length !== fields.length))
    return [[invalid()]];
  if (!data[0]?.length) return [[invalid()]];
  const limit = byCol ? data.length : data[0].length;
  const keys = [],
    seen = new Set();
  for (const [i, field] of fields.entries()) {
    const index = integer(field);
    const direction = integer(directions.length === 1 ? directions[0] : directions[i]);
    if (index instanceof CellError) return [[index]];
    if (direction instanceof CellError) return [[direction]];
    if (index < 1 || index > limit || Math.abs(direction) !== 1) return [[invalid()]];
    // A repeated field can never break a tie. Do not materialize a
    // column copy for every occurrence of a computed field index.
    if (seen.has(index)) continue;
    seen.add(index);
    keys.push({ read: byCol ? (i) => data[index - 1][i] : (i) => data[i][index - 1], direction });
  }
  return ordered(data, byCol, keys);
}

export function sortByFormulaMatrix(data, descriptors) {
  if (!descriptors.length || !data[0]?.length) return [[invalid()]];
  const keys = [];
  let byCol;
  for (const { data: matrix, order = 1 } of descriptors) {
    const vertical = matrix[0]?.length === 1 && matrix.length === data.length;
    const horizontal = !vertical && matrix.length === 1 && matrix[0].length === data[0].length;
    if ((!vertical && !horizontal) || (byCol !== undefined && byCol !== horizontal)) return [[invalid()]];
    const direction = integer(order);
    if (direction instanceof CellError) return [[direction]];
    if (Math.abs(direction) !== 1) return [[invalid()]];
    byCol = horizontal;
    keys.push({ read: horizontal ? (i) => matrix[0][i] : (i) => matrix[i][0], direction });
  }
  return ordered(data, byCol, keys);
}
