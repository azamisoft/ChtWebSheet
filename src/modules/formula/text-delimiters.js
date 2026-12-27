import { validArraySize } from "./array-context.js";
import { CellError, ErrorType, SimpleRangeValue } from "hyperformula";
import { calculationError } from "./excel-values.js";
import { scalarText } from "./text-results.js";

const invalid = () => new CellError(ErrorType.VALUE);
const missing = () => new CellError(ErrorType.NA);
const reverse = (s) => Array.from(s).reverse().join("");
const scalar = (v) => (v instanceof SimpleRangeValue ? v.data[0]?.[0] : v);

// A missing axis is different from a supplied empty delimiter. Preserve
// errors in ranges and array constants, including a later failing entry.
function delimiters(value, split) {
  if (value === undefined) return [];
  const items =
    value instanceof SimpleRangeValue
      ? value.valuesFromTopLeftCorner()
      : Array.isArray(value)
        ? value.flat()
        : [value];
  const result = new Set();
  for (const item of items) {
    const token = scalarText(item);
    if (token instanceof CellError) return token;
    if (split && !token) return invalid();
    result.add(token);
  }
  return [...result];
}

function flag(value, boolean = false) {
  const arg = scalar(value);
  if (arg instanceof CellError) return arg;
  if (arg == null || typeof arg === "symbol") return false;
  if (boolean && typeof arg === "string" && /^(true|false)$/i.test(arg.trim()))
    return /^true$/i.test(arg.trim());
  const n = Number(arg.val ?? arg);
  return Number.isFinite(n) ? n !== 0 : invalid();
}

// Literal delimiters only. Match on the original text so case folding
// cannot move the returned offsets (e.g. an expanded uppercase dotted I).
function pattern(items, insensitive, backwards = false) {
  const alternatives = items
    .map((item) => (backwards ? reverse(item) : item))
    .sort((a, b) => b.length - a.length)
    .map((item) => item.replace(/[.*+?^$()|[\]\\{}]/g, "\\$&"));
  return new RegExp(alternatives.join("|"), insensitive ? "giu" : "gu");
}

export function textPartFormulaValue(
  text,
  delimiter,
  instanceNum = 1,
  matchMode = 0,
  matchEnd = false,
  fallback = missing(),
  after = false,
) {
  return extract(text, delimiters(delimiter, false), instanceNum, matchMode, matchEnd, fallback, after);
}

// The delimiter argument consumes the whole list. Only the input and
// search options broadcast, independently along the two worksheet axes.
export function textPartResult(args, after, coerce, fallback) {
  const items = delimiters(args[1], false);
  let height = 1,
    width = 1;
  for (const i of [0, 2, 3, 4]) {
    const arg = args[i];
    if (arg instanceof SimpleRangeValue) {
      height = Math.max(height, arg.height());
      width = Math.max(width, arg.width());
    }
  }
  if (!validArraySize(height, width)) return new CellError(ErrorType.SPILL);
  const at = (v, row, col) =>
    v instanceof SimpleRangeValue
      ? (v.data[v.height() === 1 ? 0 : row]?.[v.width() === 1 ? 0 : col] ?? missing())
      : v;
  const find = matcher(items);
  const notFound = Symbol();
  let alternative;
  function element(row, col) {
    const value = at(args[0], row, col);
    if (value instanceof CellError) return value;
    if (items instanceof CellError) return items;
    const options = [];
    for (let i = 2; i < args.length; i++) {
      const item = at(args[i], row, col);
      if (item instanceof CellError) return item;
      const option = coerce(item, i);
      if (option === undefined) return invalid();
      if (option instanceof CellError) return option;
      options.push(option);
    }
    const result = extract(value, items, options[0], options[1], options[2], notFound, after, find);
    if (result !== notFound) return result;
    if (!fallback) return missing();
    // Evaluate once on demand. A fallback error must not contaminate hits.
    alternative ??= fallback();
    return height === 1 && width === 1 ? alternative : at(alternative, row, col);
  }
  if (height === 1 && width === 1) return element(0, 0);
  return SimpleRangeValue.onlyValues(
    Array.from({ length: height }, (_, r) => Array.from({ length: width }, (_, c) => element(r, c))),
  );
}

// One compiled expression per direction and case mode, local to this call.
function matcher(items) {
  const compiled = [];
  return (insensitive, backwards) => {
    const key = Number(insensitive) + (backwards ? 2 : 0);
    const regex = (compiled[key] ??= pattern(items, insensitive, backwards));
    regex.lastIndex = 0;
    return regex;
  };
}

function extract(
  text,
  items,
  instanceNum = 1,
  matchMode = 0,
  matchEnd = false,
  fallback,
  after,
  find = matcher(items),
) {
  const source = scalarText(text);
  if (source instanceof CellError) return source;
  if (items instanceof CellError) return items;
  if (instanceNum instanceof CellError) return instanceNum;
  const instance = Math.trunc(Number(instanceNum));
  const insensitive = flag(matchMode),
    boundary = flag(matchEnd, true);
  if (insensitive instanceof CellError) return insensitive;
  if (boundary instanceof CellError) return boundary;
  if (!source.length) return "";
  if (!instance || instance > source.length) return invalid();
  if (items.includes("")) return after === (instance > 0) ? source : "";
  if (!items.length) return fallback;
  const backwards = instance < 0;
  const input = backwards ? reverse(source) : source;
  const regex = find(insensitive, backwards);
  let remaining = Math.abs(instance);
  for (let hit; (hit = regex.exec(input)); ) {
    if (--remaining) continue;
    const start = backwards ? input.length - regex.lastIndex : hit.index;
    return after ? source.slice(start + hit[0].length) : source.slice(0, start);
  }
  // Only after exhausting real delimiters can the end of the scan
  // count as one additional match. A reverse scan ends at offset zero.
  if (boundary && remaining === 1) return after === backwards ? source : "";
  return fallback;
}

export function textSplitFormulaMatrix(
  text,
  colDelimiter,
  rowDelimiter,
  ignoreEmpty = false,
  matchMode = 0,
  padWith = missing(),
) {
  if (text instanceof CellError) return [[text]];
  const columns = delimiters(colDelimiter, true),
    lines = delimiters(rowDelimiter, true);
  const skip = flag(ignoreEmpty, true),
    insensitive = flag(matchMode);
  for (const arg of [columns, lines, skip, insensitive]) if (arg instanceof CellError) return [[arg]];
  if (!columns.length && !lines.length) return [[invalid()]];
  const line = lines.length ? pattern(lines, insensitive) : undefined;
  const separator = columns.length ? pattern(columns, insensitive) : undefined;
  // Excel cannot nest a separate spill inside each array element. Keep
  // the input axes and take the first retained field of each record.
  // Validate bounds before forcing a lazy range to materialize.
  const range = text instanceof SimpleRangeValue;
  if (range || Array.isArray(text)) {
    const h = range ? text.height() : text.length;
    const w = range ? text.width() : text[0]?.length;
    if (!validArraySize(h, w)) return [[new CellError(ErrorType.SPILL)]];
    const first = (value) => {
      const source = scalarText(value);
      if (source instanceof CellError) return source;
      if (!source) return calculationError();
      for (const fields of splitRows(source, line, separator, skip, true)) return fields[0];
      return calculationError();
    };
    return (range ? text.data : text).map((row) => row.map(first));
  }
  const source = scalarText(text);
  if (!source) return [[calculationError()]];
  const rows = [];
  let width = 0;
  for (const cells of splitRows(source, line, separator, skip, false)) {
    width = Math.max(width, cells.length);
    rows.push(cells);
  }
  if (!rows.length) return [[calculationError()]];
  if (!validArraySize(rows.length, width)) return [[new CellError(ErrorType.SPILL)]];
  // Pad only after removing empty records. An error used as padding
  // belongs only to the missing cells of a ragged result.
  const fill = scalar(padWith);
  for (const row of rows) while (row.length < width) row.push(fill);
  return rows;
}

// Row separators take precedence over field separators. When blanks
// are ignored even the first usable field can occur on a later line.
function* splitRows(text, line, separator, skip, firstOnly) {
  const limit = firstOnly && !skip ? 1 : undefined;
  const parts = line ? text.split(line, limit) : [text];
  for (const part of parts) {
    const fields = separator ? part.split(separator, limit) : [part];
    const cells = skip ? fields.filter((x) => x.length) : fields;
    if (cells.length) yield cells;
  }
}
