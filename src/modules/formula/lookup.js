import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";
import { compareLookup } from "./excel-values.js";
import { wildcardPattern } from "./excel-text.js";

const missing = () => new CellError(ErrorType.NA);
const raw = (value) => (typeof value?.val === "number" ? value.val : value);
const lookupKey = (value) => (value === EmptyValue ? 0 : raw(value));

// Read just the requested row or column. A computed table (including a
// literal array) has data but no graph coordinates.
function vector(table, horizontal, offset = 0) {
  if (!(table instanceof SimpleRangeValue)) return { length: 1, at: () => table };
  const start = table.range?.start;
  const graph = table.dependencyGraph;
  return {
    length: horizontal ? table.width() : table.height(),
    at(i) {
      const row = horizontal ? offset : i;
      const col = horizontal ? i : offset;
      if (start && graph) {
        return graph.getCellValue({ sheet: start.sheet, row: start.row + row, col: start.col + col });
      }
      return table.data[row][col];
    },
  };
}

// Classic sorted lookups take the last qualifying position, including
// duplicates. Search within the key's type, keeping the original indices.
// Skip gaps in the sorted sequence (e.g. LOOKUP(2,1/(condition),results)).
function orderedIndex(key, source, descending = false) {
  let low = 0;
  let high = source.length - 1;
  let best = -1;
  while (low <= high) {
    const mid = low + Math.floor((high - low) / 2);
    let i = mid;
    let value;
    while (i <= high) {
      value = raw(source.at(i));
      if (typeof value === typeof key && !(value instanceof CellError)) break;
      i++;
    }
    if (i > high || compareLookup(value, key) * (descending ? -1 : 1) > 0) {
      high = mid - 1;
    } else {
      best = i;
      low = i + 1;
    }
  }
  return best;
}

export function sortedMatch(key, range, descending) {
  if (range.height() > 1 && range.width() > 1) return missing();
  const index = orderedIndex(lookupKey(key), vector(range, range.height() === 1), descending);
  return index < 0 ? missing() : index + 1;
}

export function classicLookup(key, table, result) {
  const horizontal = table.width() > table.height();
  const index = orderedIndex(lookupKey(key), vector(table, horizontal));
  if (index < 0) return missing();
  const output =
    result == null
      ? vector(table, horizontal, (horizontal ? table.height() : table.width()) - 1)
      : vector(result, result instanceof SimpleRangeValue && result.height() === 1);
  // Clipping keys to the result range would silently select an earlier row.
  return index < output.length ? output.at(index) : missing();
}

export function hasLookupPattern(key) {
  return typeof key === "string" && /[*?~]/.test(key);
}

export function lookupPattern(key, escapeOrdinary = false) {
  return new RegExp("^" + wildcardPattern(key, escapeOrdinary) + "$", "isu");
}

function firstIndex(key, source) {
  // Keep the legacy V/HLOOKUP escape rule: a tilde quotes the next
  // character even in "A~B*". Other wildcard consumers keep their rules.
  const pattern = hasLookupPattern(key) ? lookupPattern(key, true) : null;
  for (let i = 0; i < source.length; i++) {
    const value = raw(source.at(i));
    if (value instanceof CellError) continue;
    if (pattern ? typeof value === "string" && pattern.test(value) : compareLookup(value, key) === 0)
      return i;
  }
  return -1;
}

export function tableLookup(plugin, ast, state, horizontal) {
  const metadata = plugin.metadata(horizontal ? "HLOOKUP" : "VLOOKUP");
  return plugin.runFunction(ast.args, state, metadata, (value, table, index, sorted) => {
    const offset = Math.trunc(index) - 1;
    if (offset < 0) return new CellError(ErrorType.VALUE);
    if (offset >= (horizontal ? table.height() : table.width())) return new CellError(ErrorType.REF);
    const key = lookupKey(value);
    // Keep the engine's indexed path for literal exact keys on sheet ranges.
    if (!sorted && table.range && !hasLookupPattern(key)) {
      const options = { ordering: "none", ifNoMatch: "returnNotFound" };
      return horizontal
        ? plugin.doHlookup(key, table, offset, options)
        : plugin.doVlookup(key, table, offset, options);
    }
    const keys = vector(table, horizontal);
    const found = sorted ? orderedIndex(key, keys) : firstIndex(key, keys);
    return found < 0 ? missing() : vector(table, horizontal, offset).at(found);
  });
}
