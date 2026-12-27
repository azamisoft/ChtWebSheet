import { CellError, ErrorType } from "hyperformula";
import { wildcardSegments } from "./excel-text.js";
import { replaceText } from "./text-results.js";

const invalid = () => new CellError(ErrorType.VALUE);

// Compatibility Version 1 uses UTF-16 code units. Version 2 counts Unicode
// code points, including variation selectors and combining marks separately.
// Keep an inexpensive string path for BMP text in either version.
function characters(text, modern) {
  return modern && /[\uD800-\uDBFF][\uDC00-\uDFFF]/.test(text) ? Array.from(text) : text;
}

function part(units, start, end) {
  const portion = units.slice(start, end);
  return typeof portion === "string" ? portion : portion.join("");
}

// SEARCH is unanchored. Match the fixed segments between stars in order,
// taking their earliest non-overlapping occurrences. No unbounded .* chains.
function search(needle, text, modern) {
  let first = -1,
    offset = 0;
  for (const segment of wildcardSegments(needle)) {
    if (!segment) continue;
    const re = new RegExp(segment, modern ? "gisu" : "gis");
    re.lastIndex = offset;
    const hit = re.exec(text);
    if (!hit) return -1;
    if (first < 0) first = hit.index;
    offset = re.lastIndex;
  }
  return needle.startsWith("*") || !needle ? 0 : first;
}

export function characterOperation(name, args, version) {
  const modern = Number(version) >= 2;
  const [a, b, c, d] = args;
  if (name === "SEARCH" || name === "FIND") {
    const start = Math.trunc(c) - 1;
    const units = characters(b, modern);
    if (start < 0 || start >= units.length) return invalid();
    const tail = part(units, start);
    const index = name === "SEARCH" ? search(a, tail, modern) : tail.indexOf(a);
    if (index < 0) return invalid();
    return start + characters(tail.slice(0, index), modern).length + 1;
  }
  const units = characters(a, modern);
  if (name === "LEN") return units.length;
  if (name === "LEFT" || name === "RIGHT") {
    if (b < 0) return invalid();
    const count = Math.trunc(b);
    return name === "LEFT" ? part(units, 0, count) : part(units, Math.max(0, units.length - count));
  }
  const start = Math.trunc(b) - 1;
  if (start < 0 || c < 0) return invalid();
  const end = start + Math.trunc(c);
  if (name === "MID") return part(units, start, end);
  // REPLACE takes UTF-16 offsets at the final string assembly boundary.
  if (typeof units === "string") return replaceText(a, b, c, d);
  return replaceText(a, part(units, 0, start).length + 1, part(units, start, end).length, d);
}
