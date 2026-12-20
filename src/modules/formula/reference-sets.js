// Lower only reference operators to HF syntax. Quoted text, structured
// references, array constants and ordinary function separators stay opaque.
const literal = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|\{[^}]*\}/u;
const address = /\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}/.source;
const sheet = /(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!/u.source;
const axis = /\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6}/.source;
const area = "(?:" + sheet + ")?(?:" + address + "(?::" + address + ")?|" + axis + ")";
const group = "\\(\\s*" + area + "(?:\\s*,\\s*" + area + ")*\\s*\\)";
const token = new RegExp(
  "(?<![\\p{L}\\p{M}\\p{N}_.!\\]])(?:" +
    group +
    "|" +
    area +
    ")(?![\\p{L}\\p{M}\\p{N}_.(!])|" +
    literal.source,
  "gu",
);
const member = new RegExp(area, "gu");
const sequence = new RegExp("^\\s*" + area + "(?:\\s*,\\s*" + area + ")+\\s*$", "u");
const aggregate = /\b(?:SUM|PRODUCT|AVERAGE|MIN|MAX|COUNT|COUNTA|SUMSQ|STDEV(?:\.[SP])?|VAR(?:\.[SP])?)\s*$/i;
function reference(text, decode, columnName, currentSheet, maxRows, maxCols) {
  const sep = text.lastIndexOf("!") + 1;
  const prefix = text.slice(0, sep);
  const name = prefix ? prefix.slice(0, -1).replace(/^'|'$/g, "").replaceAll("''", "'") : currentSheet;
  let body = text.slice(sep).replaceAll("$", "");
  if (/^[A-Z]+:[A-Z]+$/i.test(body)) body = body.replace(":", "1:") + maxRows;
  if (/^\d+:\d+$/.test(body)) body = "A" + body.replace(":", ":" + columnName(maxCols));
  const rect = decode(body);
  if (!rect || rect.bottom > maxRows || rect.right > maxCols) return null;
  return { prefix, sheet: name.toLowerCase(), ...rect };
}

function intersect(a, b) {
  if (a.sheet !== b.sheet) return null;
  const top = Math.max(a.top, b.top),
    bottom = Math.min(a.bottom, b.bottom);
  const left = Math.max(a.left, b.left),
    right = Math.min(a.right, b.right);
  if (top > bottom || left > right) return null;
  return { prefix: a.prefix || b.prefix, sheet: a.sheet, top, left, bottom, right };
}

function unionGroups(source) {
  const stack = [],
    omit = new Set();
  const elements = new RegExp(literal.source + "|[()]", "gu");
  for (const m of source.matchAll(elements)) {
    if (m[0] === "(") stack.push(m.index);
    else if (m[0] === ")" && stack.length) {
      const left = stack.pop(),
        parent = stack.at(-1);
      if (parent === undefined || !aggregate.test(source.slice(0, parent))) continue;
      const before = source.slice(parent, left).trimEnd(),
        after = source.slice(m.index + 1).trimStart();
      if (!/[(,]$/.test(before) || !/^[,)]/.test(after)) continue;
      if (sequence.test(source.slice(left + 1, m.index))) {
        omit.add(left);
        omit.add(m.index);
      }
    }
  }
  if (!omit.size) return source;
  return source
    .split("")
    .filter((_, i) => !omit.has(i))
    .join("");
}

// A name on either side of ":" can expand to a rectangle in its own
// right. Combine all endpoints, retaining the original sheet qualifier.
const point = "(?:" + sheet + ")?" + address;
const chain = new RegExp(
  "(?<![\\p{L}\\p{M}\\p{N}_.!\\]])" + point + "(?:\\s*:\\s*" + point +
    ")+(?![\\p{L}\\p{M}\\p{N}_.(!])|" + literal.source,
  "gu",
);
const endpoint = new RegExp(point, "gu");

function joinRanges(source, decode, columnName, currentSheet, maxRows, maxCols) {
  return source.replace(chain, (text) => {
    if (/^["[{]/.test(text) || text.endsWith("'")) return text;
    const points = text.match(endpoint);
    if (!points || (points.length === 2 && !points[1].includes("!"))) return text;
    const first = reference(points[0], decode, columnName, currentSheet, maxRows, maxCols);
    if (!first) return text;
    for (const item of points.slice(1)) {
      const other = reference(item, decode, columnName, first.sheet, maxRows, maxCols);
      if (!other) return text;
      if (other.sheet !== first.sheet) return "#REF!";
      first.top = Math.min(first.top, other.top);
      first.left = Math.min(first.left, other.left);
      first.bottom = Math.max(first.bottom, other.bottom);
      first.right = Math.max(first.right, other.right);
    }
    return first.prefix + columnName(first.left) + first.top + ":" + columnName(first.right) + first.bottom;
  });
}

export function compileReferenceSets(
  source,
  decode,
  columnName,
  currentSheet = "",
  maxRows = 1048576,
  maxCols = 16384,
) {
  if (source.includes(":") && (source.includes("!") || source.indexOf(":") !== source.lastIndexOf(":")))
    source = joinRanges(source, decode, columnName, currentSheet, maxRows, maxCols);
  if (!/\s|\(\s*\(/.test(source) && !source.includes(",(")) return source;
  let output = "",
    cursor = 0,
    previous;
  const render = (r) => {
    if (r.top === 1 && r.bottom === maxRows) return r.prefix + columnName(r.left) + ":" + columnName(r.right);
    if (r.left === 1 && r.right === maxCols) return r.prefix + r.top + ":" + r.bottom;
    return r.prefix + columnName(r.left) + r.top + ":" + columnName(r.right) + r.bottom;
  };
  if (/\s/.test(source)) {
    for (const match of source.matchAll(token)) {
      const text = match[0],
        start = match.index,
        end = start + text.length;
      if (
        text.startsWith('"') ||
        text.startsWith("[") ||
        text.startsWith("{") ||
        text.endsWith("'") ||
        (text.startsWith("(") && /[\p{L}_]\s*$/u.test(source.slice(0, start)))
      ) {
        previous = null;
        continue;
      }
      const parts = text.startsWith("(") ? text.match(member) : [text];
      const rects = parts.map((value) =>
        reference(value, decode, columnName, currentSheet, maxRows, maxCols),
      );
      if (rects.some((rect) => !rect)) {
        previous = null;
        continue;
      }
      if (previous && /^\s+$/.test(source.slice(previous.end, start))) {
        const common = [];
        for (const left of previous.rects)
          for (const right of rects) {
            const r = intersect(left, right);
            if (r) common.push(r);
          }
        previous.rects = common;
        previous.end = end;
        const result = common.map(render).join(",");
        output =
          output.slice(0, previous.offset) +
          (!common.length ? "CWSNULLERROR()" : common.length > 1 ? "(" + result + ")" : result);
      } else {
        output += source.slice(cursor, start);
        previous = { rects, end, offset: output.length };
        output += text;
      }
      cursor = end;
    }
  }
  const result = output + source.slice(cursor);
  return result.includes(",") ? unionGroups(result) : result;
}
