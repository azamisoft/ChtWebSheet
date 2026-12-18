// Lower only reference operators to HF syntax. Quoted text, structured
// references, array constants and ordinary function separators stay opaque.
const literal = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|\{[^}]*\}/u;
const address = /\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}/.source;
const sheet = /(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!/u.source;
const area = "(?:" + sheet + ")?" + address + "(?::" + address + ")?";
const token = new RegExp(
  "(?<![\\p{L}\\p{N}_.!\\]])" + area + "(?![\\p{L}\\p{N}_.(!])|" + literal.source,
  "gu",
);
const sequence = new RegExp("^\\s*" + area + "(?:\\s*,\\s*" + area + ")+\\s*$", "u");
const aggregate = /\b(?:SUM|PRODUCT|AVERAGE|MIN|MAX|COUNT|COUNTA|SUMSQ|STDEV(?:\.[SP])?|VAR(?:\.[SP])?)\s*$/i;
function reference(text, decode) {
  const sep = text.lastIndexOf("!") + 1;
  return { prefix: text.slice(0, sep), ...decode(text.slice(sep).replaceAll("$", "")) };
}
function intersect(a, b) {
  const top = Math.max(a.top, b.top),
    left = Math.max(a.left, b.left);
  const bottom = Math.min(a.bottom, b.bottom),
    right = Math.min(a.right, b.right);
  if (
    top > bottom ||
    left > right ||
    a.prefix.replaceAll("'", "").toLowerCase() !== b.prefix.replaceAll("'", "").toLowerCase()
  )
    return null;
  return { prefix: a.prefix, top, left, bottom, right };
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

export function compileReferenceSets(source, decode, columnName) {
  if (!/\s|\(\s*\(/.test(source) && !source.includes(",(")) return source;
  let output = "",
    cursor = 0,
    previous;
  if (/\s/.test(source)) {
    for (const match of source.matchAll(token)) {
      const text = match[0],
        start = match.index,
        end = start + text.length;
      if (text.startsWith('"') || text.startsWith("[") || text.startsWith("{") || text.endsWith("'")) {
        previous = null;
        continue;
      }
      const rect = reference(text, decode);
      if (previous && /^\s+$/.test(source.slice(previous.end, start))) {
        previous.rect = previous.rect && intersect(previous.rect, rect);
        previous.end = end;
        const r = previous.rect;
        output =
          output.slice(0, previous.offset) +
          (r
            ? r.prefix + columnName(r.left) + r.top + ":" + columnName(r.right) + r.bottom
            : "CWSNULLERROR()");
      } else {
        output += source.slice(cursor, start);
        previous = { rect, end, offset: output.length };
        output += text;
      }
      cursor = end;
    }
  }
  const result = output + source.slice(cursor);
  return result.includes(",") ? unionGroups(result) : result;
}
