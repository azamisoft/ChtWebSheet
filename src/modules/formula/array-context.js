import { matrixFunction } from "./reference-compiler.js";

// Excel's unary @ consumes a reference or primary expression, including
// ranges and spill suffixes. Keep table fields, sheet names and strings opaque.
const pieces =
  /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[(?:'[^\n]|[^\[\]']|\[(?:'[^\n]|[^\]'])*\])*\]|#(?:REF!|N\/A|VALUE!|DIV\/0!|NAME\?|NULL!|NUM!|SPILL!|CALC!)|(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?|[\p{L}\p{M}\p{N}_.$\\]+|\s+|./giu;

export function explicitIntersection(text) {
  if (!text.includes("@")) return text;
  const tokens = text.match(pieces);
  if (!tokens.includes("@")) return text;
  const stack = [],
    pairs = new Map();
  for (let i = 0; i < tokens.length; i++) {
    if (tokens[i] === "(" || tokens[i] === "{") stack.push(i);
    if (tokens[i] === ")" || tokens[i] === "}") pairs.set(stack.pop(), i);
  }
  const skip = i => (/^\s+$/.test(tokens[i]) ? i + 1 : i);
  function primary(i) {
    i = skip(i);
    while (["@", "+", "-"].includes(tokens[i])) i = skip(i + 1);
    if (tokens[i]?.startsWith("[") && tokens[i + 2] === "!") i++;
    if (tokens[i + 1] === "!") i += 2;
    if (!tokens[i] || /^[,;:)}*/^&%=<>!]$/.test(tokens[i])) return -1;
    if (tokens[i] === "(" || tokens[i] === "{") i = pairs.get(i);
    else if (tokens[i + 1]?.startsWith("[")) i++;
    if (i == null) return -1;
    while (tokens[skip(i + 1)] === "(") {
      i = pairs.get(skip(i + 1));
      if (i == null) return -1;
    }
    return tokens[i + 1] === "#" ? i + 1 : i;
  }
  const result = tokens.slice();
  for (let i = 0; i < tokens.length; i++) {
    if (tokens[i] !== "@") continue;
    let end = primary(i + 1);
    while (end >= 0 && tokens[skip(end + 1)] === ":") end = primary(skip(end + 1) + 1);
    if (end < 0) continue;
    result[i] = "_xlfn.SINGLE(";
    result[end] += ")";
  }
  return result.join("");
}

// A reduction can consume a computed vector without spilling. Excel's
// ordinary scalar formula record can silently intersect the vector first.
// Record array evaluation separately from ownership of any spill cells.
const reductionNames =
  "SUM|PRODUCT|AVERAGEA?|MINA?|MAXA?|COUNTA?|MEDIAN|(?:STDEV|VAR)(?:[AP]+|\\.[PS])?|GEOMEAN|HARMEAN|DEVSQ|AVEDEV|SUMSQ";
const reductions = new RegExp("^(?:" + reductionNames + ")$");
const reductionCall = new RegExp("\\b(?:" + reductionNames + ")\\s*\\(", "i");
const scalar =
  /^(?:SINGLE|ROWS|COLUMNS|AREAS|ISREF|CELL|SHEET|SHEETS|FORMULATEXT|SUMPRODUCT|MATCH|XMATCH|COUNTIFS?|SUMIFS?|AVERAGEIFS?|MAXIFS|MINIFS)$/;
// Reference producers consume complete ranges themselves. A negative offset
// or a lookup fallback belongs to the call and cannot make its parent a
// vector operation. Only operators applied to its returned range count.
const rangeCalls = /^(?:ANCHORARRAY|OFFSET|INDIRECT|INDEX|[XHV]?LOOKUP|RANDARRAY)$/;
const newFrame = name => ({ name, vector: false, operation: false });
export function scalarArrayFormula(text) {
  if (typeof text !== "string" || !reductionCall.test(text)) return false;
  const stack = [];
  let frame = newFrame(""),
    prev = "";
  for (const token of explicitIntersection(text).match(pieces)) {
    if (/^\s/.test(token)) continue;
    if (token === "(") {
      stack.push(frame);
      frame = newFrame(/^[a-z_]/i.test(prev) ? prev.toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, "") : "");
    } else if (token === ")") {
      if (!stack.length) return false;
      const { name, vector, operation } = frame;
      frame = stack.pop();
      if (reductions.test(name)) {
        if (vector && operation) return true;
      } else if (rangeCalls.test(name) || matrixFunction(name)) {
        frame.vector = true;
      } else if (!scalar.test(name)) {
        frame.vector ||= vector;
        frame.operation ||= name ? vector : operation;
      }
    } else if (token === "," || token === ";") {
      if (reductions.test(frame.name)) {
        if (frame.vector && frame.operation) return true;
        frame.vector = frame.operation = false;
      }
    } else if ([":", "#", "{"].includes(token)) frame.vector = true;
    else if (/^[-+*/^&%=<>]$/.test(token)) frame.operation = true;
    prev = token;
  }
  return false;
}

// Check before constructing the padded rectangle of a ragged array.
export function validArraySize(h, w) {
  return (
    Number.isInteger(w) &&
    Number.isInteger(h) &&
    h >= 1 &&
    w >= 1 &&
    h <= 1048576 &&
    w <= 16384 &&
    w * h <= 1048576
  );
}

// A computed error has no live spill followers. Preserve the array master
// in XLSX without fabricating a successful 1x1 range for ROWS(anchor#).
export function matrixFormula(text) {
  if (typeof text !== "string") return false;
  const name = /^=\s*(?:_xlfn\.)?(?:_xlws\.)?([a-z]+)\s*\(/i.exec(text)?.[1];
  if (!matrixFunction(name)) return false;
  // A leading matrix call in a larger expression cannot by itself justify
  // discarding the imported range. Ignore parentheses inside quoted text.
  let depth = 0;
  for (const token of text.trimEnd().matchAll(pieces)) {
    if (token[0] === "(") depth++;
    if (token[0] === ")" && --depth === 0) return token.index === token.input.length - 1;
  }
  return false;
}
