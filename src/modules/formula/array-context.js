import { parseStructuredReferenceSpec, transformTableReferences } from "../workbook/table-identity.js";
import { matrixFunction, singleReference } from "./reference-compiler.js";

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
const arrayConsumer = new RegExp("\\b(?:" + reductionNames + "|(?:CWS)?INDEX|ROWS|COLUMNS|SUMPRODUCT)\\s*\\(", "i");
const scalar =
  /^(?:SINGLE|ROWS|COLUMNS|AREAS|ISREF|CELL|SHEET|SHEETS|FORMULATEXT|SUMPRODUCT|MATCH|XMATCH|COUNTIFS?|SUMIFS?|AVERAGEIFS?|MAXIFS|MINIFS)$/;
// Reference producers consume complete ranges themselves. A negative offset
// or a lookup fallback belongs to the call and cannot make its parent a
// vector operation. Only operators applied to its returned range count.
const rangeCalls = /^(?:ANCHORARRAY|CWSSPILL|CWSRANGE|(?:CWS)?OFFSET|INDIRECT|(?:CWS)?INDEX|[XHV]?LOOKUP|RANDARRAY)$/;
// A list of criteria or lookup positions drives multiple calculations.
// The range searched by the same function does not. Match argument slots
// before reducing the call to its result so SUM keeps Excel array evaluation.
export function selectorSlot(name, index) {
  switch (name) {
    case "INDEX": case "CWSINDEX": return index === 1 || index === 2;
    case "MATCH": case "XMATCH": case "IFS": case "SWITCH": return index === 0;
    case "COUNTIF": case "SUMIF": case "AVERAGEIF": return index === 1;
    case "COUNTIFS": return index % 2 === 1;
    case "SUMIFS": case "AVERAGEIFS": case "MAXIFS": case "MINIFS":
      return index > 0 && index % 2 === 0;
    default: return false;
  }
}

// INDEX and dimension functions can read the array returned by a native
// function directly. Element-wise branches, bindings and operators need
// array evaluation while producing that input, before the consumer runs.
const vectorBranches = /^(?:IF|IFS|IFERROR|IFNA|SWITCH|CHOOSE|LET|LAMBDA|CWSINVOKE)$/;
const newFrame = name => ({
  name, vector: false, operation: false, computed: false, index: 0, array: false, selected: false, scoped: false,
});

// Decide at argument boundaries. INDEX accepts a complete range, but a
// computed source must retain its array evaluation before the selection.
// Arithmetic in the row or column number is independent of that source.
function finishArgument(frame) {
  const { name, index, vector, operation } = frame;
  if (frame.array && selectorSlot(name, index)) frame.selected = true;
  frame.index++;
  frame.array = false;
  if (reductions.test(name)) {
    frame.vector = frame.operation = frame.computed = false;
    return vector && operation;
  }
  // SUMPRODUCT already evaluates plain arithmetic over arrays. A scoped
  // expression can still be intersected before SUMPRODUCT receives it.
  if (name === "SUMPRODUCT") return frame.scoped;
  return index === 0 && vector && frame.computed &&
    (name === "INDEX" || name === "CWSINDEX" || name === "ROWS" || name === "COLUMNS");
}

// Only the shape is needed by the token scanner below. Treat a whole
// field like a colon range, while a single current/header/total cell
// contributes a scalar. Never rewrite the stored or evaluated expression.
function reductionTokens(text) {
  const expression = explicitIntersection(text);
  if (!expression.includes("[")) return expression.match(pieces);
  return transformTableReferences(expression, (_, token) => {
    if (!token) return;
    const spec = parseStructuredReferenceSpec(token);
    if (!spec) return;
    const singleRow = spec.currentRow ||
      (spec.rowKinds.length === 1 && ["headers", "totals"].includes(spec.rowKind));
    return singleRow && spec.colStart && spec.colStart === spec.colEnd ? "0" : ":";
  }).match(pieces);
}

export function scalarArrayFormula(text, resolve) {
  if (typeof text !== "string" || !arrayConsumer.test(text)) return false;
  if (resolve) text = resolve(text);
  const stack = [];
  let literal = false, frame = newFrame(""),
    prev = "";
  for (const token of reductionTokens(text)) {
    if (/^\s/.test(token)) continue;
    if (literal) {
      if (token === "}") literal = false;
      continue;
    }
    if (token === "(") {
      stack.push(frame);
      frame = newFrame(/^[a-z_]/i.test(prev) ? prev.toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, "") : "");
    } else if (token === ")") {
      if (!stack.length) return false;
      if (finishArgument(frame)) return true;
      const { name, vector, operation, computed, selected, scoped } = frame;
      frame = stack.pop();
      if (reductions.test(name)) {
        prev = token;
        continue;
      }
      if (selected || ((name === "ROW" || name === "COLUMN") &&
          /^[\p{L}_\\]/u.test(prev) && !singleReference(prev))) {
        // A defined name can denote an entire axis without
        // a visible colon. Excel must evaluate it before the reduction.
        frame.array = frame.vector = frame.operation = frame.computed = true;
      } else if (rangeCalls.test(name) || matrixFunction(name)) {
        frame.vector = true;
        frame.array ||= name === "ANCHORARRAY" || name === "CWSSPILL" || matrixFunction(name);
      } else if (!scalar.test(name)) {
        frame.scoped ||= scoped || (name === "LET" && vector);
        frame.array ||= vector;
        frame.vector ||= vector;
        frame.operation ||= name ? vector : operation;
        frame.computed ||= name ? vector && (computed || vectorBranches.test(name)) : computed;
      }
    } else if (token === "," || token === ";") {
      if (finishArgument(frame)) return true;
    } else if ([":", "#", "{"].includes(token)) {
      frame.vector = frame.array = true;
      literal = token === "{";
    } else if (/^[-+*/^&%=<>]$/.test(token)) frame.operation = frame.computed = true;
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
