import { FunctionArgumentType, HyperFormula } from "hyperformula";
import { normalizedNumber } from "./excel-arithmetic.js";
import { engineError } from "../workbook/cell-content.js";

// Translate references only in the private expression sent to HyperFormula.
// The workbook, formula bar, copy / paste and exports retain the Excel source.
const cell = String.raw`\$?[a-z]{1,3}\$?[1-9]\d{0,6}`;
const qualifier = String.raw`(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!`;
const leadingSheet = new RegExp("^" + qualifier, "u");
const axisToken = String.raw`(?:\$?[a-z]{1,3}\$?\d*|\$?\d+|(?:[rc](?:\d+|\[[+-]?\d+\])?){1,2})`;
const qualifiedEnd = new RegExp("^(" + axisToken + "):(" + qualifier + ")(" + axisToken + ")$", "iu");
const sheetPrefix = new RegExp("^" + qualifier + "$", "u");
const a1Area = new RegExp("^" + cell + "(?::" + cell + ")?$", "i");
const single = new RegExp("^\\s*(?:" + qualifier + ")?" + cell + "\\s*$", "iu");

// Share the reference producers across call rewriting, range endpoints
// and metadata consumers. Excel's # and ANCHORARRAY both lower to CWSSPILL.
const producers = new Set(["CWSEXTERNAL", "CWSINDEX", "CWSOFFSET", "CWSRANGE", "CWSSPILL", "INDIRECT", "XLOOKUP"]);
// A scoped expression or a selected branch may return either an address or a calculated value.
// Keep it out of producers until its result is known.
const selections = new Set(["IF", "CHOOSE", "IFS", "SWITCH"]);
export const lexicalCall = name =>
  name === "LET" || name === "CWSINVOKE" || name === "CWSAPPLY" || selections.has(name);
const referencePattern = "(?:" + [...producers, "CWSINVOKE", "LET", ...selections].join("|") + ")\\s*\\(";
const referenceStart = new RegExp("^" + referencePattern, "i");
const referenceAnywhere = new RegExp("\\b" + referencePattern, "i");
export function containsReferenceCall(text) {
  return referenceAnywhere.test(text.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g, ""));
}

const branchToken = new RegExp(
  '"(?:[^"]|"")*"|\\[[^\\]]*\\]|(?<![\\p{L}\\p{N}_.!])(?:' + qualifier + ')?' +
  '(' + cell + '(?::' + cell + ')?)(?![\\p{L}\\p{N}_.!:]|\\s*\\()' +
  "|'(?:[^']|'')*'|([\\p{L}_][\\p{L}\\p{N}_.]*)?\\s*\\(|[),{}]", "giu");

// HyperFormula has already normalized separators. Track result positions
// through nested calls without rewriting strings, selectors or spill anchors.
export function deferResultReads(formula) {
  const stack = [];
  return formula.replace(branchToken, (text, ref, name) => {
    const frame = stack.at(-1);
    if (ref) {
      if (!frame?.lazy || frame.literal) return text;
      return 'INDIRECT("' + text.replaceAll('"', '""') + '")';
    }
    if (text.endsWith("(") || text === "{") {
      stack.push({
        branch: /^(IF|CHOOSE|IFERROR|IFNA)$/i.test(name),
        lazy: frame?.lazy,
        literal: frame?.literal || /^CWSSPILL$/i.test(name),
      });
    } else if (text === ")" || text === "}") stack.pop();
    else if (text === "," && frame?.branch) frame.lazy = true;
    return text;
  });
}

export function referenceProducer(name) {
  return producers.has(name);
}

export function referenceCall(text) {
  return /^=\s*(?:_xlfn\.)?(?:INDEX|INDIRECT|OFFSET)\s*\(/i.test(text);
}

// Use the same set when compiling the graph, reading the grid and
// recognizing cached followers in an Excel file. The runtime dimensions
// need not match the shape inferred from literal arguments.
const matrices = new Set([
  // A calculated colon range remains a range even when both endpoints
  // refer to the same cell. Its readers must still be able to use A1#.
  "CWSRANGE", "MAP", "BYROW", "BYCOL", "MAKEARRAY", "SCAN",
  "FILTER", "TAKE", "DROP", "UNIQUE", "SORT", "SORTBY", "TRANSPOSE", "SEQUENCE",
  "VSTACK", "HSTACK", "CHOOSEROWS", "CHOOSECOLS", "TOROW", "TOCOL", "TEXTSPLIT",
  "WRAPROWS", "WRAPCOLS", "EXPAND", "STOCKHISTORY", "CWSSTOCKHISTORY",
]);

export function matrixFunction(name) {
  return matrices.has(name?.toUpperCase());
}

// Conditional results, REDUCE, lookups and text functions can receive a scalar, a name
// or a computed vector. Use the actual result dimensions without forcing
// scalar results to become one-cell Excel array masters.
const variableResultCall = /^(?:IFS|SWITCH|COUNTIFS?|SUMIFS?|AVERAGEIFS?|M(?:AX|IN)IFS|REDUCE|X?MATCH|[VHX]?LOOKUP|VALUETOTEXT|REPT|SUBSTITUTE|REPLACE|LEN|LEFT|RIGHT|MID|FIND|SEARCH|TEXTBEFORE|TEXTAFTER)$/i;

export function containsMatrixCall(text) {
  for (const [, name] of text.matchAll(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\b(\w+)\s*\(/gi)) {
    if (name && (variableResultCall.test(name) || matrixFunction(name) || /^(?:CWSSPILL|CWSEXTERNAL|CWSINVOKE|GROUPBY|PIVOTBY|LET|ANCHORARRAY)$/i.test(name))) return true;
  }
  return false;
}

// HyperFormula maps scalar parameters over an array, even when the outer
// function has no array-specific implementation. Use the same declaration
// for spill discovery and for a result that shrinks to one position.
function mappedMetadata(name) {
  const meta = HyperFormula.getFunctionPlugin(name)?.implementedFunctions?.[name];
  return meta && !meta.ownsSpill && !meta.vectorizationForbidden && !meta.expandRanges ? meta : undefined;
}

function mappedParameter(param) {
  return param && param.argumentType !== FunctionArgumentType.RANGE && param.argumentType !== FunctionArgumentType.ANY;
}

export function mapsArgument(name, i) {
  const meta = mappedMetadata(name);
  if (!meta?.parameters) return false;
  const n = meta.parameters.length;
  if (i >= n && meta.repeatLastArgs) i = n - meta.repeatLastArgs + (i - n) % meta.repeatLastArgs;
  return !!mappedParameter(meta.parameters[i]);
}

// Ranges used as values (rather than aggregate arguments) can spill even
// when there is no named array function. Do not scan quoted literals.
const expressionOperand = new RegExp(
  /"(?:[^"]|"")*"|'(?:[^']|'')+'!|\[[^\]]*\]/.source +
    "|" + cell + "(?:#|\\s*:\\s*" + cell + "(?![\\w.]))|[\\p{L}\\p{N}_.]+\\s*\\(|[(){}]", "giu",
);
const spillCall = /^(?:_xlfn\.)?(?:CWSSPILL|ANCHORARRAY)\s*\($/i;

function rangeOperand(text, spillOnly = false) {
  if (!text?.startsWith("=") || !(spillOnly ? /#|(?:CWSSPILL|ANCHORARRAY)\s*\(/i : /[:{#(]/).test(text)) return false;
  // A bare range on either side of a binary operator is array-valued.
  // Keep grouping transparent, but don't make SUM(B4#) an array master.
  let depth = 0, axis = false;
  for (const [token] of text.matchAll(expressionOperand)) {
    if (/^["'\[]/.test(token)) continue;
    if ((!depth || (axis && depth === 1)) && (token.endsWith("#") || spillCall.test(token))) return true;
    if (token.endsWith("(") && (depth || token.length > 1)) {
      if (!depth) {
        axis = /^(?:ROW|COLUMN)\s*\($/i.test(token);
        if (!spillOnly) {
          // A colon with a calculated endpoint has already become a
          // reference-producing call by the final graph compilation pass.
          const name = token.slice(0, -1).trim().toUpperCase().replace(/^_XLFN\.(?:_XLWS\.)?/, "");
          // Branches may forward a computed range from the selector, a
          // selected result or an error fallback. Like plain grouping, keep
          // scanning through them. A reducer such as SUM still owns all its
          // arguments, and spillOperand never infers an active branch.
          if (["IF", "IFERROR", "IFNA", "CHOOSE"].includes(name)) continue;
          if (axis || referenceProducer(name) || ["OFFSET", "INDEX", "CWSINVOKE", "LET"].includes(name) ||
              variableResultCall.test(name) || matrixFunction(name) ||
              mappedMetadata(name)?.parameters?.some(mappedParameter)) return true;
        }
      }
      depth++;
    } else if (depth) {
      if (token === ")") depth--;
    } else if (!spillOnly && (token === "{" || token.includes(":"))) return true;
  }
  return false;
}

export function axisFormula(text) {
  return /^=\s*(?:ROW|COLUMN)\s*\(/i.test(text);
}

export function spillOperand(text) {
  return rangeOperand(text, true);
}

export function graphArrayCall(text) {
  if (rangeOperand(text)) return true;
  if (/^=\s*(?:_xlfn\.)?(?:IF|IFNA|IFERROR|CHOOSE)\s*\(/i.test(text) &&
      /:|#|\{/.test(text.replace(/"(?:[^"]|"")*"/g, ""))) return true;
  const name = /^=\s*(?:_xlfn\.)?(?:_xlws\.)?([a-z]+)\s*\(/i.exec(text)?.[1];
  return referenceCall(text) || variableResultCall.test(name) || matrixFunction(name);
}

export function singleReference(text) {
  return single.test(text);
}

export function r1c1ToA1(text, origin, columnName) {
  const bang = text.lastIndexOf("!") + 1;
  const parts = text.slice(bang).split(":");
  if (parts.length > 2) return null;
  const axis = (token, base) =>
    !token ? base : token.startsWith("[") ? base + Number(token.slice(1, -1)) : Number(token);
  const refs = [];
  let kind;
  for (const part of parts) {
    const m = /^(?:R(\d+|\[[+-]?\d+\])?)?(?:C(\d+|\[[+-]?\d+\])?)?$/i.exec(part.trim());
    if (!m || !m[0]) return null;
    const next = !/C/i.test(m[0]) ? "row" : !/R/i.test(m[0]) ? "column" : "cell";
    if (kind && next !== kind) return null;
    kind = next;
    const row = axis(m[1], origin.row);
    const col = axis(m[2], origin.col);
    if (kind !== "column" && !(row >= 1 && row <= 1048576)) return null;
    if (kind !== "row" && !(col >= 1 && col <= 16384)) return null;
    refs.push(kind === "row" ? String(row) : columnName(col) + (kind === "column" ? "" : row));
  }
  if (kind !== "cell" && refs.length === 1) refs.push(refs[0]);
  return text.slice(0, bang) + refs.join(":");
}

// Parse a complete A1 token. The editor's range decoder deliberately accepts
// partial selections, and its used dimensions do not bound formula references.
function referenceArea(text, { decodeRange, columnName, maxRows, maxCols }) {
  const bang = text.lastIndexOf("!") + 1;
  const prefix = text.slice(0, bang);
  if (prefix && !sheetPrefix.test(prefix)) return null;
  const address = text.slice(bang).trim();
  const columns = address.match(/^\$?([a-z]{1,3}):\$?([a-z]{1,3})$/i);
  const rows = address.match(/^\$?([1-9]\d*):\$?([1-9]\d*)$/);
  const range = columns
    ? decodeRange(columns[1] + "1:" + columns[2] + maxRows)
    : rows
      ? decodeRange("A" + rows[1] + ":" + columnName(maxCols) + rows[2])
      : a1Area.test(address)
        ? decodeRange(address)
        : null;
  return range && range.bottom <= maxRows && range.right <= maxCols ? { ...range, prefix } : null;
}

// INDIRECT consumes address text, never an expression. Resolve the sheet
// before stripping address markers so that $ and ! inside a name survive.
export function indirectArea(source, a1, context, tools) {
  let text = source.trim();
  const spill = text.endsWith("#");
  if (spill) text = text.slice(0, -1);
  // Read only a leading qualifier. A field name may contain !, and
  // the two ends of a rectangular reference may repeat the same sheet.
  const prefix = leadingSheet.exec(text)?.[0] ?? "";
  let address = text.slice(prefix.length);
  const sheetId = (token) => {
    const name = token.slice(0, -1).replace(/^'|'$/g, "").replaceAll("''", "'");
    if (name.includes("[") || name.includes("]")) return -1;
    return context.model?.sheets?.findIndex(s => s.name.toLowerCase() === name.toLowerCase()) ?? -1;
  };
  const sheetIndex = prefix ? sheetId(prefix) : context.sheetIndex;
  if (prefix && sheetIndex < 0) return null;
  const ends = qualifiedEnd.exec(address);
  if (ends) {
    if (sheetIndex == null || sheetId(ends[2]) !== sheetIndex) return null;
    address = ends[1] + ":" + ends[3];
  }
  const ref = a1 ? address : r1c1ToA1(address, context, tools.columnName);
  // Reject a second qualifier inside one operand (Sales!Other!A1).
  // A literal ! inside a table field is handled by the token parser below.
  const area = ref && !address.includes("!") && referenceArea(ref, tools);
  if (area) {
    if (spill && ref.includes(":")) return null;
    return { ...area, prefix, sheetIndex, spill };
  }
  if (!spill && tools.lookupTable) {
    const range = tools.lookupTable(address, context, prefix ? sheetIndex : null);
    if (range) return range;
  }
  // Keep name resolution scoped to the source sheet. Do not let the UI
  // resolver interpret a malformed address or a function as a defined name.
  if (!/^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*$/u.test(address) || !tools.lookupName) return null;
  const named = tools.lookupName(address, sheetIndex);
  return named && { ...named, spill };
}

// HF uses a lowercase exponent marker. Excel's doubled quote and literal
// backslash need to be encoded as characters, not backslash escapes.
export function engineLiterals(source) {
  let arrayDepth = 0;
  return source.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|[{}]|(?<=[{,;])\s*(?:[Tt][Rr][Uu][Ee]|[Ff][Aa][Ll][Ss][Ee])(?=\s*[,;}])|#(?:NULL|CALC)!|(?<![#\p{L}\p{M}\p{N}_.\]])[\p{L}\p{M}\p{N}_.]+!|(?<![\p{L}\p{N}_.])(?:\d+(?:\.\d*)?|\.\d+)[Ee][+-]?\d+(?![\p{L}\p{N}_!])/gu,
    (token) => {
      if (token === "{" || token === "}") {
        arrayDepth += token === "{" ? 1 : -1;
        return token;
      }
      // Named TRUE/FALSE are not resolved as array constants by HF.
      // Emit intrinsic calls only inside the evaluator copy of an array.
      if (/^\s*(?:TRUE|FALSE)$/i.test(token)) return arrayDepth ? token + "()" : token;
      if (token[0] === "#") return engineError(token);
      if (token[0] === "'" || token[0] === "[") return token;
      // Excel accepts unquoted names in scripts outside HF's identifier
      // alphabet. Match the qualifier before interpreting E as an exponent.
      if (token.endsWith("!")) {
        return /^[A-Za-z_][A-Za-z_0-9]*!$/.test(token) ? token : "'" + token.slice(0, -1) + "'!";
      }
      if (token[0] !== '"') return normalizedNumber(Number(token))===0 ? "0" : token.replace("E", "e");
      const body = token.slice(1, -1);
      if (!/""|\\/.test(body)) return token;
      return '("' + body.replace(/""|\\/g, (ch) => '"&CHAR(' + (ch === "\\" ? 92 : 34) + ')&"') + '")';
    },
  );
}

// Convert Excel's one-based selectors to offsets. A retained axis is
// different from selecting the first cell, also for a runtime selector.
export function indexWindow(height, width, row, col) {
  if (col == null && height === 1 && width > 1) [row, col] = [1, row];
  const i = Math.trunc(row), j = Math.trunc(col ?? 0);
  if (!(i >= 0 && j >= 0 && i <= height && j <= width)) return null;
  return { row: i ? i - 1 : 0, col: j ? j - 1 : 0, height: i ? 1 : height, width: j ? 1 : width };
}

export function compileReferenceCall(name, args, context, tools) {
  const { columnName, decodeRange, maxRows, maxCols, strip } = tools;
  function resolve(arg) {
    const text = strip(context.names?.get(arg.toUpperCase()) || arg);
    return referenceArea(text, tools);
  }

  function emit({ prefix, top, left, bottom, right }) {
    if (top < 1 || left < 1 || right > maxCols || bottom > maxRows || bottom < top || right < left)
      return "#REF!";
    if (top === 1 && bottom === maxRows) return prefix + columnName(left) + ":" + columnName(right);
    if (left === 1 && right === maxCols) return prefix + top + ":" + bottom;
    const first = columnName(left) + top;
    return prefix + first + (top === bottom && left === right ? "" : ":" + columnName(right) + bottom);
  }

  if (name === "IF") {
    if (args.length < 2 || args.length > 3 || !args.includes("")) return null;
    return "IF(" + args.map((s) => s || "0").join(",") + ")";
  }
  if (name === "ROW" || name === "COLUMN") {
    // A static address only depends on sheet structure. A computed one
    // still needs the graph edges to its selectors and spill anchor.
    if (args.length !== 1 || !args[0] || !resolve(args[0])) return null;
    return "CWS" + name + "(" + args[0] + ")";
  }
  if (name === "INDIRECT") {
    // Never evaluate text as a formula. Only reference syntax is eligible.
    if (args.length > 2 || !/^"(?:[^"]|"")*"$/.test(args[0])) return null;
    const mode = args[1]?.toUpperCase() || "TRUE";
    if (!/^(TRUE|FALSE|0|1)$/.test(mode)) return null;
    const text = args[0].slice(1, -1).replaceAll('""', '"').trim();
    const area = indirectArea(text, mode !== "FALSE" && mode !== "0", context, tools);
    return area && !area.spill ? emit(area) : null;
  }
  if (name === "AREAS") {
    const choices = tools.split(strip(args[0] || ""));
    return args.length === 1 && choices.length && choices.every(resolve) ? String(choices.length) : null;
  }
  if (name === "INDEX" && (args.length < 2 || args.length > 4)) return null;
  if (name === "INDEX") {
    const choices = tools.split(strip(args[0]));
    const slot = args[3] || "1";
    if (choices.length > 1 || args.length === 4) {
      // Excel requires all areas to belong to one sheet, even when the
      // selector is constant. Defer qualified aliases and computed bounds
      // to the graph, where sheet identity is available unambiguously.
      const areas = choices.map(resolve);
      const n = Number(slot);
      if (!areas.every(a => a && a.prefix === areas[0].prefix) ||
          !/^\d+$/.test(slot) || n < 1 || n > areas.length) {
        // Flatten the grouped union only in the evaluator. Keep each AST
        // intact so an area selector can change after an edit.
        return "CWSINDEX(" + [choices[0], args[1] || "0", args[2] || "0", slot, ...choices.slice(1)].join(",") + ")";
      }
      args = [choices[n - 1], ...args.slice(1, 3)];
    }
    args = args.map((arg, i) => i && !arg ? "0" : arg);
  }
  const source = resolve(args[0] || "");
  if (!source && (name === "OFFSET" || name === "INDEX")) {
    // The base may be a complete call or a range such as A2:INDEX(...).
    // Do not treat an expression like INDEX(...)+1 as a reference.
    const base = dynamicRanges(strip(args[0] || ""), tools.close);
    // OFFSET in the engine has special address syntax. A deleted base
    // must propagate a reference error, not reach that syntax as a name.
    if (/^#REF!$/i.test(strip(base))) return "#REF!";
    // Local parameters and calls such as fn(x) resolve after parsing.
    // HF otherwise insists on a literal OFFSET base and loses the formula.
    if (name === "OFFSET" || /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(base) ||
        (referenceStart.test(base) && tools.close(base, base.indexOf("(")) === base.length - 1))
      return "CWS" + name + "(" + [base, ...args.slice(1)].join(",") + ")";
    if (name === "INDEX" && (base.startsWith("{") || graphArrayCall("=" + base)))
      return "CWSINDEX(" + args.join(",") + ")";
  }
  if (!source) return null;
  const { top, left, bottom, right } = source;
  if (name === "SUMIF" || name === "AVERAGEIF") {
    if (args.length !== 3 || !args[2]) return null;
    const target = resolve(args[2]);
    if (!target) return null;
    const endRow = target.top + bottom - top;
    const endCol = target.left + right - left;
    if (endRow === target.bottom && endCol === target.right) return null;
    const area = emit({ ...target, bottom: endRow, right: endCol });
    if (area === "#REF!") return area;
    return name + "(" + args[0] + "," + args[1] + "," + area + ")";
  }

  // Only constant geometry may become a static edge. In particular do not
  // read an OFFSET or INDEX selector from the previous workbook cache.
  if (!args.slice(1).every((s) => /^(?:[+-]?\d+)?$/.test(s))) {
    if (name === "OFFSET" || name === "INDEX") {
      return "CWS" + name + "(" + args.join(",") + ")";
    }
    return null;
  }
  if (name === "OFFSET" && args.length >= 3 && args.length <= 5) {
    const row = top + Number(args[1]);
    const col = left + Number(args[2]);
    const height = args[3] ? Number(args[3]) : bottom - top + 1;
    const width = args[4] ? Number(args[4]) : right - left + 1;
    return emit({ ...source, top: row, left: col, bottom: row + height - 1, right: col + width - 1 });
  }
  if (name === "INDEX" && (args.length === 2 || args.length === 3)) {
    const box = indexWindow(bottom - top + 1, right - left + 1, args[1], args[2]);
    if (!box) return "CWSINDEX(" + args.join(",") + ")";
    return emit({
      ...source,
      top: top + box.row, bottom: top + box.row + box.height - 1,
      left: left + box.col, right: left + box.col + box.width - 1,
    });
  }
  return null;
}

// Excel permits a reference-producing function on either side of ':'.
// Parse both endpoints before the engine lexer sees the operator. A1:B2,
// quoted text, structured references and sheet spans keep their native form.
export function dynamicRanges(source, close) {
  const damaged = /#REF!/i.test(source);
  if (!damaged && (!source.includes(":") || !referenceAnywhere.test(source))) return source;
  // Whole-axis endpoints only need special handling next to a deleted
  // reference. Keep ordinary column names and sheet spans out of the
  // dynamic range grammar.
  const axis = String.raw`\$?(?:[a-z]{1,3}|[1-9]\d{0,6})`;
  const address = damaged ? "(?:" + cell + "|" + axis + ")" : cell;
  const operand = new RegExp(
    '"(?:[^"]|"")*"|\\[[^\\]]*\\]|(?<![\\p{L}\\p{N}_.])(?:(?:' +
      qualifier +
      ")?(?:(#REF!(?:" + address + ")?)|" +
      address +
      "(?![\\p{L}\\p{N}_.!]|\\s*\\())|" + referencePattern + ")|\\x27(?:[^\\x27]|\\x27\\x27)*\\x27",
    "giu",
  );
  let left,
    regroup = false,
    output = "",
    cursor = 0;
  for (let match; (match = operand.exec(source)); ) {
    const token = match[0];
    if (token.startsWith('"') || token.startsWith("[") || token.endsWith("'")) continue;
    const start = match.index,
      dynamic = token.endsWith("(");
    let inner;
    if (dynamic) {
      const end = close(source, operand.lastIndex - 1);
      if (end < 0) return source;
      // A lookup can itself take a range with calculated endpoints.
      inner = dynamicRanges(source.slice(operand.lastIndex, end), close);
      operand.lastIndex = end + 1;
    }
    // Include grouping parentheses, never the arguments of a caller
    // such as SUM. Quoted strings and sheet qualifiers stay opaque.
    let a = start, b = operand.lastIndex;
    while (true) {
      let l = a - 1, r = b;
      while (l >= 0 && /\s/.test(source[l])) l--;
      while (r < source.length && /\s/.test(source[r])) r++;
      if (source[l] !== "(" || source[r] !== ")") break;
      if (/[\p{L}\p{N}_.]/u.test(source.slice(0, l).trimEnd().at(-1) || "")) break;
      a = l;
      b = r + 1;
    }
    const broken = !!match[1];
    const text = broken ? "#REF!" : dynamic
      ? source.slice(a, start) + token + inner + source.slice(operand.lastIndex - 1, b)
      : source.slice(a, b);
    if (left && /^\s*:\s*$/.test(source.slice(left.end, a))) {
      // Consume the entire range chain before emitting it. Leaving one
      // dangling colon can abort parsing of the whole workbook in HF.
      const invalid = left.broken || broken;
      const computed = left.dynamic || dynamic;
      // A nested pair can be the endpoint of an enclosing range.
      // Revisit the enclosing grouping only after consuming a colon.
      if (invalid) regroup = true;
      left = {
        start: left.start,
        end: b,
        dynamic: computed,
        broken: invalid,
        text: invalid
          ? "#REF!"
          : computed
            ? "CWSRANGE(" + left.text + "," + text + ")"
            : source.slice(left.start, b),
      };
    } else {
      flush();
      left = { start: a, end: b, dynamic, broken, text };
    }
  }
  flush();
  function flush() {
    if (!left?.dynamic && !left?.broken) return;
    output += source.slice(cursor, left.start) + left.text;
    cursor = left.end;
  }
  const result = output + source.slice(cursor);
  return regroup && /:\s*\(|\)\s*:/.test(result) ? dynamicRanges(result, close) : result;
}
