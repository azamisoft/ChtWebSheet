import { escapeLocalNames } from "./named-references.js";
import { structuredReferenceTokenAt } from "../workbook/table-identity.js";
import { boundService } from "./excel-data-functions.js";
import { graphArrayCall, containsMatrixCall } from "./reference-compiler.js";
// Excel source remains authoritative. Expand references only in the expression
// handed to the dependency graph; never serialize these private function names.
const word = String.raw`[\p{L}\p{N}_.]+`;
const sheet = "(?:'(?:[^']|'')+'|" + word + ")";
const cell = "\\$?[A-Z]{1,3}\\$?[1-9]\\d*";
const area = cell + "(?::" + cell + ")?";
const spanArea = "(?:" + area + String.raw`|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[1-9]\d*:\$?[1-9]\d*)`;
const literal = /"(?:[^"]|"")*"/.source;
const unquote = (name) => name.replace(/^'|'$/g, "").replaceAll("''", "'");
const quote = (name) => "'" + name.replaceAll("'", "''") + "'";
const text = (s) => '"' + s.replaceAll('"', '""') + '"';
const qualifier = "(?:\\[[^\\]]+\\]" + word + "|'\\[[^\\]]+\\](?:[^']|'')+')";
// Consume the whole address before validation, including out-of-grid
// coordinates. A prefix such as A1 in A1Total must never resolve to A1.
const externalCell = String.raw`\$?[A-Z]+\$?\d+`;
const tokens = new RegExp(
  [
    literal,
    "(?<![\\p{L}\\p{N}_.])(" + qualifier + ")!(" + externalCell + "(?::" + externalCell + ")?)#?(?![\\p{L}\\p{N}_.#])",
    "(?<![\\p{L}\\p{N}_.!$])(" +
      sheet +
      ":" +
      sheet +
      "|'(?:[^']|'')+:(?:[^']|'')+')!(" +
      spanArea +
      ")(?![\\p{L}\\p{N}_.#])",
    "((?:" + sheet + "!)?" + cell + ")#",
    "'(?:[^']|'')*'|\\[[^\\]]*\\]",
  ].join("|"),
  "giu",
);

// In A1:Sales!B2 and LocalStart:Sales!B2 the colon belongs to the
// range. Only Sales is a sheet qualifier. Keep quoted spans and actual
// sheet pairs intact, even if a sheet also looks like an address.
const point = new RegExp("^" + cell + "$", "i");
function rangePrefixLength(token, model) {
  const colon = token.indexOf(":");
  if (colon < 0 || token.startsWith("'")) return 0;
  const name = token.slice(0, colon).toUpperCase();
  if (model?.sheets?.some(sheet => sheet.name.toUpperCase() === name)) return 0;
  return point.test(name) || model?.definedNames?.some(d => !d.hidden && d.name?.toUpperCase() === name)
    ? colon + 1 : 0;
}

export function expandReferences(formula, model) {
  if (!/[!#]/.test(formula)) return formula;
  return formula.replace(tokens, (match, book, ref, span, address, anchor) => {
    if (anchor) return "CWSSPILL(" + anchor + ")";
    if (book && match.endsWith("#")) return "#REF!";
    if (book) return "CWSEXTERNAL(" + text(unquote(book)) + "," + text(ref.replaceAll("$", "")) + ")";
    if (!span || rangePrefixLength(span, model)) return match;
    const ids = span
      .split(":")
      .map((name) => model.sheets.findIndex((s) => s.name.toUpperCase() === unquote(name).toUpperCase()));
    if (ids.includes(-1)) return "#REF!";
    return model.sheets
      .slice(Math.min(...ids), Math.max(...ids) + 1)
      .map((s) => quote(s.name) + "!" + address)
      .join(",");
  });
}

// Locate an immediate LAMBDA invocation without splitting literal commas,
// nested calls, quoted sheet names or array constants.
function immediateCalls(source) {
  const stack = [];
  for (const match of source.matchAll(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\bLAMBDA\s*\(|[()]/gi)) {
    const i = match.index;
    if (match[0].endsWith("(")) stack.push(match[0].length > 1 ? i : -1);
    else if (match[0] === ")") {
      const start = stack.pop();
      if (!(start >= 0)) continue;
      const next = source.slice(i + 1).match(/^\s*\(\s*/);
      if (!next) continue;
      const rest = source.slice(i + 1 + next[0].length);
      return immediateCalls(
        source.slice(0, start) +
          'CWSINVOKE("",' +
          source.slice(start, i + 1) +
          (rest[0] === ")" ? "" : ",") +
          rest,
      );
    }
  }
  return source;
}

export function compileFunctions(source, model, index) {
  const names = new Map();
  for (const def of model.definedNames || []) {
    if (def.sheetIndex != null && def.sheetIndex !== index) continue;
    if (!/^=?\s*(?:_xlfn\.)?LAMBDA\s*\(/i.test(def.refersTo)) continue;
    const key = def.name.toUpperCase();
    if (def.sheetIndex != null || !names.has(key)) names.set(key, def.refersTo.replace(/^=/, ""));
  }
  const expand = (formula, active) => {
    return formula.replace(
      /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\p{L}\p{N}_.])(?:_xlfn\.)?(?:_xlws\.)?(?:_xlpm\.)?([\p{L}_][\p{L}\p{N}_.]*)(\s*\()?/giu,
      (token, name, paren, offset) => {
        if (!name) return token;
        const key = name.toUpperCase();
        if (names.has(key) && !active.has(key) && formula[offset + token.length] !== "!") {
          const body = expand(names.get(key), new Set([...active, key]));
          if (!paren) return "CWSNAMED(" + text(key) + "," + body + ")";
          return (
            "CWSINVOKE(" +
            text(key) +
            "," +
            body +
            (/^\s*\)/.test(formula.slice(offset + token.length)) ? "" : ",")
          );
        }
        const binding = paren && boundService(key, model);
        if (binding) return binding;
        if (paren && key === "ANCHORARRAY") return "CWSSPILL(";
        if (paren && key === "SINGLE" && /^_xlfn\./i.test(token)) return "CWSSINGLE(";
        return name + (paren || "");
      },
    );
  };
  const expanded = escapeLocalNames(expand(source, new Set()));
  const result = /LAMBDA/i.test(expanded) ? immediateCalls(expanded) : expanded;
  // Dynamic dimensions are only known after the inner expression runs.
  if (
    graphArrayCall(result) ||
    /^=\s*LET\s*\(/i.test(result) ||
    (/^=\s*(?:CWSSPILL|CWSEXTERNAL|CWSINVOKE|IFERROR|IFNA)\s*\(/i.test(result) &&
      containsMatrixCall(result))
  )
    return "=CWSMATRIX(" + result.slice(1) + ")";
  return result;
}

export function exportSpillReferences(source) {
  return source.includes("#")
    ? source.replace(tokens, (match, book, address, span, area, anchor) =>
        anchor || (book && match.endsWith("#")) ? "_xlfn.ANCHORARRAY(" + match.slice(0, -1) + ")" : match,
      )
    : source;
}

const localQualifier = new RegExp(
  literal + "|" + qualifier + "!|(?<![\\p{L}\\p{N}_.!$])(" + sheet + "(?::" + sheet + ")?)!|\\[[^\\]]*\\]",
  "gu",
);
// Bind every qualifier in one pass. Removing only the sheet prefix could
// turn a deleted range into a new local reference or leave a dangling colon.
const referenceAfterBang = new RegExp(
  "(?:" + spanArea + ")(?![\\p{L}\\p{N}_.])#?|#REF!|[\\p{L}\\p{M}\\p{N}_.\\\\]+", "iuy",
);
export function mapFormulaSheets(source, resolve, model) {
  if (typeof source !== "string" || !source.includes("!")) return source;
  const tokens = new RegExp(localQualifier);
  let match, last = 0, out = "";
  while ((match = tokens.exec(source))) {
    if (!match[1] || source[match.index - 1] === "#") continue;
    const prefix = rangePrefixLength(match[1], model);
    const names = match[1].slice(prefix).split(":").map(unquote);
    const mapped = resolve(names);
    if (mapped === undefined) continue;
    out += source.slice(last, match.index + prefix);
    if (mapped?.length) {
      out += quote(mapped.join(":")) + "!";
    } else {
      referenceAfterBang.lastIndex = tokens.lastIndex;
      if (referenceAfterBang.test(source)) tokens.lastIndex = referenceAfterBang.lastIndex;
      const spec = structuredReferenceTokenAt(source, tokens.lastIndex);
      if (spec) tokens.lastIndex = spec.end;
      out += "#REF!";
    }
    last = tokens.lastIndex;
  }
  return last ? out + source.slice(last) : source;
}
export function renameFormulaSheet(source, from, to) {
  const same = n => n.toUpperCase() === from.toUpperCase();
  return mapFormulaSheets(source, names => names.some(same) ? names.map(n => same(n) ? to : n) : undefined);
}
