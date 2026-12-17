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
const tokens = new RegExp(
  [
    literal,
    "(?<![\\p{L}\\p{N}_.])(" + qualifier + ")!(" + area + ")",
    "(?<![\\p{L}\\p{N}_.!])(" +
      sheet +
      ":" +
      sheet +
      "|'(?:[^']|'')+:(?:[^']|'')+')!(" +
      spanArea +
      ")(?![\\p{L}\\p{N}_.])",
    "((?:" + sheet + "!)?" + cell + ")#",
    "'(?:[^']|'')*'|\\[[^\\]]*\\]",
  ].join("|"),
  "giu",
);

export function expandReferences(formula, model) {
  if (!/[!#]/.test(formula)) return formula;
  return formula.replace(tokens, (match, book, ref, span, address, anchor) => {
    if (anchor) return "CWSSPILL(" + anchor + ")";
    if (book) return "CWSEXTERNAL(" + text(unquote(book)) + "," + text(ref.replaceAll("$", "")) + ")";
    if (!span) return match;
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
        if (/^OFFSET./i.test(name) && !paren && formula[offset + token.length] !== "!")
          return "CWSVAR_" + name + (paren || "");
        if (paren && key === "ANCHORARRAY") return "CWSSPILL(";
        return name + (paren || "");
      },
    );
  };
  const expanded = expand(source, new Set());
  const result = /LAMBDA/i.test(expanded) ? immediateCalls(expanded) : expanded;
  // Dynamic dimensions are only known after the inner expression runs.
  if (
    /^=\s*(?:CWSSPILL|CWSEXTERNAL|CWSINVOKE|IFERROR|IFNA|LET|MAP|BYROW|BYCOL|SCAN|FILTER|TAKE|DROP|UNIQUE|SORT|SORTBY|VSTACK|HSTACK|TOCOL|TOROW|CHOOSECOLS|CHOOSEROWS|TRANSPOSE|SEQUENCE)\s*\(/i.test(
      result,
    ) &&
    (/\bCWS(?:SPILL|EXTERNAL|INVOKE)\(/i.test(result) ||
      /^=\s*(?:LET|FILTER|TAKE|DROP|UNIQUE)\s*\(/i.test(result) ||
      (/^=\s*SEQUENCE\s*\(/i.test(result) &&
        !/^=\s*SEQUENCE\s*\(\s*\d+\s*(?:\)|,\s*\d*\s*[,\)])/i.test(result)) ||
      /\([^"]*\b(?:FILTER|GROUPBY|PIVOTBY|LET|MAP|TAKE|DROP|UNIQUE|SORT|HSTACK|VSTACK|SEQUENCE)\s*\(/i.test(
        result,
      ))
  )
    return "=CWSMATRIX(" + result.slice(1) + ")";
  return result;
}

export function exportSpillReferences(source) {
  return source.includes("#")
    ? source.replace(tokens, (match, book, address, span, area, anchor) =>
        anchor ? "_xlfn.ANCHORARRAY(" + anchor + ")" : match,
      )
    : source;
}

const localQualifier = new RegExp(
  literal + "|" + qualifier + "!|(?<![\\p{L}\\p{N}_.!])(" + sheet + "(?::" + sheet + ")?)!|\\[[^\\]]*\\]",
  "gu",
);
export function renameFormulaSheet(source, from, to) {
  if (!source?.includes("!")) return source;
  return source.replace(localQualifier, (match, local) => {
    if (!local) return match;
    const names = local.split(":").map(unquote);
    if (!names.some((n) => n.toUpperCase() === from.toUpperCase())) return match;
    return quote(names.map((n) => (n.toUpperCase() === from.toUpperCase() ? to : n)).join(":")) + "!";
  });
}
