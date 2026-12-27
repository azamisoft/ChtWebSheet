// Resolve in the calculation graph only. The original expression, including
// name scope and spelling, stays in the editor and the XLSX. A named scalar
// formula (even one that currently returns a number) is not an address.
const identifier = String.raw`[\p{L}\p{M}\p{N}_.\\]+`;
const sheet = "(?:'(?:[^']|'')+'|" + identifier + ")";
const cell = String.raw`\$?[A-Z]{1,3}\$?[1-9]\d{0,6}`;
const a1 = new RegExp("^(?:" + sheet + "!)?" + cell + "(?::" + cell + ")?$", "iu");
const operand = new RegExp("^(?:(" + sheet + ")!)?(" + identifier + ")$", "u");
const tokens = new RegExp(
  /"(?:[^"]|"")*"|\[[^\]]*\]|\{[^}]*\}|[(),;]/.source +
    "|(?<![\\p{L}\\p{M}\\p{N}_.$!])(?:" +
    sheet +
    "!)?" +
    identifier +
    "(?![\\p{L}\\p{M}\\p{N}_.!])|'(?:[^']|'')*'",
  "gu",
);

function lookup(aliases, scope, qualifier, key) {
  if (qualifier) {
    const sheetName = qualifier.replace(/^'|'$/g, "").replaceAll("''", "'").toLocaleLowerCase("ja-JP");
    return aliases.bySheetDisplayName.get(sheetName)?.get(key);
  }
  return aliases.bySheetName.get(scope)?.get(key) ?? aliases.byName.get(key);
}

export const namedArea = (text) => a1.test(text);

export function namedOperand(formula) {
  if (typeof formula !== "string" || !formula.startsWith("=")) return false;
  const name = formula.slice(1).trim();
  return operand.test(name) && !namedArea(name);
}

// Bind each reference in its own scope before substituting it into a
// reader. Keep constants, arithmetic, and cycles on the scalar name path.
export function indexNamedAddresses(aliases, compile) {
  const addresses = new Map();
  // A consumer such as SUM(INDIRECT(...)) needs the same graph edges,
  // but must not become an address accepted by another INDIRECT.
  const expressions = aliases.expressions = new Map();
  const visited = new Set();
  function resolve(key) {
    if (visited.has(key)) return expressions.get(key);
    visited.add(key);
    const raw = aliases.references.get(key)?.trim();
    if (!raw) return;
    const index = aliases.scopes.get(key);
    const expand = (expression) => rewriteNames(expression, (token, qualifier, name, scope, call) => {
      if (scope || call) return token;
      const alias = lookup(aliases, index, qualifier, name);
      if (aliases.functions?.has(alias?.toUpperCase())) return token;
      return alias ? (resolve(alias.toUpperCase()) ?? alias) : token;
    });
    const value = a1.test(raw) ? raw : compile ? compile(raw, index, expand) : expand(raw);
    if (!value || (!compile && !a1.test(value))) return;
    if (typeof value === "string") addresses.set(key, value);
    const body = addresses.get(key) ?? "(" + value.expression + ")";
    expressions.set(key, body);
    return body;
  }
  for (const key of aliases.references.keys()) resolve(key);
  return addresses;
}

export function namedAddress(aliases, index, name) {
  const key = lookup(aliases, index, null, name.toUpperCase());
  return key && aliases.addresses.get(key.toUpperCase());
}

export function compileDefinedNames(source, aliases, sheetIndex) {
  if (!aliases?.byKey?.size || typeof source !== "string" || !source.startsWith("=")) return source;
  return rewriteNames(source, (token, qualifier, key, scope, call) => {
    if (scope || call) return token;
    const alias = lookup(aliases, sheetIndex, qualifier, key);
    if (aliases.functions?.has(alias?.toUpperCase())) return token;
    return alias ? ((aliases.expressions ?? aliases.addresses).get(alias.toUpperCase()) ?? alias) : token;
  });
}

const lambda = /^=?\s*(?:_xlfn\.)?LAMBDA\s*\(/i;
export const isNamedLambda = (value) => lambda.test(value);

// A function body belongs to its definition, while its arguments belong
// to the caller. Bind free names before inserting the body so a caller's
// local variables cannot capture references from a different worksheet.
export function expandNamedFunctions(source, aliases, index) {
  if (!aliases?.functions?.size) return source;
  const active = new Set();
  function expand(formula, owner) {
    let out = "", last = 0;
    rewriteNames(formula, (token, qualifier, key, scope, call, start) => {
      if (scope) return token;
      const id = lookup(aliases, owner, qualifier, key)?.toUpperCase();
      const definition = aliases.functions.get(id);
      if (!definition) return token;
      out += formula.slice(last, start);
      last = start + token.length;
      // Recursive invocations are bound to the current closure at runtime.
      if (active.has(id)) {
        out += id;
        return token;
      }
      active.add(id);
      const sheet = aliases.scopes.get(id);
      const body = expand(compileDefinedNames("=" + definition, aliases, sheet).slice(1), sheet);
      active.delete(id);
      if (call) {
        last = formula.indexOf("(", last) + 1;
        out += 'CWSINVOKE("' + id + '",' + body + (/^\s*\)/.test(formula.slice(last)) ? "" : ",");
      } else out += 'CWSNAMED("' + id + '",' + body + ")";
      return token;
    });
    return last ? out + formula.slice(last) : formula;
  }
  return expand(source, index);
}

// Classify only actual uses at the source. A sheet-local binding can
// travel with a sheet qualifier. A bare workbook name shadowed by the
// destination would require a file qualifier that cannot survive Save As.
export function planMovedNames(definitions, from, to, cells) {
  if (from === to || !definitions?.length) return {};
  const locals = new Map();
  const target = new Set();
  const workbook = new Map();
  for (const definition of definitions) {
    if (!definition?.name || definition.hidden) continue;
    const key = definition.name.toUpperCase();
    if (definition.scope !== "sheet") workbook.set(key, isNamedLambda(definition.refersTo));
    else if (definition.sheetIndex === from) locals.set(key, isNamedLambda(definition.refersTo));
    else if (definition.sheetIndex === to) target.add(key);
  }
  const conflicts = new Set([...target].filter(key => workbook.has(key) && !locals.has(key)));
  if (conflicts.size) {
    for (const cell of cells) {
      if (!cell?.formula) continue;
      let conflict;
      rewriteNames(cell.formula, (token, qualifier, key, scope, call) => {
        if (!qualifier && !scope && conflicts.has(key) && (!call || workbook.get(key))) conflict ??= token;
        return token;
      });
      if (conflict) return { conflict };
    }
  }
  return { locals };
}

// A cut carries the referring sheet's local name, even when the target
// has a definition with the same spelling. Do not qualify LET parameters,
// built-in calls, strings, external qualifiers or structured fields.
export function qualifyMovedNames(source, prefix, names) {
  if (!names?.size || !source) return source;
  return rewriteNames(source, (token, qualifier, key, scope, call) =>
    !qualifier && !scope && names.has(key) && (!call || names.get(key)) ? prefix + token : token);
}

// Only escape identifiers in the calculation graph. The parser reserves
// the OFFSET prefix and accepts ASCII names for LET and LAMBDA bindings.
export function escapeLocalNames(source) {
  if (!/(?:LET|LAMBDA)\s*\(/i.test(source)) return source;
  return rewriteNames(source, (token, qualifier, key, scope, call, offset, optional) => {
    if (!scope) return token;
    const escaped = /^(?:OFFSET.|CWSVAR_)|[^\x00-\x7f]/i.test(key)
      ? "CWSVAR_" + Array.from(key, c => c.codePointAt(0).toString(16)).join("_")
      : key;
    return optional ? "_xlop." + escaped : escaped === key ? token : escaped;
  });
}

// Use the same scope walk in both directions. An initializer can read
// the outer name. A qualified name or quoted text is never a parameter.
export function lexicalParameters(source, output, missing) {
  if (!/\b(?:_xlfn\.)?(?:LAMBDA|LET)\s*\(/i.test(source)) return source;
  return rewriteNames(source, (token, qualifier, key, scope, call, offset, optional) => {
    if (!scope) return token;
    const name = (optional && token.startsWith("[") ? token.slice(1, -1) : token)
      .replace(/^(?:_xl(?:pm|op)\.)+/i, "");
    if (!output) return optional ? "[" + name + "]" : name;
    const encoded = (optional ? "_xlop." : "_xlpm.") + name;
    if (token !== encoded) missing?.(scope);
    return encoded;
  });
}

// Removing a worksheet also invalidates calls to its local functions.
// Consume the argument list as part of that operand, keeping IFERROR and
// any surrounding operators. Ignore parentheses in strings and fields.
export function namedCallEnd(source, start) {
  const open = /^\s*\(/.exec(source.slice(start));
  if (!open) return start;
  const scan = new RegExp(tokens);
  scan.lastIndex = start + open[0].length;
  let depth = 1;
  for (let match; (match = scan.exec(source)); ) {
    if (match[0] === "(") depth++;
    if (match[0] === ")" && --depth === 0) return scan.lastIndex;
  }
  return start;
}

function rewriteNames(source, replace) {
  const stack = [];
  let nextCall;
  return source.replace(tokens, (token, offset) => {
    if (token === "(") {
      stack.push({ name: nextCall, argument: 0, start: offset + 1 });
      nextCall = null;
      return token;
    }
    const frame = stack.at(-1);
    if (token === ")") stack.pop();
    if ((token === "," || token === ";") && frame) {
      frame.start = offset + 1;
      frame.argument++;
      if (frame.pending && (frame.name === "LAMBDA" || frame.argument % 2 === 0)) {
        (frame.bound ??= new Set()).add(frame.pending);
        frame.pending = null;
      }
    }
    // [arg] is a declaration only in a LAMBDA parameter slot. Table
    // selectors, including the final expression [arg], stay opaque.
    const rest = source.slice(offset + token.length);
    const optional = frame?.name === "LAMBDA" && !source.slice(frame.start, offset).trim() &&
      /^\s*[,;]/.test(rest) && (token.startsWith("[") || /^_xlop\./i.test(token));
    const match = operand.exec(optional && token.startsWith("[") ? token.slice(1, -1) : token);
    if (!match) return token;
    const [, qualifier, name] = match;
    const key = name.replace(/^(?:_xl(?:pm|op)\.)+/i, "").toUpperCase();
    const call = /^\s*\(/.test(rest);
    if (call) nextCall = key.replace(/^_XLFN\./, "");
    if (rest.startsWith("[") || source[offset - 1] === "]") return token;
    if (!qualifier) {
      // A LET binding becomes visible after its initializer. Its own
      // initializer may still read an outer definition with the same name.
      if (
        (frame?.name === "LAMBDA" || (frame?.name === "LET" && frame.argument % 2 === 0)) &&
        !source.slice(frame.start, offset).trim() &&
        /^\s*[,;]/.test(rest)
      ) {
        frame.pending = key;
        return replace(token, qualifier, key, frame.name, call, offset, optional);
      }
      for (let i = stack.length - 1; i >= 0; i--)
        if (stack[i].bound?.has(key)) return replace(token, qualifier, key, stack[i].name, call);
    }
    return replace(token, qualifier, name.toUpperCase(), null, call, offset);
  });
}
