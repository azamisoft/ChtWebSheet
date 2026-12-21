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

// Resolve names that point to other names, keeping constants and cycles on
// the regular named-expression path. Alias keys are unique across sheets.
export function indexNamedAddresses(aliases) {
  const addresses = new Map();
  for (const key of aliases.references.keys()) {
    let current = key;
    const seen = new Set();
    while (!seen.has(current)) {
      seen.add(current);
      const expression = aliases.references.get(current)?.trim();
      if (!expression) break;
      if (a1.test(expression)) {
        addresses.set(key, expression);
        break;
      }
      const match = operand.exec(expression);
      if (!match) break;
      const alias = lookup(aliases, aliases.scopes.get(current), match[1], match[2].toUpperCase());
      if (!alias) break;
      current = alias.toUpperCase();
    }
  }
  return addresses;
}

export function compileDefinedNames(source, aliases, sheetIndex) {
  if (!aliases?.byKey?.size || typeof source !== "string" || !source.startsWith("=")) return source;
  return rewriteNames(source, (token, qualifier, key, scope, call) => {
    if (scope || call) return token;
    const alias = lookup(aliases, sheetIndex, qualifier, key);
    return alias ? (aliases.addresses.get(alias.toUpperCase()) ?? alias) : token;
  });
}

// Excel stores LAMBDA declarations and references with _xlpm. Keep
// literals, table fields, qualified names and shadowing LET bindings intact.
export function lambdaParameters(source, output) {
  if (!/\b(?:_xlfn\.)?LAMBDA\s*\(/i.test(source)) return source;
  return rewriteNames(source, (token, qualifier, key, scope) => {
    if (scope !== "LAMBDA") return token;
    if (output) return /^_xlpm\./i.test(token) ? token : "_xlpm." + token;
    return token.replace(/^_xlpm\./i, "");
  });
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
    const match = operand.exec(token);
    if (!match) return token;
    const [, qualifier, name] = match;
    const key = name.replace(/^_xlpm\./i, "").toUpperCase();
    const rest = source.slice(offset + token.length);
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
        return replace(token, qualifier, key, frame.name, call);
      }
      for (let i = stack.length - 1; i >= 0; i--)
        if (stack[i].bound?.has(key)) return replace(token, qualifier, key, stack[i].name, call);
    }
    return replace(token, qualifier, name.toUpperCase(), null, call);
  });
}
