// Workbook-scoped identities are case insensitive. Preserve the spelling of
// each legal name in the file, including non-ASCII leading letters.
export const tableKey = (name) => String(name ?? "").toLocaleLowerCase("ja-JP");
export function tableIdentifier(value) {
  const chars = Array.from(String(value || "Table1"));
  const base = chars
    .map((ch, i) => ((i ? /[\p{L}\p{M}\p{N}_.]/u : /[\p{L}_\\]/u).test(ch) ? ch : "_"))
    .join("");
  const cell = /^([a-z]{1,3})([1-9]\d{0,6})$/i.exec(base);
  const address =
    cell &&
    +cell[2] <= 1048576 &&
    [...cell[1].toUpperCase()].reduce((v, c) => v * 26 + c.charCodeAt(0) - 64, 0) <= 16384;
  return Array.from(address || /^(?:[rc]|r\d*c\d*)$/i.test(base) ? "Table_" + base : base)
    .slice(0, 255)
    .join("");
}
export function uniqueTableIdentifier(value, used) {
  const base = tableIdentifier(value);
  let name = base;
  for (let i = 2; used.has(tableKey(name)); i++) {
    const suffix = "_" + i;
    name =
      Array.from(base)
        .slice(0, 255 - suffix.length)
        .join("") + suffix;
  }
  used.add(tableKey(name));
  return name;
}

export function structuredReferenceTokenAt(formula, start) {
  if (formula[start] !== "[") return null;
  let depth = 0;
  for (let i = start; i < formula.length; i++) {
    if (formula[i] === "'") {
      i++;
      continue;
    }
    if (formula[i] === "[") depth++;
    if (formula[i] === "]" && --depth === 0) return { text: formula.slice(start, i + 1), end: i + 1 };
  }
  return null;
}

// Consume complete tokens so a column called Fee in another table, a
// quoted literal, a sheet qualifier or an external book cannot be rebound.
export function transformTableReferences(text, visit, consumeQualifier = false) {
  if (typeof text !== "string") return text;
  const tokens = /"(?:[^"]|"")*"|'(?:[^']|'')*'!|(?:[\p{L}\p{M}\p{N}_.\\]+)!|[\p{L}\p{M}\p{N}_.\\]+|\[/gu;
  let out = "",
    last = 0,
    match;
  while ((match = tokens.exec(text))) {
    const name = match[0];
    if (name.startsWith('"') || name.endsWith("!")) continue;
    const local = name === "[";
    const start = match.index;
    const spec = structuredReferenceTokenAt(text, local ? start : tokens.lastIndex);
    if (spec) tokens.lastIndex = spec.end;
    if (local && !spec) continue;
    if (!spec && /^\s*\(/.test(text.slice(tokens.lastIndex))) continue;
    if (local && /^(?:[\p{L}\p{N}_.]+!|[\p{L}\p{N}_.]+\[)/u.test(text.slice(tokens.lastIndex))) continue;
    const qualifier =
      text[start - 1] === "!" ? text.slice(0, start).match(/('(?:[^']|'')+'|[\p{L}\p{M}\p{N}_.]+)!$/u) : null;
    if (qualifier && (qualifier[1].includes("[") || text[qualifier.index - 1] === "]")) continue;
    if (text[start - 1] === "]" || text[start - 1] === "$") continue;
    const next = visit(
      local ? "" : name,
      spec?.text || "",
      qualifier?.[1].replace(/^'|'$/g, "").replaceAll("''", "'"),
    );
    if (next == null) continue;
    out +=
      text.slice(last, (consumeQualifier || next === "#REF!") && qualifier ? qualifier.index : start) + next;
    last = tokens.lastIndex;
  }
  return last ? out + text.slice(last) : text;
}

// A table used without a specifier denotes the data body. Explicit #Data
// also prevents other readers from counting the header as a record.
export function explicitTableData(text, model) {
  if (typeof text !== "string" || !model?.sheets?.some((s) => s.tables?.length)) return text;
  let owners;
  return transformTableReferences(text, (name, spec, qualifier) => {
    if (!name || spec) return;
    if (!owners) {
      owners = new Map();
      for (const sheet of model.sheets)
        for (const t of sheet.tables || []) {
          if (!t.range || t.pivotSource || t.pivotNative) continue;
          for (const n of [t.name, t.displayName]) if (n) owners.set(tableKey(n), sheet.name);
        }
    }
    const owner = owners.get(tableKey(name));
    if (owner && (!qualifier || tableKey(qualifier) === tableKey(owner))) return name + "[#Data]";
  });
}
