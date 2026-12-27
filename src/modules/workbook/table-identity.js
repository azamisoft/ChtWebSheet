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
// The name a request gives a table, made legal, or "" when it has no letter or
// digit. Letters of any script stay, so "受注Table" and "集計Table" are two
// names. The server has the same rule: cws_agent_table_name() of the Agent's API.
export function requestedTableName(value) {
  const text = String(value ?? "").trim();
  return /[\p{L}\p{N}]/u.test(text) ? tableIdentifier(text.replace(/\s+/g, "_")) : "";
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

// Keep escaped names and current-row selectors identical across calculation,
// structural edits and the Excel array-context scanner.
export function parseStructuredReferenceSpec(token) {
  const inner = String(token || "").slice(1, -1).trim();
  if (!inner) return null;
  // In [Rate, Local] the comma belongs to the field. Lists of fields
  // and row selectors use nested brackets, as in [[#Data],[Qty]].
  const parts = inner.startsWith("[") ? splitStructuredReferenceParts(inner) : [inner];
  if (parts.some(part => !part.trim())) return null;
  const spec = { rowKind: "", rowKinds: [], currentRow: false, colStart: "", colEnd: "" };
  for (const part of parts) {
    const raw = part.trim();
    if (spec.colStart) return null;
    const currentRowRange = structuredReferenceCurrentRowColumnRangePart(raw);
    const range = currentRowRange || structuredReferenceColumnRangePart(raw);
    if (range) {
      if (currentRowRange) {
        spec.currentRow = true;
        spec.rowKind = "thisRow";
      }
      spec.colStart = cleanStructuredReferencePart(range.start);
      spec.colEnd = cleanStructuredReferencePart(range.end);
      // Missing endpoints are not the unqualified "all columns" selector.
      if (!spec.colStart || !spec.colEnd) return null;
      continue;
    }
    const wrappedCurrentRowColumn = structuredReferenceWrappedCurrentRowColumnPart(raw);
    if (wrappedCurrentRowColumn != null) {
      spec.currentRow = true;
      spec.rowKind = "thisRow";
      spec.colStart = cleanStructuredReferencePart(wrappedCurrentRowColumn);
      if (!spec.colStart) return null;
      spec.colEnd = spec.colStart;
      continue;
    }
    const escaped = structuredReferencePartHasEscapedSpecial(raw);
    let item = cleanStructuredReferencePart(raw);
    if (!item) return null;
    if (/^@\[(.*)\]$/.test(item)) item = item.replace(/^@\[(.*)\]$/, "@$1");
    if (!escaped && item.startsWith("@")) {
      spec.currentRow = true;
      spec.rowKind = "thisRow";
      spec.colStart = cleanStructuredReferencePart(item.slice(1));
      if (!spec.colStart && raw !== "@") return null;
      spec.colEnd = spec.colStart;
      continue;
    }
    const normalized = item.replace(/^'/, "").toLocaleLowerCase("ja-JP");
    if (!escaped && normalized === "#all") {
      spec.rowKind = "all";
      spec.rowKinds = ["all"];
    } else if (!escaped && normalized === "#data") {
      spec.rowKind = "data";
      spec.rowKinds.push("data");
    } else if (!escaped && normalized === "#headers") {
      spec.rowKind = "headers";
      spec.rowKinds.push("headers");
    } else if (!escaped && normalized === "#totals") {
      spec.rowKind = "totals";
      spec.rowKinds.push("totals");
    }
    else if (!escaped && normalized === "#this row") {
      spec.rowKind = "thisRow";
      spec.rowKinds = ["thisRow"];
      spec.currentRow = true;
    } else if (!spec.colStart) {
      spec.colStart = item;
      spec.colEnd = item;
    }
  }
  return spec;
}

export function splitStructuredReferenceParts(inner) {
  const normalized = String(inner || "").trim();
  const parts = [];
  let start = 0;
  let depth = 0;
  for (let index = 0; index < normalized.length; index += 1) {
    const char = normalized[index];
    if (char === "'" && index + 1 < normalized.length) {
      index += 1;
      continue;
    }
    if (char === "[") depth += 1;
    else if (char === "]") depth -= 1;
    else if (char === "," && depth === 0) {
      parts.push(normalized.slice(start, index));
      start = index + 1;
    }
  }
  parts.push(normalized.slice(start));
  return parts;
}

export function cleanStructuredReferencePart(part) {
  let text = String(part || "").trim();
  if (text.startsWith("[") && text.endsWith("]") && structuredReferenceTokenAt(text, 0)?.end === text.length) {
    text = text.slice(1, -1).trim();
  }
  return unescapeStructuredReferencePart(text);
}

export function unescapeStructuredReferencePart(part) {
  return String(part || "").replace(/'([\[\]#'@])/g, "$1");
}

export function structuredReferencePartHasEscapedSpecial(part) {
  let text = String(part || "").trim();
  if (text.startsWith("[") && text.endsWith("]") && structuredReferenceTokenAt(text, 0)?.end === text.length) {
    text = text.slice(1, -1).trim();
  }
  return /'[\[\]#'@]/.test(text);
}

export function structuredReferenceColumnRangePart(part) {
  const text = String(part || "").trim();
  const first = structuredReferenceTokenAt(text, 0);
  if (!first) return null;
  const middle = text.slice(first.end).trimStart();
  if (!middle.startsWith(":")) return null;
  const afterColonOffset = first.end + text.slice(first.end).length - middle.length + 1;
  const afterColon = text.slice(afterColonOffset).trimStart();
  const secondOffset = afterColonOffset + text.slice(afterColonOffset).length - afterColon.length;
  const second = structuredReferenceTokenAt(text, secondOffset);
  if (!second || text.slice(second.end).trim()) return null;
  return {
    start: first.text.slice(1, -1),
    end: second.text.slice(1, -1),
  };
}

export function structuredReferenceCurrentRowColumnRangePart(part) {
  const text = String(part || "").trim();
  if (!text.startsWith("@")) return null;
  return structuredReferenceColumnRangePart(text.slice(1).trimStart());
}

export function structuredReferenceWrappedCurrentRowColumnPart(part) {
  const text = String(part || "").trim();
  if (!text.startsWith("@")) return null;
  const columnText = text.slice(1).trimStart();
  const token = structuredReferenceTokenAt(columnText, 0);
  if (!token || token.end !== columnText.length) return null;
  return token.text.slice(1, -1);
}
