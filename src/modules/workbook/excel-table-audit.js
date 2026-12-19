import { invalidFunctionSpelling, functionSpelling } from "../formula/function-spelling.js";
import { child, children, relativePart, relsPath } from "./excel-xml.js";

// Bind through the sheet's relationships. Table part numbering can change
// after an insertion and is not an identity. Check worksheet header values
// separately from the table fields (Excel can replace one with the other).
export async function verifySheetTables(zip, sheet, index, source, loss, columnName, parse) {
  const tables = (sheet.tables || []).filter((t) => t.range && !t.pivotSource && !t.pivotNative);
  if (!tables.length) return;
  const path = "xl/worksheets/sheet" + (index + 1) + ".xml";
  const rels = await zip.file(relsPath(path))?.async("text");
  const ids = new Set([...source.matchAll(/<(?:\w+:)?tablePart\b[^>]*?\br:id="([^"]+)"/g)].map((m) => m[1]));
  const actual = [];
  if (rels)
    for (const rel of children(parse(rels), "Relationship")) {
      if (!ids.has(rel.getAttribute("Id")) || !rel.getAttribute("Type")?.endsWith("/table")) continue;
      const target = relativePart(path, rel.getAttribute("Target"));
      const text = await zip.file(target)?.async("text");
      if (text) actual.push(parse(text));
    }
  for (const table of tables) {
    const { top, left, bottom, right } = table.range;
    const address = columnName(left) + top;
    const ref = address + ":" + columnName(right) + bottom;
    const name = table.name || table.displayName;
    const hit =
      actual.find((t) => name && t.getAttribute("name") === name) ??
      actual.find((t) => t.getAttribute("ref") === ref);
    if (!hit) {
      loss(address, "table missing");
      continue;
    }
    actual.splice(actual.indexOf(hit), 1);
    const header = table.showHeaderRow !== false;
    const fields = children(child(hit, "tableColumns"), "tableColumn");
    if (
      hit.getAttribute("ref") !== ref ||
      fields.length !== right - left + 1 ||
      (table.columns?.length && table.columns.length !== fields.length) ||
      (hit.getAttribute("headerRowCount") !== "0") !== header ||
      (hit.getAttribute("totalsRowCount") === "1") !== (table.showTotalsRow === true)
    )
      loss(address, "table bounds");
    if (
      name &&
      /^[a-z_][\w.]{0,239}$/i.test(name) &&
      !/^[a-z]{1,3}\d+$/i.test(name) &&
      hit.getAttribute("name") !== name
    )
      loss(address, "table name");
    for (const [i, field] of fields.entries()) {
      const key = columnName(left + i) + top;
      const metadata = table.columns?.[i];
      const expected = metadata?.name;
      const value = sheet.cells?.[top + ":" + (left + i)]?.raw;
      const actualName = field.getAttribute("name");
      if (expected && actualName !== expected) loss(key, "table field");
      if (header && expected && String(value ?? "") !== expected) loss(key, "table header");
      for (const tag of ["calculatedColumnFormula", "totalsRowFormula"]) {
        const formula = child(field, tag)?.textContent;
        const planned = metadata?.[tag];
        if (
          (formula && invalidFunctionSpelling(formula)) ||
          (planned && functionSpelling(String(planned).replace(/^=/, ""), "xlsx") !== formula)
        )
          loss(key, "table " + tag);
      }
    }
  }
}
