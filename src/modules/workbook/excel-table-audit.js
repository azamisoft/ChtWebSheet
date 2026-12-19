import { totalColumn } from "./table-state.js";
import { tableKey } from "./table-identity.js";
import { invalidFunctionSpelling, functionSpelling } from "../formula/function-spelling.js";
import { child, children, descendants, relativePart, relsPath } from "./excel-xml.js";

// Bind through the sheet's relationships. Table part numbering can change
// after an insertion and is not an identity. Check worksheet header values
// separately from the table fields (Excel can replace one with the other).
export async function verifySheetTables(
  zip,
  sheet,
  index,
  source,
  loss,
  columnName,
  parse,
  serializeFormula,
  owners = new Set(),
) {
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
    const savedName = hit.getAttribute("name") || hit.getAttribute("displayName");
    // Do not reuse the writer's sanitizer to check the original name.
    if (
      name &&
      (savedName !== name || (hit.getAttribute("displayName") || savedName) !== (table.displayName || name))
    )
      loss(address, "table name");
    if (owners.has(tableKey(savedName))) loss(address, "ambiguous table identity");
    owners.add(tableKey(savedName));
    const filter = child(hit, "autoFilter");
    const filterBottom = bottom - (table.showTotalsRow === true ? 1 : 0);
    if (filter && filter.getAttribute("ref") !== address + ":" + columnName(right) + filterBottom)
      loss(address, "table filter bounds");
    if (table.showFilterButton != null && Boolean(filter) !== table.showFilterButton)
      loss(address, "table filter presence");
    if (filter) {
      const buttons = new Map();
      for (const node of children(filter, "filterColumn")) {
        const id = Number(node.getAttribute("colId"));
        if (
          !node.hasAttribute("colId") ||
          !Number.isInteger(id) ||
          id < 0 ||
          id >= fields.length ||
          buttons.has(id)
        )
          loss(address, "table filter field");
        buttons.set(
          id,
          /^(1|true)$/i.test(node.getAttribute("hiddenButton")) ||
            /^(0|false)$/i.test(node.getAttribute("showButton")),
        );
      }
      fields.forEach((_, i) => {
        if (
          (table.autoFilterState || table.showFilterButton != null) &&
          Boolean(buttons.get(i)) !== Boolean(table.autoFilterState?.hiddenButtons?.[left + i])
        )
          loss(columnName(left + i) + top, "table filter button");
      });
    }
    const seen = new Set();
    for (const [i, field] of fields.entries()) {
      const key = columnName(left + i) + top;
      const metadata = totalColumn(sheet, table, i);
      const expected = metadata?.name;
      const value = sheet.cells?.[top + ":" + (left + i)]?.raw;
      const actualName = field.getAttribute("name");
      if (!actualName || seen.has(tableKey(actualName))) loss(key, "table field identity");
      seen.add(tableKey(actualName));
      if (expected && actualName !== expected) loss(key, "table field");
      if (header && expected && String(value ?? "") !== expected) loss(key, "table header");
      if (
        table.showTotalsRow &&
        ((field.getAttribute("totalsRowFunction") || "none") !== (metadata.totalsRowFunction || "none") ||
          (field.getAttribute("totalsRowLabel") || "") !== (metadata.totalsRowLabel || ""))
      ) {
        loss(columnName(left + i) + bottom, "table total binding");
      }
      for (const tag of ["calculatedColumnFormula", "totalsRowFormula"]) {
        const formula = child(field, tag)?.textContent;
        const planned = metadata?.[tag];
        if (
          (formula && invalidFunctionSpelling(formula)) ||
          (formula && !planned && (tag === "calculatedColumnFormula" || table.showTotalsRow)) ||
          (planned &&
            (serializeFormula?.(String(planned).replace(/^=/, "")) ??
              functionSpelling(String(planned).replace(/^=/, ""), "xlsx")) !== formula)
        )
          loss(key, "table " + tag);
      }
    }
  }
  if (actual.length) loss("A1", "unexpected table");
}

// sortState is emitted separately from the table parts. Compare the saved
// body and each key against the model, independently of the XML writer.
export function verifyRecordSort(sheet, source, loss, columnName, parse) {
  const sort = sheet.sortState;
  if (!sort?.range || !sort.keys?.length) return;
  const columns = sort.orientation === "columns";
  const { left, top, bottom, right } = sort.range;
  const first = top + Number(!columns && !!sort.hasHeader);
  const start = left + Number(columns && !!sort.hasHeader);
  const ref = (x, y, endX, endY) => {
    const a = columnName(x) + y,
      b = columnName(endX) + endY;
    return a === b ? a : a + ":" + b;
  };
  const expected = ref(start, first, right, bottom);
  const text = source.match(/<(?:[\w.-]+:)?sortState\b[^>]*>[\s\S]*?<\/(?:[\w.-]+:)?sortState>/)?.[0];
  const node = text && parse(text);
  const flag = (el, name) => /^(1|true)$/i.test(el.getAttribute(name));
  if (
    !node ||
    node.getAttribute("ref") !== expected ||
    flag(node, "columnSort") !== columns ||
    flag(node, "caseSensitive") !== !!sort.caseSensitive
  ) {
    loss(expected, "sort bounds");
    return;
  }
  const keys = children(node, "sortCondition");
  if (
    keys.length !== sort.keys.length ||
    sort.keys.some((key, i) => {
      const actual = keys[i];
      const keyRef = columns ? ref(start, key.row, right, key.row) : ref(key.col, first, key.col, bottom);
      return (
        actual.getAttribute("ref") !== keyRef ||
        flag(actual, "descending") !== (key.direction === "desc") ||
        (actual.getAttribute("sortBy") || "values") !== (key.sortOn || "values")
      );
    })
  )
    loss(expected, "sort keys");
}

// Existing formulas and scalars are checked by the worksheet audit.
// Check the negative space as well, without allocating a cell for every
// absent row of a large calculated column.
export function tableBlankCheck(sheet, columnName, loss) {
  const columns = new Map();
  for (const table of sheet.tables || []) {
    if (!table.range || table.pivotSource || table.pivotNative) continue;
    const { top, bottom, left } = table.range;
    table.columns?.forEach((field, i) => {
      if (!field?.calculatedColumnFormula && !table.showTotalsRow) return;
      const key = columnName(left + i);
      if (!columns.has(key)) columns.set(key, []);
      columns.get(key).push({
        col: left + i,
        start: field.calculatedColumnFormula ? top + (table.showHeaderRow === false ? 0 : 1) : bottom,
        end: bottom,
      });
    });
  }
  if (!columns.size) return;
  return (key, body) => {
    if (!body || !/<(?:[\w.-]+:)?(?:v|f|is)\b/.test(body)) return;
    const match = /^([A-Z]+)(\d+)$/.exec(key);
    if (!match) return;
    const row = Number(match[2]);
    const field = columns.get(match[1])?.find(({ start, end }) => start <= row && row <= end);
    if (!field) return;
    const cell = sheet.cells[row + ":" + field.col];
    if (cell?.raw == null && !cell?.formula && !cell?.hyperlink) loss(key, "table blank exception");
  };
}

// A validation belongs to addresses, not to the last cell copied from a
// table. Compare the final part, including x14 rules, after OOXML patching.
// The first point in sqref is significant for relative formulas.
export function verifyTableRules(sheet, source, block, loss, parse) {
  const expected = block(sheet, false) + block(sheet, true);
  if (!sheet.excelConditions?.length && !expected && !source.includes("dataValidation")) return;
  const root = parse(source.replace(/<(?:\w+:)?sheetData\b[^>]*>[\s\S]*?<\/(?:\w+:)?sheetData\s*>/, "<sheetData/>"));
  if (sheet.excelConditions?.length) {
    // Standard and extended rules may coexist on the same cells. Compare
    // the models used for rendering against the actual saved rule bodies.
    const signature = (range, extended, formulas, points) =>
      JSON.stringify([range.trim().split(/\s+/), extended, formulas, points]);
    const actual = new Map();
    for (const group of descendants(root, "conditionalFormatting")) {
      const ref = child(group, "sqref");
      for (const rule of children(group, "cfRule")) {
        const formulas = children(rule, ref ? "f" : "formula").map(f => f.textContent);
        const points = descendants(rule, "cfvo").filter(p => p.getAttribute("type") === "formula")
          .map(p => p.getAttribute("val") ?? child(p, "f")?.textContent);
        const k = signature(ref?.textContent ?? group.getAttribute("sqref") ?? "", !!ref, formulas, points);
        actual.set(k, (actual.get(k) || 0) + 1);
      }
    }
    for (const group of sheet.excelConditions) for (const rule of group.rules) {
      const points = (rule.points || []).filter(p => p.type === "formula").map(p => p.value);
      if (!rule.formulas.length && !points.length) continue;
      const k = signature(group.ref, !!group.extended, rule.formulas, points);
      if (!actual.get(k)) loss(group.ref, "conditional formatting references");
      else actual.set(k, actual.get(k) - 1);
    }
  }
  const bindings = (root) =>
    descendants(root, "dataValidation")
      .map((rule) => {
        const range = rule.getAttribute("sqref") ?? child(rule, "sqref")?.textContent ?? "";
        const attrs = [...rule.attributes]
          .filter((a) => a.localName !== "sqref" && a.prefix !== "xmlns")
          .map((a) => [a.localName, a.value])
          .sort();
        const formulas = ["formula1", "formula2"].map((key) => child(rule, key)?.textContent ?? "");
        return JSON.stringify([!!rule.prefix, range.trim().split(/\s+/), attrs, formulas]);
      })
      .sort();
  const wanted = bindings(
    parse(
      '<rules xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
        expected +
        "</rules>",
    ),
  );
  const actual = bindings(root);
  if (wanted.length !== actual.length || wanted.some((value, i) => value !== actual[i]))
    loss("sheet", "table validation bindings");
}
