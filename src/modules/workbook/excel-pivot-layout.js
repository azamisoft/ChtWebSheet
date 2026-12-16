import { add, child, children, xml, relativePart } from "./excel-xml.js";
import { bounded, intersects, reportStamp, validLayout, initialLayout } from "./pivot-layout.js";
import { nativePivotPlan } from "./excel-pivot-writer.js";
import { decodeRange } from "../ui/help-and-utilities.js";

const namespace = "urn:chtec:cws:pivot-layout:1";
const uri = "{939AC294-8328-4F28-ABB7-005F133E9D72}";

// Ordinary Excel tables cannot store linked CWS filters. Keep their visible
// cells portable, with an ignorable extension for reopening in CWS.
export function writePivotLayouts(root, sheet, plans) {
  const saved = [];
  for (const table of sheet.tables || []) {
    if (
      !table.pivotSource ||
      (table.pivotNative && !table.pivotLayout) ||
      plans?.some((p) => p.destination === sheet.name && p.tableId === table.id)
    )
      continue;
    const { pivotSource, pivotLayout, range, pivotStamp } = table;
    if (!pivotStamp || !bounded(range, sheet) || reportStamp(sheet, range) !== pivotStamp) continue;
    saved.push({ pivotSource, pivotLayout: pivotLayout || initialLayout(pivotSource), range, pivotStamp });
  }
  if (!saved.length) return;
  const list = child(root, "extLst") || add(root, "extLst");
  const ext = add(list, "ext", { uri });
  const entry = root.ownerDocument.createElementNS(namespace, "cws:reports");
  entry.textContent = JSON.stringify(saved);
  ext.appendChild(entry);
}

function same(a, b) {
  return ["top", "bottom", "left", "right"].every((k) => a[k] === b[k]);
}

export function readPivotLayouts(root, sheet, model) {
  const node = children(child(root, "extLst"), "ext").find((e) => e.getAttribute("uri") === uri);
  const entry = child(node, "reports");
  if (entry?.namespaceURI !== namespace) return;
  try {
    for (const { pivotSource, pivotLayout, range, pivotStamp } of JSON.parse(entry.textContent)) {
      const source = model.sheets.find((s) => s.name === pivotSource.sheet);
      const table = sheet.tables?.find((t) => t.range && same(t.range, range));
      if (
        !table ||
        !source ||
        source === sheet ||
        !bounded(range, sheet) ||
        !bounded(pivotSource.range, source) ||
        !validLayout(pivotLayout, pivotSource.range.right - pivotSource.range.left + 1) ||
        reportStamp(sheet, range) !== pivotStamp
      )
        throw Error("Stale pivot layout");
      Object.assign(table, { pivotSource, pivotLayout, pivotStamp });
    }
  } catch {
    model.excelWarnings.push("pivot");
  }
}

// Only adopt a local native report when we can reproduce its displayed
// values and grouping. Other caches and native slicers remain opaque.
export function adoptLocalPivots(model) {
  const saved = model.excelPivots;
  if (!saved) return;
  const parts = new Map(saved.parts.map((p) => [p.path, p]));
  const linked = new Set();
  for (const part of saved.parts) {
    if (!/\/(?:slicer|timeline)Caches\//.test(part.path)) continue;
    const tables = child(xml(part.source), "pivotTables");
    if (!tables) return;
    for (const item of children(tables)) linked.add(item.getAttribute("name"));
  }
  for (const owner of saved.owners) {
    const sheet = model.sheets.find((s) => s.name === owner.name);
    if (!sheet) continue;
    for (const binding of owner.links.filter((b) => b.type.endsWith("/pivotTable"))) {
      const part = parts.get(binding.target);
      if (!part?.links) continue;
      const def = xml(part.source);
      if (linked.has(def.getAttribute("name")) || child(def, "pivotFilters") || child(def, "pageFields"))
        continue;
      const cache = children(xml(part.links)).find((x) =>
        x.getAttribute("Type")?.endsWith("/pivotCacheDefinition"),
      );
      if (!cache) continue;
      const src = child(
        child(xml(parts.get(relativePart(part.path, cache.getAttribute("Target"))).source), "cacheSource"),
        "worksheetSource",
      );
      const from = decodeRange(src?.getAttribute("ref")?.replaceAll("$", ""));
      const range = decodeRange(child(def, "location")?.getAttribute("ref")?.replaceAll("$", ""));
      const measures = children(child(def, "dataFields"));
      const fields = children(child(def, "rowFields"));
      if (
        !src ||
        !from ||
        !range ||
        fields.length !== 1 ||
        fields[0].getAttribute("x") !== "0" ||
        measures.length !== 2 ||
        measures[0].getAttribute("fld") !== "0" ||
        measures[0].getAttribute("subtotal") !== "count" ||
        (measures[1].getAttribute("subtotal") || "sum") !== "sum" ||
        !bounded(range, sheet) ||
        sheet.tables?.some((t) => t.range && intersects(t.range, range))
      )
        continue;
      const pivotSource = {
        sheet: src.getAttribute("sheet"),
        range: from,
        valueIndex: Number(measures[1].getAttribute("fld")),
      };
      const table = {
        pivotSource,
        range,
        name: def.getAttribute("name"),
        id: part.path,
        pivotNative: part.path,
        showHeaderRow: true,
        showFilterButton: false,
        style: "PivotStyleMedium9",
      };
      if (!nativePivotPlan(model, sheet, table)) continue;
      table.pivotStamp = reportStamp(sheet, range);
      (sheet.tables ??= []).push(table);
    }
  }
}

// Edited native reports are written once, either by the native writer or
// as a table with a CWS extension. Never restore a stale second report over
// the new cells. Keep the original workbook cache (it may be shared).
export function retainedPivots(model) {
  const saved = model.excelPivots;
  if (!saved) return saved;
  const replaced = new Set(
    model.sheets.flatMap((s) =>
      (s.tables || [])
        .filter(
          (t) =>
            t.pivotLayout && t.pivotNative && /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(t.pivotNative),
        )
        .map((t) => t.pivotNative),
    ),
  );
  if (!replaced.size) return saved;
  return {
    parts: saved.parts.filter((p) => !replaced.has(p.path)),
    owners: saved.owners.map((o) => ({ ...o, links: o.links.filter((link) => !replaced.has(link.target)) })),
  };
}
