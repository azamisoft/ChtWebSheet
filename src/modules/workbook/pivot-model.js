// A local relationship projects lookup columns onto the fact rows. Keep the
// original grain and never expand an ambiguous key into multiple fact rows.
import { add, child, children, serialize, xml } from "./excel-xml.js";
import { itemKey, bounded, tableDataRange } from "./pivot-layout.js";

export function modelTables(model) {
  return model.sheets.flatMap((sheet, i) =>
    (sheet.tables || []).flatMap((t, j) =>
      !t.pivotSource && t.range && t.showHeaderRow !== false
        ? [{ sheet, t, key: i + ":" + (t.id || t.name || j), name: t.name || t.displayName }]
        : [],
    ),
  );
}
export function connections(model, refs) {
  const byKey = new Map(refs.map((ref) => [ref.key, ref.name]));
  return (model.relationships || [])
    .filter((r) => r.active !== false)
    .map((r) => ({
      source: byKey.get(r.sourceTableKey),
      target: byKey.get(r.targetTableKey),
      sourceColumn: r.sourceColumn,
      targetColumn: r.targetColumn,
    }));
}
export function restoreRelationships(model, edges) {
  const refs = modelTables(model);
  const saved = (model.relationships ??= []);
  const known = connections({ relationships: saved.map((r) => ({ ...r, active: true })) }, refs);
  const byName = new Map(refs.map((ref) => [ref.name, ref.key]));
  for (const e of edges) {
    if (!byName.has(e.source) || !byName.has(e.target) || known.some((r) => sameLink(e, r))) continue;
    saved.push({
      id: crypto.randomUUID(),
      sourceTableKey: byName.get(e.source),
      targetTableKey: byName.get(e.target),
      sourceColumn: e.sourceColumn,
      targetColumn: e.targetColumn,
    });
    known.push(e);
  }
}
const sameLink = (a, b) =>
  a.source === b.source &&
  a.target === b.target &&
  itemKey(a.sourceColumn) === itemKey(b.sourceColumn) &&
  itemKey(a.targetColumn) === itemKey(b.targetColumn);
export function projectModel(model, spec, headers, records, cell) {
  if (!spec.sourceTable || (!model.relationships?.length && !spec.modelEdges?.length)) return [];
  const refs = modelTables(model),
    links = connections(model, refs);
  const byName = new Map(refs.map((ref) => [ref.name, ref]));
  const fields = new Map([[spec.sourceTable, { offset: 0, labels: [...headers] }]]);
  const edges = [];
  const todo = spec.modelEdges || links;
  // Saved projections pin field order across reloads and relationship edits.
  for (const source of fields.keys()) {
    for (const e of todo) {
      if (e.source !== source) continue;
      const { target, sourceColumn, targetColumn } = e;
      const ref = byName.get(target);
      if (!ref || fields.has(target) || !links.some((r) => sameLink(e, r))) return null;
      const { sheet, t } = ref;
      const r = tableDataRange(t);
      if (!bounded(r, sheet)) return null;
      const labels = [];
      for (let c = r.left; c <= r.right; c++) labels.push(String(cell(sheet, r.top, c) ?? ""));
      if (
        labels.some((h) => !h) ||
        new Set(labels.map(itemKey)).size !== labels.length ||
        headers.length + labels.length > 16384
      )
        return null;
      const pinned = e.labels || labels;
      const indexes = new Map(labels.map((h, j) => [itemKey(h), j]));
      const mapping = pinned.map((h) => indexes.get(itemKey(h)));
      if (mapping.includes(undefined) || new Set(mapping).size !== mapping.length) return null;
      const parent = fields.get(source);
      const src = parent.labels.findIndex((h) => itemKey(h) === itemKey(sourceColumn)),
        dst = indexes.get(itemKey(targetColumn)) ?? -1;
      if (src < 0 || dst < 0) return null;
      const index = new Map();
      for (let i = r.top + 1; i <= r.bottom; i++) {
        const key = cell(sheet, i, r.left + dst);
        if (key == null || key === "") continue;
        if (index.has(itemKey(key))) return null;
        index.set(itemKey(key), i);
      }
      fields.set(target, { labels: pinned, offset: headers.length });
      edges.push({ source, target, sourceColumn, targetColumn, labels: pinned });
      for (const label of pinned) headers.push(target + "." + label);
      for (const row of records) {
        const i = index.get(itemKey(row[parent.offset + src]));
        for (const c of mapping) row.push(i === undefined ? null : (cell(sheet, i, r.left + c) ?? null));
      }
    }
  }
  if (spec.modelEdges && edges.length !== spec.modelEdges.length) return null;
  return edges;
}

// Each exported native cache needs a rectangular source. Use a separate,
// explicitly named snapshot. Reuse identical snapshots, never overwrite
// an existing user sheet, and preserve the live joins separately in CWS.
export function materializeModels(workbook, plans, report) {
  const snapshots = new Map();
  for (const plan of plans) {
    if (!plan.projection) continue;
    const { rows, previous } = plan.projection;
    const key = JSON.stringify([plan.source, plan.sourceTable, plan.fields, plan.projection.edges]);
    let name = snapshots.get(key);
    if (!name) {
      const existing = previous && workbook.getWorksheet(previous);
      if (
        existing &&
        existing.state !== "visible" &&
        rows.every((row, i) =>
          row.every((val, j) => (existing.getCell(i + 1, j + 1).value ?? null) === (val ?? null)),
        )
      ) {
        name = previous;
      } else {
        let n = 1;
        do {
          name = "CWS_ModelSnapshot_" + n++;
        } while (workbook.getWorksheet(name));
        workbook.addWorksheet(name, { state: "veryHidden" }).addRows(rows);
      }
      snapshots.set(key, name);
      report?.("pivotSnapshot", plan.destination);
    }
    plan.source = name;
    plan.sourceTable = null;
  }
}

// Excel's x15 manifest identifies foreign-key and primary-key tables. Only
// bind relationships for tables present in this workbook. The opaque model
// and any unrelated metadata must remain intact on save.
const modelUri = "{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}";
const modelNs = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
function dataModel(root) {
  const ext = children(child(root, "extLst"), "ext").find(
    (n) => n.getAttribute("uri")?.toUpperCase() === modelUri,
  );
  const data = child(ext, "dataModel");
  if (data?.namespaceURI === modelNs) return data;
}
export function readModelManifest(model, source) {
  const data = dataModel(xml(source));
  if (!data) return;
  model.excelModelManifest = serialize(data);
  const links = children(child(data, "modelRelationships"), "modelRelationship");
  restoreRelationships(
    model,
    links.map((n) => ({
      source: n.getAttribute("fromTable"),
      target: n.getAttribute("toTable"),
      sourceColumn: n.getAttribute("fromColumn"),
      targetColumn: n.getAttribute("toColumn"),
    })),
  );
}
export async function writeModelManifest(model, zip, report) {
  if (!model.excelModelManifest) return;
  try {
    const path = "xl/workbook.xml",
      root = xml(await zip.file(path).async("text"));
    if (dataModel(root)) return;
    const data = xml(model.excelModelManifest);
    if (data.localName !== "dataModel" || data.namespaceURI !== modelNs) throw Error("Invalid manifest");
    const ext = add(child(root, "extLst") || add(root, "extLst"), "ext", { uri: modelUri });
    ext.appendChild(data);
    zip.file(path, serialize(root));
  } catch {
    report?.("loss", "xl/workbook.xml / dataModel");
  }
}
