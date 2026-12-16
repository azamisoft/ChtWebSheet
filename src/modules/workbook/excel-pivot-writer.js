import {
  add,
  child,
  children,
  contentType,
  escapeXml,
  relation,
  relationships,
  relsPath,
  serialize,
  xml,
} from "./excel-xml.js";
import { columnName } from "../ui/help-and-utilities.js";

const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
const ref = (r) => columnName(r.left) + r.top + ":" + columnName(r.right) + r.bottom;
const at = (sheet, row, col) => sheet.cells[row + ":" + col]?.raw;

// Only promote a CWS summary if both the source and the output still describe
// the same grouping. Otherwise the ordinary table exporter keeps user edits.
export function nativePivotPlan(model, sheet, table) {
  const spec = table.pivotSource;
  const layout = table.pivotLayout;
  if (
    layout &&
    (layout.rows.length !== 1 ||
      layout.rows[0] !== 0 ||
      layout.columns.length ||
      layout.slicers.length ||
      layout.values.length !== 2 ||
      layout.values[0].field !== 0 ||
      layout.values[0].op !== "COUNTA" ||
      layout.values[1].op !== "SUM" ||
      layout.values[1].field !== spec.valueIndex)
  )
    return null;
  const source = model.sheets.find((s) => s.name === spec.sheet);
  const r = spec.range,
    t = table.range;
  if (
    !source ||
    !r ||
    !t ||
    t.right - t.left !== 2 ||
    !(spec.valueIndex > 0 && spec.valueIndex <= r.right - r.left) ||
    ![r.top, r.bottom, r.left, r.right, t.top, t.bottom, t.left, t.right].every(
      (n) => Number.isInteger(n) && n > 0,
    ) ||
    r.bottom > source.rowCount ||
    r.right > source.colCount ||
    r.bottom <= r.top ||
    r.right <= r.left
  )
    return null;
  const fields = [];
  for (let c = r.left; c <= r.right; c++) {
    const v = at(source, r.top, c);
    if (
      typeof v !== "string" ||
      !v.trim() ||
      v.startsWith("=") ||
      fields.some((f) => f.toLowerCase() === v.toLowerCase())
    )
      return null;
    fields.push(v);
  }
  const groups = new Map(),
    records = [];
  for (let row = r.top + 1; row <= r.bottom; row++) {
    const label = at(source, row, r.left);
    if (typeof label !== "string" || !label.trim() || label.startsWith("=")) return null;
    if (!groups.has(label)) groups.set(label, { i: groups.size, n: 0, sum: 0 });
    const group = groups.get(label);
    group.n++;
    const line = ['<x v="' + group.i + '"/>'];
    for (let c = r.left + 1; c <= r.right; c++) {
      const v = at(source, row, c);
      if (c === r.left + spec.valueIndex) {
        if (typeof v !== "number" || !Number.isFinite(v)) return null;
        group.sum += v;
      }
      if (typeof v === "string" && v.startsWith("=")) return null;
      if (v == null) line.push("<m/>");
      else if (typeof v === "number" && Number.isFinite(v)) line.push('<n v="' + v + '"/>');
      else if (typeof v === "string") line.push('<s v="' + escapeXml(v) + '"/>');
      else if (typeof v === "boolean") line.push('<b v="' + Number(v) + '"/>');
      else return null;
    }
    records.push("<r>" + line.join("") + "</r>");
  }
  if (
    groups.size !== t.bottom - t.top ||
    new Set([...groups.keys()].map((v) => v.toLowerCase())).size !== groups.size
  )
    return null;
  const order = [];
  for (let row = t.top + 1; row <= t.bottom; row++) {
    const item = groups.get(at(sheet, row, t.left));
    if (!item || item.n !== at(sheet, row, t.left + 1) || item.sum !== at(sheet, row, t.left + 2))
      return null;
    order.push(item.i);
  }
  if (new Set(order).size !== order.length) return null;
  const captions = [0, 1, 2].map((i) => at(sheet, t.top, t.left + i));
  if (
    captions.some((v) => typeof v !== "string" || !v.trim()) ||
    captions[0] !== fields[0] ||
    captions[1] === captions[2]
  )
    return null;
  return {
    tableId: table.id,
    source: source.name,
    range: ref(r),
    destination: sheet.name,
    target: ref(t),
    fields,
    labels: [...groups.keys()],
    records,
    order,
    measure: spec.valueIndex,
    captions,
  };
}

function pivotXml(plan, cache, name) {
  const { source, range, fields, records, order, labels, target, captions, measure } = plan;
  const count = fields.length;
  const cacheFields = fields
    .map((field, i) => {
      const shared =
        i === 0
          ? '<sharedItems count="' +
            labels.length +
            '">' +
            labels.map((v) => '<s v="' + escapeXml(v) + '"/>').join("") +
            "</sharedItems>"
          : i === measure
            ? '<sharedItems containsSemiMixedTypes="0" containsNonDate="1" containsString="0" containsNumber="1"/>'
            : "<sharedItems/>";
      return '<cacheField name="' + escapeXml(field) + '" numFmtId="0">' + shared + "</cacheField>";
    })
    .join("");
  const def =
    '<pivotCacheDefinition xmlns="' +
    main +
    '" xmlns:r="' +
    rel +
    '" r:id="rId1" refreshedVersion="6" createdVersion="6" minRefreshableVersion="3" recordCount="' +
    records.length +
    '">' +
    '<cacheSource type="worksheet"><worksheetSource ref="' +
    range +
    '" sheet="' +
    escapeXml(source) +
    '"/></cacheSource>' +
    '<cacheFields count="' +
    count +
    '">' +
    cacheFields +
    "</cacheFields></pivotCacheDefinition>";
  const rows =
    '<pivotCacheRecords xmlns="' +
    main +
    '" count="' +
    records.length +
    '">' +
    records.join("") +
    "</pivotCacheRecords>";
  const pivotFields = fields
    .map((_, i) => {
      if (i) return '<pivotField showAll="0"' + (i === measure ? ' dataField="1"' : "") + "/>";
      return (
        '<pivotField axis="axisRow" dataField="1" showAll="0" defaultSubtotal="0"><items count="' +
        order.length +
        '">' +
        order.map((j) => '<item x="' + j + '"/>').join("") +
        "</items></pivotField>"
      );
    })
    .join("");
  const table =
    '<pivotTableDefinition xmlns="' +
    main +
    '" name="' +
    name +
    '" cacheId="' +
    cache +
    '" dataCaption="Values" rowGrandTotals="0" colGrandTotals="0" compact="0" compactData="0" createdVersion="6" updatedVersion="6" minRefreshableVersion="3">' +
    '<location ref="' +
    target +
    '" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="' +
    count +
    '">' +
    pivotFields +
    "</pivotFields>" +
    '<rowFields count="1"><field x="0"/></rowFields><rowItems count="' +
    order.length +
    '">' +
    order.map((_, i) => '<i><x v="' + i + '"/></i>').join("") +
    "</rowItems>" +
    '<colFields count="1"><field x="-2"/></colFields><colItems count="2"><i><x/></i><i i="1"><x v="1"/></i></colItems>' +
    '<dataFields count="2"><dataField name="' +
    escapeXml(captions[1]) +
    '" fld="0" subtotal="count"/><dataField name="' +
    escapeXml(captions[2]) +
    '" fld="' +
    measure +
    '" subtotal="sum"/></dataFields>' +
    '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0"/></pivotTableDefinition>';
  return { def, rows, table };
}

export async function writeNewPivots(zip, model, plans, types) {
  if (!plans?.length) return;
  const book = "xl/workbook.xml";
  const doc = xml(await zip.file(book).async("text")),
    rels = await relationships(zip, book);
  const before = children(doc).find((n) =>
    /^(smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishItems|extLst)$/.test(n.localName),
  );
  const caches = child(doc, "pivotCaches") || add(doc, "pivotCaches", {}, before);
  const names = new Set();
  for (const file of zip.file(/^xl\/pivotTables\/pivotTable\d+\.xml$/)) {
    names.add(
      xml(await file.async("text"))
        .getAttribute("name")
        ?.toLowerCase(),
    );
  }
  let id = Math.max(0, ...children(caches, "pivotCache").map((c) => Number(c.getAttribute("cacheId")) || 0));
  for (const plan of plans) {
    do {
      id++;
    } while (
      zip.file("xl/pivotTables/pivotTable" + id + ".xml") ||
      zip.file("xl/pivotCache/pivotCacheDefinition" + id + ".xml") ||
      names.has("pivottable" + id)
    );
    const part = "xl/pivotTables/pivotTable" + id + ".xml";
    const def = "xl/pivotCache/pivotCacheDefinition" + id + ".xml",
      records = "xl/pivotCache/pivotCacheRecords" + id + ".xml";
    const data = pivotXml(plan, id, "PivotTable" + id);
    for (const [path, kind, text] of [
      [part, "pivotTable", data.table],
      [def, "pivotCacheDefinition", data.def],
      [records, "pivotCacheRecords", data.rows],
    ]) {
      zip.file(path, text);
      contentType(types, path, mime + kind + "+xml");
    }
    const cache = add(caches, "pivotCache", { cacheId: id });
    cache.setAttributeNS(rel, "r:id", relation(rels, "pivotCacheDefinition", def.slice(3)));
    const index = model.sheets.findIndex((s) => s.name === plan.destination);
    const sheet = "xl/worksheets/sheet" + (index + 1) + ".xml";
    for (const [path, kind, target] of [
      [sheet, "pivotTable", "../" + part.slice(3)],
      [part, "pivotCacheDefinition", "../" + def.slice(3)],
      [def, "pivotCacheRecords", "pivotCacheRecords" + id + ".xml"],
    ]) {
      const links = await relationships(zip, path);
      relation(links, kind, target);
      zip.file(relsPath(path), serialize(links));
    }
  }
  zip.file(book, serialize(doc));
  zip.file(relsPath(book), serialize(rels));
}
