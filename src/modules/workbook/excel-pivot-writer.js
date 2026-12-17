import { projectModel } from "./pivot-model.js";
import { dateStamp, compileNativeFields, cacheFieldXml } from "./excel-pivot-fields.js";
import { timelineFilters, writeTimelines } from "./excel-timelines.js";

import { dataPresentation, repeatLabels } from "./pivot-presentation.js";
import { rowWidth, periods, groupValue } from "./pivot-analytics.js";
import { resolvePivotSheet, livePivotRange } from "./pivot-dependencies.js";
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
  descendants,
} from "./excel-xml.js";
import { columnName } from "../ui/help-and-utilities.js";
import {
  bounded,
  intersects,
  pivotLabels,
  initialLayout,
  itemKey,
  reportMatrix,
  reportStamp,
  sourceKey,
  validLayout,
} from "./pivot-layout.js";
import { writeSlicers } from "./excel-slicer-writer.js";

const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
const ref = (r) => columnName(r.left) + r.top + ":" + columnName(r.right) + r.bottom;
const at = (s, i, j) => s.cells[i + ":" + j]?.raw;
const opNames = {
  SUM: "sum",
  COUNT: "countNums",
  COUNTA: "count",
  AVERAGE: "average",
  MIN: "min",
  MAX: "max",
  PRODUCT: "product",
};
const list = (name, entries) =>
  "<" + name + ' count="' + entries.length + '">' + entries.join("") + "</" + name + ">";

// A PivotField item indexes a cache sharedItem. A row/column item indexes
// the PivotField item instead. Use one dictionary per source column and
// retain every record, including records hidden by the current slicers.
function dictionary(records, field) {
  const keys = new Map(),
    values = [];
  for (const row of records) {
    const k = itemKey(row[field]);
    if (!keys.has(k)) {
      keys.set(k, values.length);
      values.push(row[field]);
    }
  }
  return { keys, values };
}

export function nativePivotPlan(model, sheet, table, resolve) {
  const spec = table.pivotSource;
  const source = resolvePivotSheet(model, spec);
  const r = livePivotRange(source, spec),
    t = table.range;
  if (
    !source ||
    !r ||
    (source === sheet && intersects(r, t)) ||
    !bounded(r, source) ||
    !bounded(t, sheet) ||
    r.top === r.bottom ||
    (table.pivotStamp && table.pivotStamp !== reportStamp(sheet, t))
  )
    return null;
  const layout = structuredClone(table.pivotLayout || initialLayout(spec));
  if (
    !validLayout(
      layout,
      r.right - r.left + 1 + (spec.modelEdges || []).reduce((n, e) => n + e.labels.length, 0),
    )
  )
    return null;
  // Never publish an editable native report whose refresh would use a
  // different grain or denominator than the cells displayed in CWS.
  if (
    layout.values.some((v) => v.base != null && ![...layout.rows, ...layout.columns].includes(v.base)) ||
    Object.values(layout.subtotals || {}).some((t) => t.op !== "auto" && !Object.hasOwn(opNames, t.op))
  )
    return null;
  const fields = [];
  for (let c = r.left; c <= r.right; c++) {
    const v = at(source, r.top, c);
    if (typeof v !== "string" || !v.trim() || v.length > 255 || v.startsWith("=")) return null;
    fields.push(v);
  }
  if (
    new Set(fields.map(itemKey)).size !== fields.length ||
    layout.values.some((v) => !Object.hasOwn(opNames, v.op))
  )
    return null;
  const records = [];
  for (let i = r.top + 1; i <= r.bottom; i++) {
    const record = [];
    for (let c = r.left; c <= r.right; c++) {
      const cell = source.cells[i + ":" + c];
      const value = cell?.formula ? (resolve ? resolve(source, cell) : cell.cached) : cell?.raw;
      if (
        (cell?.formula && value == null) ||
        (value != null && typeof value !== "boolean" && typeof value !== "string" && !Number.isFinite(value))
      )
        return null;
      record.push(value === "" ? null : (value ?? null));
    }
    records.push(record);
  }
  let projection;
  if (spec.modelEdges?.length) {
    let invalid = false;
    const edges = projectModel(model, spec, fields, records, (s, i, j) => {
      const c = s.cells[i + ":" + j];
      const v = c?.formula ? (resolve ? resolve(s, c) : c.cached) : c?.raw;
      if (
        (c?.formula && v == null) ||
        (v != null && !["string", "boolean"].includes(typeof v) && !Number.isFinite(v))
      )
        invalid = true;
      return v === "" ? null : v;
    });
    if (
      !edges ||
      invalid ||
      fields.some((v) => v.length > 255) ||
      new Set(fields.map(itemKey)).size !== fields.length
    )
      return null;
    projection = {
      edges: spec.modelEdges,
      rows: [fields, ...records.map((row) => row.slice())],
      previous: spec.snapshot,
    };
  }
  // Collapse equivalent ISO, displayed and serial dates into the same
  // shared-item id. Keep the source worksheet cells in their original type.
  const dates = new Set(Object.keys(layout.timelines || {}).map(Number));
  for (const [i, g] of Object.entries(layout.groups || {})) if (periods.includes(g.kind)) dates.add(+i);
  for (const i of dates) {
    for (const row of records) row[i] = dateStamp(row[i]) ?? row[i];
    for (const map of [layout.selections, layout.filters]) {
      if (map?.[i])
        map[i] = [
          ...new Set(
            map[i].map((k) => {
              const v = JSON.parse(k);
              return itemKey(dateStamp(v) ?? v);
            }),
          ),
        ];
    }
  }
  const dictionaries = fields.map((_, i) => dictionary(records, i));
  for (const [i, selected] of Object.entries(layout.filters || {}))
    if (selected.some((k) => !dictionaries[i].keys.has(k))) return null;
  for (const i of layout.slicers) {
    if (layout.selections[i]?.some((k) => !dictionaries[i].keys.has(k))) return null;
  }
  // Compare the computed body to what the user can see. The group engine
  // supplies its actual sorted members; never split localized captions.
  let rowItems, colItems;
  const native = compileNativeFields(layout, fields, dictionaries);
  if (!native) return null;
  const matrix = reportMatrix(
    layout,
    fields,
    records,
    (key) => pivotLabels[key]?.[0] ?? key,
    (rg, cg) => {
      rowItems = native.indexes(native.rows, rg);
      colItems = native.indexes(native.columnsAxis, cg);
    },
  );
  // Excel percentDiff(previous) is only equivalent for consecutive year buckets.
  // Validate the displayed series including filters, missing periods and sorting.
  if (layout.values.some((v) => v.show === "yoy")) {
    for (const v of layout.values) {
      if (v.show !== "yoy") continue;
      const base =
        v.base ??
        [...layout.rows, ...layout.columns].find((i) => periods.includes(layout.groups?.[i]?.kind)) ??
        layout.rows.at(-1) ??
        layout.columns.at(-1);
      if (layout.groups?.[base]?.kind !== "year" || layout.groups[base].levels) return null;
      const years = [...new Set(records.map((row) => groupValue(row[base], layout.groups[base])))].sort();
      if (years.length < 2 || years.some((y, i) => !/^\d{4}$/.test(y) || (i && +y !== +years[i - 1] + 1)))
        return null;
      Object.assign(v, { show: "changePct", base });
    }
    if (
      JSON.stringify(
        reportMatrix(layout, fields, records, (key) => pivotLabels[key]?.[0] ?? key)?.slice(1),
      ) !== JSON.stringify(matrix?.slice(1))
    )
      return null;
  }
  // Excel may expand a column hierarchy to several header rows on
  // refresh, and may suppress repeating labels in tabular layout.
  const depth = table.pivotLayout ? 1 : (table.pivotHeaderDepth ?? 1);
  if (
    !matrix ||
    !rowItems ||
    !colItems ||
    [...rowItems, ...colItems].some((g) => g.indexes.some((i) => !Number.isSafeInteger(i))) ||
    !Number.isInteger(depth) ||
    depth < 1 ||
    matrix.length + depth - 1 !== t.bottom - t.top + 1 ||
    matrix[0].length !== t.right - t.left + 1
  )
    return null;
  for (let i = 1; i < matrix.length; i++)
    for (let j = 0; j < matrix[i].length; j++) {
      const expected = matrix[i][j],
        actual = at(sheet, t.top + depth + i - 1, t.left + j);
      if ((expected ?? "") === (actual ?? "")) continue;
      if (!rowItems.length && i === 1 && j === 0 && pivotLabels.empty.includes(actual)) continue;
      if (
        table.pivotNative &&
        !table.pivotLayout &&
        i > 1 &&
        j < layout.rows.length &&
        (actual == null || actual === "") &&
        matrix[i].slice(0, j + 1).every((v, k) => v === matrix[i - 1][k])
      )
        continue;
      return null;
    }
  const used = new Set(native.columns.map((c) => itemKey(c.name)));
  const captions = layout.values.map(({ field, op }, i) => {
    const original = layout.columns.length ? null : at(sheet, t.top, t.left + rowWidth(layout) + i);
    const base = String(original || op + " / " + fields[field]);
    let name = base,
      suffix = 2;
    while (used.has(itemKey(name))) name = base + " (" + suffix++ + ")";
    used.add(itemKey(name));
    return name;
  });
  if (captions.some((x) => x.length > 255)) return null;
  return {
    source: source.name,
    sourceTable: spec.sourceTable,
    projection,
    range: projection ? "A1:" + columnName(fields.length) + (records.length + 1) : ref(r),
    target: ref(t),
    destination: sheet.name,
    tableId: table.id,
    key: JSON.stringify([
      sourceKey(spec),
      spec.modelEdges,
      native.signature,
      Object.entries(layout.timelines || {}).map(([k, t]) => [k, t.start, t.end]),
    ]),
    native,
    depth,
    layout,
    fields,
    dictionaries,
    records,
    captions,
    rowItems,
    colItems,
    slicerViews: spec.slicerViews,
    timelineViews: spec.timelineViews,
    mac: !!model.workbookProperties?.date1904,
    preferredName: table.pivotNative ? table.name : null,
  };
}

function sharedXml({ values }, extraStart) {
  const types = new Set();
  const items = values.map((value, i) => {
    if (value == null) {
      types.add("m");
      return "<m/>";
    }
    const tag = { boolean: "b", number: "n", string: "s" }[typeof value];
    types.add(tag);
    return (
      "<" +
      tag +
      (i >= extraStart ? ' f="1"' : "") +
      ' v="' +
      (tag === "b" ? Number(value) : escapeXml(value)) +
      '"/>'
    );
  });
  const flags = {
    containsBlank: types.delete("m"),
    containsNumber: types.has("n"),
    containsString: types.has("s") || types.has("b"),
    containsMixedTypes: types.size > 1,
    containsSemiMixedTypes: types.has("s") || types.has("b") || types.size === 0,
    containsInteger: types.has("n") && values.every((v) => typeof v !== "number" || Number.isInteger(v)),
    longText: values.some((v) => v?.length > 255),
  };
  return (
    '<sharedItems count="' +
    values.length +
    '" ' +
    Object.entries(flags)
      .map(([k, v]) => k + '="' + Number(v) + '"')
      .join(" ") +
    ">" +
    items.join("") +
    "</sharedItems>"
  );
}

function cacheXml({ dictionaries, records, source, range, sourceTable, native }, xid) {
  const fieldXml = native.columns.map((c) => cacheFieldXml(c, sharedXml));
  const ext = xid
    ? '<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" xmlns:x14="' +
      x14 +
      '"><x14:pivotCacheDefinition pivotCacheId="' +
      xid +
      '"/></ext></extLst>'
    : "";
  const def =
    '<pivotCacheDefinition xmlns="' +
    main +
    '" xmlns:r="' +
    rel +
    '" r:id="rId1" refreshedVersion="6" createdVersion="6" minRefreshableVersion="3" recordCount="' +
    records.length +
    '">' +
    '<cacheSource type="worksheet"><worksheetSource ' +
    (sourceTable ? 'name="' + escapeXml(sourceTable) : 'ref="' + range) +
    '" sheet="' +
    escapeXml(source) +
    '"/></cacheSource>' +
    list("cacheFields", fieldXml) +
    (native.items.length ? list("calculatedItems", native.items) : "") +
    ext +
    "</pivotCacheDefinition>";
  const data = records.map(
    (row) =>
      "<r>" +
      row.map((value, i) => '<x v="' + dictionaries[i].keys.get(itemKey(value)) + '"/>').join("") +
      "</r>",
  );
  const rows =
    '<pivotCacheRecords xmlns="' +
    main +
    '" count="' +
    records.length +
    '">' +
    data.join("") +
    "</pivotCacheRecords>";
  return { def, rows };
}

// Pivot item tokens use avg/countA, whereas data fields use average/count.
const subtotalType = {
  SUM: "sum",
  AVERAGE: "avg",
  COUNTA: "countA",
  COUNT: "count",
  MAX: "max",
  MIN: "min",
  PRODUCT: "product",
};
function axisXml(axis, ids, tuples, measures) {
  const multi = measures > 1;
  const fields = multi ? [...ids, -2] : ids;
  const entries = tuples.flatMap((tuple) =>
    Array.from({ length: measures }, (_, i) => {
      const indexes = multi ? [...tuple.indexes, i] : tuple.indexes;
      const type =
        tuple.level == null
          ? ""
          : tuple.level === 0
            ? ' t="grand"'
            : ' t="' + (subtotalType[tuple.op] || "default") + '"';
      return (
        "<i" +
        type +
        (i ? ' i="' + i + '"' : "") +
        ">" +
        indexes.map((x) => '<x v="' + x + '"/>').join("") +
        "</i>"
      );
    }),
  );
  return (
    (fields.length
      ? list(
          axis + "Fields",
          fields.map((i) => '<field x="' + i + '"/>'),
        )
      : "") + (entries.length ? list(axis + "Items", entries) : "")
  );
}

function reportXml(plan, cache, name) {
  const { layout, native, captions, target, rowItems, colItems } = plan;
  const { rows, columnsAxis: columns, measures: values } = native;
  const { slicers, selections } = layout;
  const pages = Object.keys(layout.filters || {})
    .map(Number)
    .filter((i) => !rows.includes(i) && !columns.includes(i));
  const compact = layout.display === "compact",
    outline = compact || layout.display === "outline";
  const pf = native.columns.map((c, i) => {
    const axis = rows.includes(i)
      ? "axisRow"
      : columns.includes(i)
        ? "axisCol"
        : pages.includes(i)
          ? "axisPage"
          : null;
    const opt = layout.subtotals?.[c.source];
    const subtotal =
      (opt ? opt.position !== "none" : !!layout.totals?.subtotals) &&
      (rows.slice(0, -1).includes(i) || columns.slice(0, -1).includes(i));
    const op = subtotal && subtotalType[opt?.op];
    const selected = [selections[i], layout.filters?.[i]].filter((a) => a?.length);
    const keys = selected.length
      ? new Set(selected[0].filter((k) => selected.every((a) => a.includes(k))))
      : null;
    const items =
      axis || slicers.includes(i)
        ? list(
            "items",
            c.members.values
              .map(
                (v, j) =>
                  '<item x="' +
                  j +
                  '"' +
                  (c.extras?.length && j >= c.dict.values.length ? ' f="1"' : "") +
                  (keys && !keys.has(itemKey(v)) ? ' h="1"' : "") +
                  "/>",
              )
              .concat(subtotal ? ['<item t="' + (op || "default") + '"/>'] : []),
          )
        : "";
    return (
      '<pivotField showAll="0" defaultSubtotal="' +
      Number(subtotal && !op) +
      '" subtotalTop="' +
      Number(opt?.position === "above") +
      '" outline="' +
      Number(outline) +
      '" compact="' +
      Number(compact) +
      '"' +
      (pages.includes(i) ? ' multipleItemSelectionAllowed="1"' : "") +
      (op ? " " + op + 'Subtotal="1"' : "") +
      (axis ? ' axis="' + axis + '"' : "") +
      (values.some((v) => v.field === i) ? ' dataField="1"' : "") +
      ">" +
      items +
      (axis === "axisRow" && !compact && layout.repeat !== false ? repeatLabels() : "") +
      "</pivotField>"
    );
  });
  const data = values.map(
    ({ field, op }, i) =>
      '<dataField name="' +
      escapeXml(captions[i]) +
      '" fld="' +
      field +
      '" subtotal="' +
      opNames[op] +
      '"' +
      dataPresentation(layout.values[i], layout, native),
  );
  return (
    '<pivotTableDefinition xmlns="' +
    main +
    '" name="' +
    escapeXml(name) +
    '" cacheId="' +
    cache +
    '" dataCaption="Values" rowGrandTotals="' +
    Number(!!layout.totals?.right) +
    '" colGrandTotals="' +
    Number(!!layout.totals?.bottom) +
    '" compact="' +
    Number(compact) +
    '" compactData="' +
    Number(compact) +
    '" outline="' +
    Number(outline) +
    '" createdVersion="6" updatedVersion="6" minRefreshableVersion="3">' +
    '<location ref="' +
    target +
    '" firstHeaderRow="1" firstDataRow="' +
    plan.depth +
    '" firstDataCol="' +
    rowWidth(layout) +
    (pages.length ? '" rowPageCount="' + pages.length + '" colPageCount="1' : "") +
    '"/>' +
    list("pivotFields", pf) +
    axisXml("row", rows, rowItems, 1) +
    axisXml("col", columns, colItems, values.length) +
    (pages.length
      ? list(
          "pageFields",
          pages.map((i) => '<pageField fld="' + i + '" hier="-1"/>'),
        )
      : "") +
    list("dataFields", data) +
    '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0"/>' +
    timelineFilters(plan) +
    "</pivotTableDefinition>"
  );
}

export async function writeNewPivots(zip, model, plans, types) {
  if (!plans?.length) return;
  const book = "xl/workbook.xml",
    doc = xml(await zip.file(book).async("text")),
    rels = await relationships(zip, book);
  const before = children(doc).find((n) =>
    /^(smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishItems|extLst)$/.test(n.localName),
  );
  const caches = child(doc, "pivotCaches") || add(doc, "pivotCaches", {}, before);
  const shared = new Map();
  let maxXid = 0;
  for (const file of zip.file(/^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/)) {
    for (const ext of descendants(xml(await file.async("text")), "pivotCacheDefinition")) {
      maxXid = Math.max(maxXid, Number(ext.getAttribute("pivotCacheId")) || 0);
    }
  }
  let cacheId = Math.max(
    0,
    ...children(caches, "pivotCache").map((c) => Number(c.getAttribute("cacheId")) || 0),
  );
  let partId = 0;
  const write = (path, kind, text) => {
    zip.file(path, text);
    contentType(types, path, mime + kind + "+xml");
  };
  async function connect(path, kind, target) {
    const links = await relationships(zip, path);
    relation(links, kind, target);
    zip.file(relsPath(path), serialize(links));
  }
  for (const plan of plans) {
    const index = model.sheets.findIndex((s) => s.name === plan.destination);
    const sheet = children(child(doc, "sheets"), "sheet")[index];
    const sheetPath = "xl/worksheets/sheet" + (index + 1) + ".xml";
    if (!sheet) throw Error("Invalid pivot destination");
    let cache = shared.get(plan.key);
    if (!cache) {
      do {
        cacheId++;
      } while (
        zip.file("xl/pivotCache/pivotCacheDefinition" + cacheId + ".xml") ||
        zip.file("xl/pivotCache/pivotCacheRecords" + cacheId + ".xml")
      );
      const path = "xl/pivotCache/pivotCacheDefinition" + cacheId + ".xml",
        file = "pivotCacheRecords" + cacheId + ".xml";
      const xid = plans.some(
        (p) =>
          p.key === plan.key && (p.layout.slicers.length || Object.keys(p.layout.timelines || {}).length),
      )
        ? ++maxXid
        : 0;
      const { def, rows } = cacheXml(plan, xid);
      write(path, "pivotCacheDefinition", def);
      write("xl/pivotCache/" + file, "pivotCacheRecords", rows);
      add(caches, "pivotCache", { cacheId }).setAttributeNS(
        rel,
        "r:id",
        relation(rels, "pivotCacheDefinition", path.slice(3)),
      );
      await connect(path, "pivotCacheRecords", file);
      cache = { id: cacheId, xid, path, views: [] };
      shared.set(plan.key, cache);
    }
    let part;
    do {
      part = "xl/pivotTables/pivotTable" + ++partId + ".xml";
    } while (zip.file(part));
    const name = plan.nativeName;
    write(part, "pivotTable", reportXml(plan, cache.id, name));
    await connect(sheetPath, "pivotTable", "../" + part.slice(3));
    await connect(part, "pivotCacheDefinition", "../" + cache.path.slice(3));
    cache.views.push({ name, tabId: sheet.getAttribute("sheetId"), index, sheetPath, plan });
  }
  await writeSlicers(
    zip,
    doc,
    rels,
    types,
    [...shared.values()].filter((c) => c.xid),
    model,
  );
  await writeTimelines(zip, doc, rels, types, [...shared.values()], model);
  zip.file(book, serialize(doc));
  zip.file(relsPath(book), serialize(rels));
}
