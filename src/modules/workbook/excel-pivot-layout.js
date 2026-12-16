import { readNativeFields } from "./excel-pivot-fields.js";
import { readTimelines } from "./excel-timelines.js";
import { validStyle } from "./pivot-analytics.js";
import { bindPivotSource, tableDataRange, rebindNativeOwners } from "./pivot-dependencies.js";
import { add, child, children, xml, relativePart, descendants, relId, serialize } from "./excel-xml.js";
import { bounded, intersects, reportStamp, itemKey, validLayout, initialLayout } from "./pivot-layout.js";
import { nativePivotPlan } from "./excel-pivot-writer.js";
import { decodeRange } from "../ui/help-and-utilities.js";

const namespace = "urn:chtec:cws:pivot-layout:1";
const uri = "{939AC294-8328-4F28-ABB7-005F133E9D72}";

// Ordinary Excel tables cannot store linked CWS filters. Keep their visible
// cells portable, with an ignorable extension for reopening in CWS.
export function writePivotLayouts(root, sheet, plans, model) {
  const saved = [];
  for (const table of sheet.tables || []) {
    if (
      !table.pivotSource ||
      (table.pivotNative && !rebuildNative(model, table)) ||
      plans?.some((p) => p.destination === sheet.name && p.tableId === table.id)
    )
      continue;
    const { pivotSource, pivotLayout, range, pivotStamp } = table;
    if (!pivotStamp || !bounded(range, sheet) || reportStamp(sheet, range) !== pivotStamp) continue;
    saved.push({ pivotSource, pivotLayout: pivotLayout || initialLayout(pivotSource), range, pivotStamp });
  }
  const controls = [];
  const charts = (sheet.images || []).filter((image) => image.chart);
  for (const table of sheet.tables || []) {
    const styles = table.pivotSource
      ? (table.pivotLayout || initialLayout(table.pivotSource)).slicerStyles
      : Object.fromEntries((table.tableSlicers || []).filter((s) => s.style).map((s) => [s.field, s.style]));
    const linked = table.pivotSource
      ? charts.flatMap(({ chart }, i) => (chart.pivotId === table.id ? [i] : []))
      : [];
    if (linked.length || Object.keys(styles || {}).length)
      controls.push({
        range: table.range,
        styles,
        linked,
        members: linked.length ? table.pivotMembers : undefined,
      });
  }
  if (!saved.length && !controls.length) return;
  const list = child(root, "extLst") || add(root, "extLst");
  const ext = add(list, "ext", { uri });
  const entry = root.ownerDocument.createElementNS(namespace, "cws:reports");
  entry.textContent = JSON.stringify(controls.length ? { reports: saved, controls } : saved);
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
    const payload = JSON.parse(entry.textContent);
    for (const { pivotSource, pivotLayout, range, pivotStamp } of payload.reports || payload) {
      const source = model.sheets.find((s) => s.name === pivotSource.sheet);
      const table = sheet.tables?.find((t) => t.range && same(t.range, range));
      if (
        !table ||
        !source ||
        (source === sheet && intersects(range, pivotSource.range)) ||
        !bounded(range, sheet) ||
        !bounded(pivotSource.range, source) ||
        !validLayout(pivotLayout, pivotSource.range.right - pivotSource.range.left + 1) ||
        reportStamp(sheet, range) !== pivotStamp
      )
        throw Error("Stale pivot layout");
      Object.assign(table, { pivotSource: bindPivotSource(source, pivotSource), pivotLayout, pivotStamp });
    }
    if (payload.controls) {
      const charts = (sheet.images || []).filter((image) => image.chart);
      for (const { range, styles, linked, members } of payload.controls) {
        const table = sheet.tables?.find((t) => t.range && same(t.range, range));
        if (!table) continue;
        const layout = table.pivotLayout || table.pivotSource?.layout;
        for (const [k, s] of Object.entries(styles || {})) {
          if (!validStyle(s)) continue;
          const field = Number(k);
          if (layout?.slicers.includes(field)) (layout.slicerStyles ??= {})[field] = s;
          const control = table.tableSlicers?.find((c) => c.field === field);
          if (control) control.style = s;
        }
        const indexes = (a, size) =>
          Array.isArray(a) &&
          a.length <= size &&
          a.every((v, i) => Number.isInteger(v) && v >= 0 && v < size && (!i || v > a[i - 1]));
        if (
          table.pivotSource &&
          indexes(members?.row, range.bottom - range.top) &&
          indexes(members?.col, range.right - range.left + 1)
        )
          table.pivotMembers = members;
        for (const index of linked) {
          if (table.pivotSource && Number.isInteger(index) && charts[index]?.chart)
            charts[index].chart.pivotId = table.id;
        }
      }
    }
  } catch {
    model.excelWarnings.push("pivot");
  }
}

// Translate only relational worksheet caches with a reproducible body.
// OLAP, grouping, custom totals, timelines and unknown filters stay opaque.
const ops = {
  sum: "SUM",
  count: "COUNTA",
  countNums: "COUNT",
  average: "AVERAGE",
  min: "MIN",
  max: "MAX",
  product: "PRODUCT",
};
const flag = (el, attr) => ["1", "true"].includes(el.getAttribute(attr));
const indexOfField = (el) => Number(el.getAttribute("x"));
function sharedValue(node) {
  const text = node?.getAttribute("v");
  switch (node?.localName) {
    case "s":
      return text;
    case "n":
      return Number(text);
    case "b":
      return flag(node, "v");
    case "m":
      return null;
    default:
      throw Error("Unsupported shared item");
  }
}
function targetPart(parts, part, kind) {
  if (!part?.links) return;
  const link = children(xml(part.links)).find((el) => el.getAttribute("Type")?.endsWith("/" + kind));
  if (link) return parts.get(relativePart(part.path, link.getAttribute("Target")));
}
function recoverLayout(def, cache, filters, times, files, width) {
  if (
    ["pivotFilters", "pageFields", "calculatedItems", "calculatedMembers"].some((tag) => child(def, tag)) ||
    flag(def, "dataOnRows")
  )
    return;
  const fields = children(child(cache, "cacheFields"), "cacheField");
  const rows = children(child(def, "rowFields")).map(indexOfField);
  const columns = children(child(def, "colFields")).map(indexOfField);
  if (columns.at(-1) === -2) columns.pop();
  const measures = children(child(def, "dataFields"));
  const displays = { percentOfTotal: "totalPct", percentOfRow: "rowPct", percentOfCol: "columnPct" };
  if (
    measures.some(
      (v) =>
        !["normal", null, ""].includes(v.getAttribute("showDataAs")) &&
        !Object.hasOwn(displays, v.getAttribute("showDataAs")),
    )
  )
    return;
  const values = measures.map((v) => ({
    field: Number(v.getAttribute("fld")),
    ...(displays[v.getAttribute("showDataAs")] ? { show: displays[v.getAttribute("showDataAs")] } : {}),
    op: ops[v.getAttribute("subtotal") || "sum"],
  }));
  const slicers = [],
    selections = {};
  for (const filter of filters) {
    const i = fields.findIndex((n) => n.getAttribute("name") === filter.root.getAttribute("sourceName"));
    const tabular = child(child(filter.root, "data"), "tabular");
    const ext = descendants(cache, "pivotCacheDefinition").find((n) => n.hasAttribute("pivotCacheId"));
    if (
      i < 0 ||
      !tabular ||
      !ext ||
      tabular.getAttribute("pivotCacheId") !== ext.getAttribute("pivotCacheId")
    )
      return;
    const shared = children(child(fields[i], "sharedItems"));
    const items = children(child(tabular, "items"));
    if (
      !shared.length ||
      items.length !== shared.length ||
      new Set(items.map(indexOfField)).size !== items.length ||
      items.some((n) => !n.hasAttribute("x") || !shared[indexOfField(n)])
    )
      return;
    const active = items
      .filter((node) => flag(node, "s"))
      .map((node) => itemKey(sharedValue(shared[indexOfField(node)])));
    if (!active.length) return;
    if (active.length !== shared.length) selections[i] = active;
    slicers.push(i);
  }
  for (const [i, f] of children(child(def, "pivotFields")).entries()) {
    if (!slicers.includes(i) && children(child(f, "items")).some((n) => flag(n, "h"))) return;
  }
  const enabled = (el, attr) => !!el && (!el.hasAttribute(attr) || flag(el, attr));
  const pivotFields = children(child(def, "pivotFields"));
  const totals = {
    bottom: enabled(def, "colGrandTotals"),
    right: enabled(def, "rowGrandTotals"),
    subtotals: [...rows.slice(0, -1), ...columns.slice(0, -1)].some((i) =>
      enabled(pivotFields[i], "defaultSubtotal"),
    ),
  };
  const layout = { rows, columns, values, slicers, selections, totals };
  const parents = [...rows.slice(0, -1), ...columns.slice(0, -1)];
  if (!readNativeFields(cache, layout, width) || !readTimelines(def, cache, times, files, layout)) return;
  const aggregateNames = {
    sum: "SUM",
    avg: "AVERAGE",
    countA: "COUNTA",
    count: "COUNT",
    min: "MIN",
    max: "MAX",
    product: "PRODUCT",
  };
  for (const id of parents) {
    const field = pivotFields[id];
    if (!field) return;
    const ops = Object.keys(aggregateNames).filter((k) => flag(field, k + "Subtotal"));
    if (ops.length > 1) return;
    const enabledHere = enabled(field, "defaultSubtotal") || ops.length;
    if (!ops.length && enabledHere === totals.subtotals && !flag(field, "subtotalTop")) continue;
    const key = rows.includes(id) ? layout.rows[rows.indexOf(id)] : layout.columns[columns.indexOf(id)];
    (layout.subtotals ??= {})[key] = {
      op: aggregateNames[ops[0]] || "auto",
      position: enabledHere ? (flag(field, "subtotalTop") ? "above" : "below") : "none",
    };
  }
  return validLayout(layout, width) ? layout : null;
}

export function adoptLocalPivots(model) {
  const saved = model.excelPivots;
  if (!saved) return;
  const parts = new Map(saved.parts.map((p) => [p.path, p]));
  const caches = new Map(),
    filters = [],
    views = [];
  for (const part of saved.parts) {
    if (/^xl\/(slicerCaches|timelineCaches)\//.test(part.path)) {
      const root = xml(part.source);
      filters.push({
        path: part.path,
        root,
        time: part.path.startsWith("xl/timelineCaches/"),
        refs: children(child(root, "pivotTables")),
      });
    }
    if (/^xl\/(slicers|timelines)\//.test(part.path)) {
      views.push({
        path: part.path,
        items: children(xml(part.source), part.path.startsWith("xl/timelines/") ? "timeline" : "slicer"),
      });
    }
  }
  for (const owner of saved.owners) {
    const sheet = model.sheets.find((s) => s.name === owner.name);
    if (!sheet) continue;
    for (const b of owner.links.filter((b) => b.type.endsWith("/pivotTable"))) {
      const part = parts.get(b.target),
        cache = targetPart(parts, part, "pivotCacheDefinition");
      if (!cache) continue;
      const def = xml(part.source);
      if (!caches.has(cache)) caches.set(cache, []);
      caches.get(cache).push({ sheet, part, def, name: def.getAttribute("name"), tabId: owner.tabId });
    }
  }
  saved.groups = [];
  for (const [cache, members] of caches) {
    if(cache.key==null) continue;
    const records = targetPart(parts, cache, "pivotCacheRecords");
    if (!records) continue;
    const root = xml(cache.source);
    const src = child(child(root, "cacheSource"), "worksheetSource");
    const tableName = src?.getAttribute("name");
    const owner =
      tableName &&
      model.sheets.find((s) =>
        s.tables?.some((t) => !t.pivotSource && (t.name === tableName || t.displayName === tableName)),
      );
    const named = owner && owner.tables.find((t) => t.name === tableName || t.displayName === tableName);
    const from = named?.range
      ? tableDataRange(named)
      : decodeRange(src?.getAttribute("ref")?.replaceAll("$", ""));
    if (!from || !src || relId(src)) continue;
    const linked = filters.filter((f) =>
      f.refs.some((n) =>
        members.some((m) => m.name === n.getAttribute("name") && m.tabId === n.getAttribute("tabId")),
      ),
    );
    // Never detach another cache's controls, even when view names repeat.
    if (
      linked.some((f) =>
        f.refs.some(
          (n) =>
            !members.some((m) => m.name === n.getAttribute("name") && m.tabId === n.getAttribute("tabId")),
        ),
      )
    )
      continue;
    const names = linked.map((f) => f.root.getAttribute("name"));
    const files = views.filter((v) => v.items.some((item) => names.includes(item.getAttribute("cache"))));
    if (files.some((v) => v.items.some((item) => !names.includes(item.getAttribute("cache"))))) continue;
    if (names.some((name) => !files.some((file) => file.items.some((n) => n.getAttribute("cache") === name))))
      continue;
    const attached = [];
    for (const { sheet, part, def, name, tabId } of members) {
      const range = decodeRange(child(def, "location")?.getAttribute("ref")?.replaceAll("$", ""));
      if (
        !range ||
        !bounded(range, sheet) ||
        sheet.tables?.some((t) => t.range && intersects(t.range, range))
      )
        break;
      const applicable = linked.filter((f) =>
        f.refs.some((n) => n.getAttribute("tabId") === tabId && n.getAttribute("name") === name),
      );
      let layout;
      try {
        layout = recoverLayout(
          def,
          root,
          applicable.filter((f) => !f.time),
          applicable.filter((f) => f.time),
          files,
          from.right - from.left + 1,
        );
      } catch {
        break;
      }
      if (!layout) break;
      // A cache can have controls on unrelated dashboard sheets. Keep
      // their actual owner and geometry independently of report locations.
      const slicerViews = {},
        timelineViews = {};
      let slicerIndex = 0;
      for (const filter of applicable) {
        const field = filter.time ? filter.field : layout.slicers[slicerIndex++];
        const controls = [];
        for (const file of files) {
          const owner = saved.owners.find((o) => o.links.some((l) => l.target === file.path));
          const tab = model.sheets.find((s) => s.name === owner?.name);
          for (const node of file.items) {
            if (node.getAttribute("cache") !== filter.root.getAttribute("name")) continue;
            const name = node.getAttribute("name");
            const anchor = tab?.excelSlicerAnchors?.find((s) =>
              descendants(xml(s), filter.time ? "timeslicer" : "slicer").some(
                (el) => el.getAttribute("name") === name,
              ),
            );
            if (tab) controls.push({ sheet: tab.name, name, anchor, view: serialize(node) });
          }
        }
        if (controls.length) (filter.time ? timelineViews : slicerViews)[field] = controls;
      }
      const sourceSheet = owner || model.sheets.find((s) => s.name === src.getAttribute("sheet"));
      if (!sourceSheet) break;
      const pivotSource = bindPivotSource(sourceSheet, {
        slicerViews,
        timelineViews,
        sheet: src.getAttribute("sheet"),
        range: from,
        layout,
        valueIndex: layout.values[0].field,
      });
      const table = {
        pivotSource,
        range,
        name,
        id: part.path,
        pivotNative: part.path,
        pivotStamp: reportStamp(sheet, range),
        pivotHeaderDepth: Number(child(def, "location").getAttribute("firstDataRow") || 1),
        showHeaderRow: true,
        showFilterButton: false,
        style: "PivotStyleMedium9",
      };
      if (!nativePivotPlan(model, sheet, table)) break;
      attached.push({ sheet, table });
    }
    if (attached.length !== members.length) continue;
    const tables = members.map((m) => m.part.path);
    const anchors = files.flatMap((f) => f.items.map((n) => n.getAttribute("name")));
    const paths = [
      ...tables,
      cache.path,
      records.path,
      ...linked.map((f) => f.path),
      ...files.map((f) => f.path),
    ];
    saved.groups.push({ tables, paths, anchors, names });
    for (const { sheet, table } of attached) (sheet.tables ??= []).push(table);
  }
}

function changedGroups(model) {
  const touched = new Set(
    model.sheets.flatMap((s) =>
      (s.tables || []).filter((t) => t.pivotNative && t.pivotLayout).map((t) => t.pivotNative),
    ),
  );
  return (model.excelPivots?.groups || []).filter((group) => group.tables.some((p) => touched.has(p)));
}
export function rebuildNative(model, table) {
  return (
    !!table.pivotLayout || changedGroups(model).some((group) => group.tables.includes(table.pivotNative))
  );
}

function withoutReferences(text, removed) {
  if (!text || !removed.size) return text;
  const root = xml(text);
  for (const node of [...root.getElementsByTagName("*")]) if (removed.has(relId(node))) node.remove();
  return [root, ...root.getElementsByTagName("*")].some((n) => relId(n)) ? serialize(root) : null;
}

// Replace the complete linked graph once. The stored snapshot is immutable,
// so cancelling an export or undoing an edit restores the original graph.
export function retainedPivots(model) {
  const saved = rebindNativeOwners(model, model.excelPivots);
  if (!saved) return saved;
  const groups = changedGroups(model);
  const replaced = new Set(groups.flatMap((g) => g.paths));
  for (const sheet of model.sheets) {
    for (const t of sheet.tables || []) if (t.pivotLayout && t.pivotNative) replaced.add(t.pivotNative);
  }
  if (!replaced.size) return saved;
  return {
    removedNames: groups.flatMap((g) => g.names),
    removedAnchors: new Set(groups.flatMap((g) => g.anchors)),
    parts: saved.parts.filter((p) => !replaced.has(p.path)),
    owners: saved.owners.map((o) => {
      const ids = new Set(o.links.filter((link) => replaced.has(link.target)).map((l) => l.id));
      return {
        ...o,
        links: o.links.filter((l) => !ids.has(l.id)),
        caches: withoutReferences(o.caches, ids),
        ext: o.ext.map((text) => withoutReferences(text, ids)).filter(Boolean),
      };
    }),
  };
}
