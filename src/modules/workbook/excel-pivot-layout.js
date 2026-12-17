import { restoreRelationships } from "./pivot-model.js";
import { readPresentation } from "./pivot-presentation.js";
import { readNativeFields, dateStamp } from "./excel-pivot-fields.js";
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
    if (table.pivotSource?.modelEdges?.length) {
      const plan = plans?.find((p) => p.destination === sheet.name && p.tableId === table.id);
      const snapshot = plan?.projection ? plan.source : table.pivotSource.snapshot;
      if (snapshot && (!rebuildNative(model, table) || plan?.projection)) {
        const { sourceTable, sheet: name, modelEdges } = table.pivotSource;
        saved.push({ join: { sourceTable, name, modelEdges, snapshot }, range: table.range });
        continue;
      }
    }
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
    const comparisons =
      table.pivotLayout?.values?.flatMap((v, i) => (v.show === "yoy" ? [{ i, field: v.field }] : [])) || [];
    if (linked.length || comparisons.length || Object.keys(styles || {}).length)
      controls.push({
        range: table.range,
        comparisons,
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
    for (const { pivotSource, pivotLayout, range, pivotStamp, join } of payload.reports || payload) {
      if (join) {
        const { sourceTable, name, modelEdges, snapshot } = join;
        const attached = sheet.tables?.find(
          (t) => t.pivotNative && same(t.range, range) && t.pivotSource.sheet === snapshot,
        );
        const primary = model.sheets.find((s) => s.name === name);
        const root = primary?.tables?.find((t) => !t.pivotSource && t.name === sourceTable);
        if (
          !attached ||
          !root ||
          !Array.isArray(modelEdges) ||
          !modelEdges.every((e) => Array.isArray(e?.labels))
        )
          throw Error("Missing model source");
        restoreRelationships(model, modelEdges);
        attached.pivotSource = bindPivotSource(primary, {
          ...attached.pivotSource,
          sourceTable,
          modelEdges,
          snapshot,
          range: tableDataRange(root),
        });
        continue;
      }
      const source = model.sheets.find((s) => s.name === pivotSource.sheet);
      const table = sheet.tables?.find((t) => t.range && same(t.range, range));
      if (pivotSource.modelEdges) restoreRelationships(model, pivotSource.modelEdges);
      if (
        !table ||
        !source ||
        (source === sheet && intersects(range, pivotSource.range)) ||
        !bounded(range, sheet) ||
        !bounded(pivotSource.range, source) ||
        !validLayout(
          pivotLayout,
          pivotSource.range.right -
            pivotSource.range.left +
            1 +
            (pivotSource.modelEdges || []).reduce((n, e) => n + e.labels.length, 0),
        ) ||
        reportStamp(sheet, range) !== pivotStamp
      )
        throw Error("Stale pivot layout");
      Object.assign(table, { pivotSource: bindPivotSource(source, pivotSource), pivotLayout, pivotStamp });
    }
    if (payload.controls) {
      const charts = (sheet.images || []).filter((image) => image.chart);
      for (const { range, styles, linked, members, comparisons } of payload.controls) {
        const table = sheet.tables?.find((t) => t.range && same(t.range, range));
        if (!table) continue;
        const layout = table.pivotLayout || table.pivotSource?.layout;
        for (const { i, field } of comparisons || []) {
          const value = layout?.values?.[i];
          if (
            value?.field === field &&
            value?.show === "changePct" &&
            layout.groups?.[value.base]?.kind === "year"
          )
            value.show = "yoy";
        }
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
    case "d":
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
// Only analyze complete row caches. An OLAP hierarchy or a model binary
// alone cannot identify a measure's aggregation or reconstruct its facts.
export function externalRows(model, path) {
  const parts = new Map((model.excelPivots?.parts || []).map((p) => [p.path, p]));
  const cache = parts.get(path),
    file = targetPart(parts, cache, "pivotCacheRecords");
  if (!file) return null;
  const root = xml(cache.source);
  if (
    child(root, "cacheSource")?.getAttribute("type") !== "external" ||
    ["false", "0"].includes(root.getAttribute("saveData"))
  )
    return null;
  const fields = children(child(root, "cacheFields"), "cacheField").filter(
    (f) => !["0", "false"].includes(f.getAttribute("databaseField")),
  );
  const headers = fields.map((f) => f.getAttribute("name"));
  if (
    !fields.length ||
    fields.some((f) => f.hasAttribute("formula")) ||
    headers.some((h) => !h) ||
    new Set(headers.map(itemKey)).size !== headers.length
  )
    return null;
  const dictionaries = fields.map((f) => children(child(f, "sharedItems")));
  const rows = children(xml(file.source), "r");
  if (
    !rows.length ||
    (root.hasAttribute("recordCount") && rows.length !== Number(root.getAttribute("recordCount")))
  )
    return null;
  const records = [];
  for (const row of rows) {
    const values = children(row);
    if (values.length !== fields.length) return null;
    records.push(
      values.map((el, i) => {
        const v = el.getAttribute("v");
        const entry = el.localName === "x" && /^\d+$/.test(v) ? dictionaries[i][Number(v)] : el;
        if (!entry || (entry.localName !== "m" && !entry.hasAttribute("v")))
          throw Error("Missing cache value");
        const x = sharedValue(entry);
        if (typeof x === "number" && !Number.isFinite(x)) throw Error("Bad cache value");
        return x;
      }),
    );
  }
  return { headers, records };
}
function recoverLayout(def, cache, filters, times, files, width) {
  if (
    ["pivotFilters", "calculatedItems", "calculatedMembers"].some((tag) => child(def, tag)) ||
    flag(def, "dataOnRows")
  )
    return;
  const fields = children(child(cache, "cacheFields"), "cacheField");
  const rows = children(child(def, "rowFields")).map(indexOfField);
  const columns = children(child(def, "colFields")).map(indexOfField);
  if (columns.at(-1) === -2) columns.pop();
  const measures = children(child(def, "dataFields"));
  const values = measures.map((v) => ({
    field: Number(v.getAttribute("fld")),
    ...readPresentation(v),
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
  const reportFilters = {};
  const pages = new Map(
    children(child(def, "pageFields")).map((node) => [Number(node.getAttribute("fld")), node]),
  );
  for (const [i, f] of children(child(def, "pivotFields")).entries()) {
    const page = pages.get(i),
      items = children(child(f, "items")).filter((n) => n.hasAttribute("x"));
    const shared = children(child(fields[i], "sharedItems"));
    const hidden = items.some((n) => flag(n, "h"));
    if (!page && (!hidden || slicers.includes(i))) continue;
    if (!items.length || !shared.length) return;
    const active = page?.hasAttribute("item")
      ? [items[Number(page.getAttribute("item"))]]
      : items.filter((n) => !flag(n, "h"));
    if (!active.length || active.some((n) => !n || !shared[indexOfField(n)])) return;
    reportFilters[i] =
      active.length === items.length ? [] : active.map((n) => itemKey(sharedValue(shared[indexOfField(n)])));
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
  if (Object.keys(reportFilters).length) layout.filters = reportFilters;
  if (flag(def, "compact")) layout.display = "compact";
  else if (flag(def, "outline")) layout.display = "outline";
  if (layout.display || rows.length > 1)
    layout.repeat = rows.some((i) =>
      descendants(pivotFields[i], "pivotField").some((node) => flag(node, "fillDownLabels")),
    );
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
    const group = child(fields[id], "fieldGroup");
    const key = group?.hasAttribute("base") ? Number(group.getAttribute("base")) : id;
    (layout.subtotals ??= {})[key] = {
      op: aggregateNames[ops[0]] || "auto",
      position: enabledHere ? (flag(field, "subtotalTop") ? "above" : "below") : "none",
    };
  }
  return validLayout(layout, width) ? layout : null;
}

// Excel stores selected date members as timestamps. Recover the corresponding
// source keys (serial, text, or both) before comparing or refreshing a report.
function restoreDateSelection(layout, sheet, range) {
  for (const map of [layout.selections, layout.filters]) {
    for (const [id, list] of Object.entries(map || {})) {
      if (
        !list.length ||
        (!layout.timelines?.[id] && !["year", "month", "quarter", "day"].includes(layout.groups?.[id]?.kind))
      )
        continue;
      const selected = new Set(list),
        matched = new Set(),
        keys = new Set();
      for (let i = range.top + 1; i <= range.bottom; i++) {
        const c = sheet.cells[i + ":" + (range.left + Number(id))];
        const v = c?.formula ? c.cached : c?.raw;
        const k = itemKey(dateStamp(v));
        if (selected.has(k)) {
          keys.add(itemKey(v));
          matched.add(k);
        }
      }
      map[id] = [...keys, ...list.filter((k) => !matched.has(k))];
    }
  }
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
    if (cache.key == null) {
      const root = xml(cache.source);
      if (child(root, "cacheSource")?.getAttribute("type") === "external")
        for (const { sheet, def, name } of members) {
          const range = decodeRange(child(def, "location")?.getAttribute("ref")?.replaceAll("$", ""));
          if (range) (sheet.externalPivotViews ??= []).push({ externalCache: cache.path, range, name });
        }
      continue;
    }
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
            if (tab)
              controls.push({
                sheet: tab.name,
                name,
                anchor,
                view: serialize(node),
                ...(filter.time && members.some((m) => m.sheet === tab) ? { reportOwner: true } : {}),
              });
          }
        }
        if (controls.length) (filter.time ? timelineViews : slicerViews)[field] = controls;
      }
      const sourceSheet = owner || model.sheets.find((s) => s.name === src.getAttribute("sheet"));
      if (!sourceSheet) break;
      restoreDateSelection(layout, sourceSheet, from);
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
