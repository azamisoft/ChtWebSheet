import {
  xml,
  add,
  child,
  children,
  descendants,
  serialize,
  contentType,
  escapeXml,
  relationships,
  relsPath,
  relativePart,
  uniqueRelId,
} from "./excel-xml.js";
import { ensureSlicerName } from "./excel-slicer-writer.js";
import { drawingTarget, relationshipAttributes } from "./excel-drawings.js";
import { periods, isoDay } from "./pivot-analytics.js";
import { decodeRange } from "../ui/help-and-utilities.js";
const x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const graphic = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const schemas = "http://schemas.microsoft.com/office/2011/relationships/";
const iso = (d) => d + "T00:00:00";
const shift = (day, n) => new Date(Date.parse(day) + 86400000 * n).toISOString().slice(0, 10);
// Excel selections are finite, end-exclusive intervals. Preserve an
// unbounded side for future refreshes only while the native selection is
// unchanged. A later selection made in Excel always takes precedence.
const openNs = "urn:cht-websheet:timeline-bounds:1";
function limits(plan, field) {
  const { first, last } = plan.native.columns[field].dates;
  const { start, end } = plan.layout.timelines[field];
  const min = first.slice(0, 10),
    max = last.slice(0, 10);
  return {
    first: min,
    last: max,
    active: !!(start || end),
    start: start || (end && end < min ? end : min),
    end: end || (start && start > max ? start : max),
  };
}
function serial(d, mac) {
  const num = Date.parse(d) / 86400000 + 25569;
  return mac ? num - 1462 : num < 61 ? num - 1 : num;
}
export function timelineFilters(plan) {
  const filters = [];
  for (const field of Object.keys(plan.layout.timelines || {})) {
    const { active, start, end } = limits(plan, field);
    if (!active) continue;
    filters.push(
      '<filter fld="' +
        field +
        '" type="dateBetween" id="' +
        (Number(field) + 1) +
        '" evalOrder="-1"><autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="' +
        serial(start, plan.mac) +
        '"/><customFilter operator="lessThanOrEqual" val="' +
        serial(end, plan.mac) +
        '"/></customFilters></filterColumn></autoFilter><extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" xmlns:x15="' +
        x15 +
        '"><x15:pivotFilter useWholeDay="1"/></ext></extLst></filter>',
    );
  }
  return filters.length ? '<filters count="' + filters.length + '">' + filters.join("") + "</filters>" : "";
}
function bind(owner, rels, kind, target) {
  const uri =
    kind === "timeline" ? "{7E03D99C-DC04-49d9-9315-930204A7B6E9}" : "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}";
  const list = child(owner, "extLst") || add(owner, "extLst");
  const ext = children(list, "ext").find((n) => n.getAttribute("uri") === uri) || add(list, "ext", { uri });
  const tag = kind + "Ref";
  const links =
    child(ext, tag + "s") || ext.appendChild(owner.ownerDocument.createElementNS(x15, "x15:" + tag + "s"));
  const id = uniqueRelId(rels);
  add(rels, "Relationship", { Id: id, Type: schemas + kind, Target: target });
  add(links, "x15:" + tag).setAttributeNS(office, "r:id", id);
}
function filePath(zip, kind) {
  for (let i = 1; ; i++) {
    const path = "xl/" + kind + "s/" + kind + i + ".xml";
    if (!zip.file(path)) return path;
  }
}
function cacheXml(name, xid, field, views) {
  const plan = views[0].plan;
  const { active, start, end, first, last } = limits(plan, field);
  const original = plan.layout.timelines[field];
  const open =
    active && (!original.start || !original.end)
      ? ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:cws="' +
        openNs +
        '" mc:Ignorable="cws" cws:open="' +
        (!original.start ? "start" : "end") +
        '" cws:interval="' +
        start +
        "/" +
        end +
        '"'
      : "";
  const range = (tag, from, to) =>
    "<" +
    tag +
    ' startDate="' +
    iso(from) +
    '" endDate="' +
    iso(shift(to, 1)) +
    '"' +
    (tag === "selection" ? open : "") +
    "/>";
  const min = (first < start ? first : start).slice(0, 4) + "-01-01";
  const max = (last > end ? last : end).slice(0, 4) + "-12-31";
  return (
    '<timelineCacheDefinition xmlns="' +
    x15 +
    '" name="' +
    name +
    '" sourceName="' +
    escapeXml(plan.fields[field]) +
    '"><pivotTables>' +
    views.map((v) => '<pivotTable tabId="' + v.tabId + '" name="' + escapeXml(v.name) + '"/>').join("") +
    '</pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="' +
    xid +
    '" filterType="' +
    (active ? "dateBetween" : "unknown") +
    '">' +
    (active ? range("selection", start, end) : "") +
    range("bounds", min, max) +
    "</state></timelineCacheDefinition>"
  );
}
function anchor(name, id, column, row) {
  return xml(
    '<xdr:oneCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:tsle="' +
      graphic +
      '"><xdr:from><xdr:col>' +
      column +
      "</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" +
      row +
      '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="4191000" cy="1143000"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' +
      id +
      '" name="' +
      escapeXml(name) +
      '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="4191000" cy="1143000"/></xdr:xfrm><a:graphic><a:graphicData uri="' +
      graphic +
      '"><tsle:timeslicer name="' +
      escapeXml(name) +
      '"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>',
  );
}
async function place(zip, types, { sheetPath, index }, controls) {
  const source = await zip.file(sheetPath).async("text");
  const body = source.match(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/)?.[0];
  const root = xml(body ? source.replace(body, "<sheetData/>") : source);
  const drawing = await drawingTarget(zip, sheetPath, root, types, index);
  const rels = await relationships(zip, sheetPath);
  const old = children(rels).find((n) => n.getAttribute("Type") === schemas + "timeline");
  const path = old ? relativePart(sheetPath, old.getAttribute("Target")) : filePath(zip, "timeline");
  const views = old ? xml(await zip.file(path).async("text")) : xml('<timelines xmlns="' + x15 + '"/>');
  let id = Math.max(0, ...descendants(drawing.doc, "cNvPr").map((n) => Number(n.getAttribute("id")) || 0));
  let row = 1;
  for (const node of children(drawing.doc)) {
    const top = Number(child(child(node, "from"), "row")?.textContent || 0);
    const bottom = Number(child(child(node, "to"), "row")?.textContent || 0);
    row = Math.max(
      row,
      bottom + 1,
      top + 1 + Math.ceil(Number(child(node, "ext")?.getAttribute("cy") || 0) / 190500),
    );
  }
  for (const { field, cache, view, original } of controls) {
    const { plan } = view,
      t = plan.layout.timelines[field];
    const name = original?.name || cache + "_View_" + view.tabId;
    const opts = {
      name,
      cache,
      caption: plan.fields[field],
      level: periods.indexOf(t.unit),
      selectionLevel: periods.indexOf(t.unit),
      scrollPosition: iso(limits(plan, field).start),
    };
    if (original?.view) {
      const v = xml(original.view);
      if (v.namespaceURI !== x15 || v.localName !== "timeline" || relationshipAttributes(v).length)
        throw Error("Invalid timeline view");
      for (const [k, val] of Object.entries(opts)) v.setAttribute(k, val);
      views.appendChild(v);
    } else add(views, "timeline", opts);
    const frame = original?.anchor
      ? xml(original.anchor)
      : anchor(name, id + 1, Math.min(16375, decodeRange(plan.target).right + 1), Math.min(1048568, row));
    if (
      !/^(oneCell|twoCell|absolute)Anchor$/.test(frame.localName) ||
      relationshipAttributes(frame).length ||
      !descendants(frame, "timeslicer").some(
        (n) => n.namespaceURI === graphic && n.getAttribute("name") === name,
      )
    )
      throw Error("Invalid timeline drawing");
    for (const nv of descendants(frame, "cNvPr")) nv.setAttribute("id", ++id);
    drawing.doc.appendChild(frame);
    row += 8;
  }
  if (!old) bind(root, rels, "timeline", "../" + path.slice(3));
  zip.file(path, serialize(views));
  contentType(types, path, "application/vnd.ms-excel.timeline+xml");
  zip.file(drawing.path, serialize(drawing.doc));
  zip.file(relsPath(sheetPath), serialize(rels));
  const out = serialize(root);
  const result = body ? out.replace(/<sheetData\s*\/>/, () => body) : out;
  if (body && !result.includes(body)) throw Error("Missing worksheet data");
  zip.file(sheetPath, result);
}
export async function writeTimelines(zip, book, rels, types, caches, model) {
  const bySheet = new Map();
  const names = new Set(descendants(book, "definedName").map((n) => n.getAttribute("name").toLowerCase()));
  for (const { views, xid } of caches) {
    const fields = new Set(views.flatMap((v) => Object.keys(v.plan.layout.timelines || {})));
    for (const field of fields) {
      const linked = views.filter((v) => v.plan.layout.timelines?.[field]);
      const path = filePath(zip, "timelineCache");
      let name = "NativeTimeline_CWS_" + xid + "_" + field;
      while (names.has(name.toLowerCase())) name += "_";
      names.add(name.toLowerCase());
      ensureSlicerName(book, name);
      zip.file(path, cacheXml(name, xid, field, linked));
      contentType(types, path, "application/vnd.ms-excel.timelineCache+xml");
      bind(book, rels, "timelineCache", path.slice(3));
      const originals = linked.find((v) => v.plan.timelineViews?.[field]?.length)?.plan.timelineViews[field];
      const locations = originals
        ?.map((original) => {
          const index = model.sheets.findIndex((s) => s.name === original.sheet);
          return {
            original,
            view: { ...linked[0], index, sheetPath: "xl/worksheets/sheet" + (index + 1) + ".xml" },
          };
        })
        .filter(
          ({ view, original }) =>
            view.index >= 0 && (!original.reportOwner || linked.some((v) => v.index === view.index)),
        );
      // Keep existing dashboard anchors, but a report connected after
      // import also needs its own control if it had no saved view.
      const targets = locations || [];
      const addAll = !targets.length;
      for (const view of linked) {
        if (
          (addAll || !view.plan.timelineViews?.[field]?.length) &&
          !targets.some((t) => t.view.index === view.index)
        )
          targets.push({ view });
      }
      for (const { view, original } of targets) {
        if (!bySheet.has(view.index)) bySheet.set(view.index, { view, controls: [] });
        const bucket = bySheet.get(view.index);
        if (!original && bucket.controls.some((c) => c.cache === name)) continue;
        bucket.controls.push({ view, field, cache: name, original });
      }
    }
  }
  for (const { view, controls } of bySheet.values()) await place(zip, types, view, controls);
}
export function readTimelines(def, cache, filters, files, layout) {
  const active = new Set();
  for (const f of filters) {
    const names = children(child(cache, "cacheFields")).map((n) => n.getAttribute("name"));
    const i = names.indexOf(f.root.getAttribute("sourceName"));
    const x = descendants(cache, "pivotCacheDefinition").find((n) => n.hasAttribute("pivotCacheId"));
    const state = child(f.root, "state"),
      selection = child(state, "selection");
    const view = files
      .flatMap((v) => v.items)
      .find((n) => n.getAttribute("cache") === f.root.getAttribute("name"));
    const unit = periods[Number(view?.getAttribute("level"))];
    if (
      i < 0 ||
      !unit ||
      !view ||
      !x ||
      !state ||
      state.getAttribute("pivotCacheId") !== x.getAttribute("pivotCacheId") ||
      !["dateBetween", "unknown"].includes(state.getAttribute("filterType"))
    )
      return false;
    const start = selection ? isoDay(selection.getAttribute("startDate")) : "";
    const until = selection ? isoDay(selection.getAttribute("endDate")) : "";
    if (selection && (!start || !until || start >= until)) return false;
    if (selection) active.add(i);
    const end = until ? shift(until, -1) : "";
    const open =
      selection?.getAttributeNS(openNs, "interval") === start + "/" + end
        ? selection.getAttributeNS(openNs, "open")
        : null;
    (layout.timelines ??= {})[i] = {
      unit,
      start: open === "start" ? "" : start,
      end: open === "end" ? "" : end,
    };
    f.field = i;
  }
  const applied = children(child(def, "filters"), "filter");
  return (
    applied.length === active.size &&
    applied.every(
      (n) => n.getAttribute("type") === "dateBetween" && active.delete(Number(n.getAttribute("fld"))),
    )
  );
}
