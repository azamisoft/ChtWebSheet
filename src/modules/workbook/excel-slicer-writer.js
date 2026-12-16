import { tableControl } from "./pivot-dependencies.js";
import {
  add,
  child,
  children,
  contentType,
  descendants,
  escapeXml,
  relationships,
  relsPath,
  relativePart,
  serialize,
  uniqueRelId,
  xml,
} from "./excel-xml.js";
import { drawingTarget, relationshipAttributes } from "./excel-drawings.js";
import { itemKey } from "./pivot-layout.js";
import { decodeRange } from "../ui/help-and-utilities.js";

const extNs = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const draw = "http://schemas.microsoft.com/office/drawing/2010/slicer";
const bookURI = "{BBE1A952-AA13-448E-AADC-164F8A28A991}";
const sheetURI = "{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}";

function bind(root, links, kind, target) {
  const book = kind === "slicerCache";
  const uri = book ? bookURI : sheetURI;
  const tag = book ? "slicerCaches" : "slicerList";
  const list = child(root, "extLst") || add(root, "extLst");
  const ext = children(list, "ext").find((n) => n.getAttribute("uri") === uri) || add(list, "ext", { uri });
  const nodes = child(ext, tag) || ext.appendChild(root.ownerDocument.createElementNS(extNs, "x14:" + tag));
  const id = uniqueRelId(links);
  add(links, "Relationship", {
    Id: id,
    Type: "http://schemas.microsoft.com/office/2007/relationships/" + kind,
    Target: target,
  });
  const item = root.ownerDocument.createElementNS(extNs, "x14:" + kind);
  item.setAttributeNS(office, "r:id", id);
  nodes.appendChild(item);
}

export function ensureSlicerName(book, name) {
  const before = children(book).find((n) =>
    /^(calcPr|oleSize|customWorkbookViews|pivotCaches|extLst)$/.test(n.localName),
  );
  const names = child(book, "definedNames") || add(book, "definedNames", {}, before);
  const old = children(names).find((n) => n.getAttribute("name")?.toLowerCase() === name.toLowerCase());
  if (!old) add(names, "definedName", { name }).textContent = "#N/A";
}

function anchor(id, name, column, offset, height) {
  return xml(
    '<xdr:oneCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      "<xdr:from><xdr:col>" +
      column +
      "</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" +
      offset +
      "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
      '<xdr:ext cx="1905000" cy="' +
      height +
      '"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' +
      id +
      '" name="' +
      name +
      '"/>' +
      '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="' +
      height +
      '"/></xdr:xfrm>' +
      '<a:graphic><a:graphicData uri="' +
      draw +
      '"><sle:slicer xmlns:sle="' +
      draw +
      '" name="' +
      name +
      '"/></a:graphicData></a:graphic>' +
      "</xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>",
  );
}
function nextPath(zip, kind) {
  let i = 0,
    path;
  do {
    path = "xl/" + kind + "s/" + kind + ++i + ".xml";
  } while (zip.file(path));
  return path;
}

function styledAnchor(name, style) {
  const frame = anchor(0, name, Math.floor(style.x / 64), Math.floor(style.y / 20), style.height * 9525);
  child(child(frame, "from"), "colOff").textContent = String((style.x % 64) * 9525);
  child(child(frame, "from"), "rowOff").textContent = String((style.y % 20) * 9525);
  for (const ext of descendants(frame, "ext")) ext.setAttribute("cx", String(style.width * 9525));
  return frame;
}
function nativeStyle(style) {
  return "SlicerStyleLight" + ({ blue: 2, green: 4, purple: 5, orange: 7, gray: 1 }[style?.color] || 1);
}
async function place(zip, types, { sheetPath, index }, controls) {
  const source = await zip.file(sheetPath).async("text");
  const body = source.match(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/)?.[0];
  const root = xml(body ? source.replace(body, "<sheetData/>") : source);
  const drawing = await drawingTarget(zip, sheetPath, root, types, index);
  const links = await relationships(zip, sheetPath);
  const existing = children(links).find((el) => el.getAttribute("Type")?.endsWith("/slicer"));
  const path = existing ? relativePart(sheetPath, existing.getAttribute("Target")) : nextPath(zip, "slicer");
  let id = Math.max(0, ...descendants(drawing.doc, "cNvPr").map((n) => Number(n.getAttribute("id")) || 0));
  const column = Math.min(16379, Math.max(...controls.map((c) => c.right)) + 1);
  const previous = existing && xml(await zip.file(path).async("text"));
  let offset = 1 + children(previous, "slicer").length * 16;
  const items = controls.map(({ caption, name, cache, rows, original, style }) => {
    const height = (50 + Math.min(rows, 9) * 26) * 9525;
    const frame = style
      ? styledAnchor(name, style)
      : original?.anchor
        ? xml(original.anchor)
        : anchor(0, name, column, offset, height);
    if (
      !/^(oneCell|twoCell|absolute)Anchor$/.test(frame.localName) ||
      relationshipAttributes(frame).length ||
      !descendants(frame, "slicer").some((n) => n.namespaceURI === draw)
    )
      throw Error("Invalid slicer drawing");
    for (const node of descendants(frame, "cNvPr")) node.setAttribute("id", String(++id));
    for (const node of descendants(frame, "slicer")) node.setAttribute("name", name);
    drawing.doc.appendChild(frame);
    offset += Math.ceil(height / 190500) + 1;
    if (original?.view) {
      const node = xml(original.view);
      if (node.localName !== "slicer" || node.namespaceURI !== extNs || relationshipAttributes(node).length)
        throw Error("Invalid slicer control");
      if (style) node.setAttribute("style", nativeStyle(style));
      node.setAttribute("cache", cache);
      node.setAttribute("name", name);
      return serialize(node);
    }
    return (
      '<slicer name="' +
      name +
      '" cache="' +
      cache +
      '" caption="' +
      escapeXml(caption) +
      '" rowHeight="228600" style="' +
      nativeStyle(style) +
      '"/>'
    );
  });
  if (previous) {
    for (const item of items)
      previous.appendChild(xml('<slicers xmlns="' + extNs + '">' + item + "</slicers>").firstElementChild);
  }
  zip.file(
    path,
    previous ? serialize(previous) : '<slicers xmlns="' + extNs + '">' + items.join("") + "</slicers>",
  );
  contentType(types, path, "application/vnd.ms-excel.slicer+xml");
  if (!existing) bind(root, links, "slicer", "../" + path.slice(3));
  zip.file(drawing.path, serialize(drawing.doc));
  zip.file(relsPath(sheetPath), serialize(links));
  const result = serialize(root);
  if (body && !/<sheetData\s*\/>/.test(result)) throw Error("Missing worksheet body");
  zip.file(sheetPath, body ? result.replace(/<sheetData\s*\/>/, () => body) : result);
}

export async function writeSlicers(zip, book, rels, types, caches, model) {
  if (!caches.length) return;
  const names = new Set(descendants(book, "definedName").map((n) => n.getAttribute("name")?.toLowerCase()));
  for (const f of zip.file(/^xl\/slicer(?:Cache)?s\/slicer(?:Cache)?\d+\.xml$/)) {
    const root = xml(await f.async("text"));
    for (const node of [root, ...children(root, "slicer")])
      names.add(node.getAttribute("name")?.toLowerCase());
  }
  const unique = (base) => {
    let i = 0,
      name = base;
    while (names.has(name.toLowerCase())) name = base + "_" + ++i;
    names.add(name.toLowerCase());
    return name;
  };
  const bySheet = new Map();
  for (const cache of caches) {
    const fields = new Set(cache.views.flatMap((v) => v.plan.layout.slicers));
    for (const field of fields) {
      const views = cache.views.filter((v) => v.plan.layout.slicers.includes(field));
      const { plan } = views[0],
        caption = plan.fields[field],
        values = plan.dictionaries[field].values;
      const cacheName = unique("Slicer_CWS_" + cache.xid + "_" + field);
      ensureSlicerName(book, cacheName);
      const selected = new Set(plan.layout.selections[field] || []);
      const items = values.map(
        (v, i) => '<i x="' + i + '" s="' + Number(!selected.size || selected.has(itemKey(v))) + '"/>',
      );
      const tables = views.map(
        (v) => '<pivotTable tabId="' + v.tabId + '" name="' + escapeXml(v.name) + '"/>',
      );
      const path = nextPath(zip, "slicerCache");
      zip.file(
        path,
        '<slicerCacheDefinition xmlns="' +
          extNs +
          '" name="' +
          cacheName +
          '" sourceName="' +
          escapeXml(caption) +
          '">' +
          "<pivotTables>" +
          tables.join("") +
          '</pivotTables><data><tabular pivotCacheId="' +
          cache.xid +
          '" crossFilter="none">' +
          '<items count="' +
          items.length +
          '">' +
          items.join("") +
          "</items></tabular></data></slicerCacheDefinition>",
      );
      contentType(types, path, "application/vnd.ms-excel.slicerCache+xml");
      bind(book, rels, "slicerCache", path.slice(3));
      const originals = views.find((v) => v.plan.slicerViews?.[field]?.length)?.plan.slicerViews[field];
      const owners = originals
        ?.map((original) => {
          const index = model.sheets.findIndex((s) => s.name === original.sheet);
          return { original, index, sheetPath: "xl/worksheets/sheet" + (index + 1) + ".xml", plan };
        })
        .filter((v) => v.index >= 0);
      for (const view of owners?.length ? owners : views) {
        if (!bySheet.has(view.index)) bySheet.set(view.index, { view, controls: [] });
        const { controls } = bySheet.get(view.index);
        if (!view.original && controls.some((c) => c.cache === cacheName)) continue;
        controls.push({
          caption,
          original: view.original,
          style: view.plan.layout.slicerStyles?.[field],
          name: unique(view.original?.name || "CWS_" + cache.xid + "_" + field + "_" + view.tabId),
          cache: cacheName,
          rows: values.length,
          right: decodeRange(view.plan.target).right,
        });
      }
    }
  }
  for (const { view, controls } of bySheet.values()) await place(zip, types, view, controls);
}

// Table IDs may be reassigned by ExcelJS. Match the table on its own sheet
// using the relationship and range, then read the actual tableColumn IDs.
async function tableBindings(zip, sheet, path) {
  const result = [];
  for (const link of children(await relationships(zip, path))) {
    if (!link.getAttribute("Type")?.endsWith("/table")) continue;
    const part = relativePart(path, link.getAttribute("Target"));
    const node = xml(await zip.file(part).async("text"));
    const r = decodeRange(node.getAttribute("ref")?.replaceAll("$", ""));
    const table = sheet.tables?.find(
      (t) =>
        !t.pivotSource &&
        t.range &&
        r &&
        ["top", "left", "bottom", "right"].every((k) => t.range[k] === r[k]),
    );
    if (table)
      result.push({
        table,
        id: node.getAttribute("id"),
        columns: children(child(node, "tableColumns"), "tableColumn"),
      });
  }
  return result;
}

export async function readTableSlicers(zip, model, owners) {
  const caches = model.excelPivots?.parts
    .filter((p) => p.path.startsWith("xl/slicerCaches/"))
    .map((part) => ({ part, node: descendants(xml(part.source), "tableSlicerCache")[0] }))
    .filter((c) => c.node);
  if (!caches?.length) return;
  for (const { name, path } of owners) {
    const sheet = model.sheets.find((s) => s.name === name);
    if (!sheet?.tables?.length) continue;
    for (const { table, id, columns } of await tableBindings(zip, sheet, path)) {
      for (const { part, node } of caches) {
        if (node.getAttribute("tableId") !== id) continue;
        const field = columns.findIndex((n) => n.getAttribute("id") === node.getAttribute("column"));
        if (field >= 0)
          (table.tableSlicers ??= []).push(tableControl(table, field, { cachePath: part.path }));
      }
    }
  }
}

// A re-opened table slicer already owns relationships. Edit its existing
// control and anchor, leaving unrelated drawings and caches untouched.
async function restyleTableControl(zip, cache, style) {
  const names = new Set();
  for (const file of zip.file(/^xl\/slicers\/slicer\d+\.xml$/)) {
    const root = xml(await file.async("text"));
    let changed = false;
    for (const item of children(root, "slicer")) {
      if (item.getAttribute("cache") !== cache) continue;
      names.add(item.getAttribute("name"));
      item.setAttribute("style", nativeStyle(style));
      changed = true;
    }
    if (changed) zip.file(file.name, serialize(root));
  }
  if (!names.size) return;
  for (const file of zip.file(/^xl\/drawings\/drawing\d+\.xml$/)) {
    const root = xml(await file.async("text"));
    let changed = false;
    for (const frame of children(root)) {
      const node = descendants(frame, "slicer").find(
        (n) => n.namespaceURI === draw && names.has(n.getAttribute("name")),
      );
      if (!node || relationshipAttributes(frame).length) continue;
      const replacement = styledAnchor(node.getAttribute("name"), style);
      const id = descendants(frame, "cNvPr")[0]?.getAttribute("id");
      if (!id) continue;
      descendants(replacement, "cNvPr")[0].setAttribute("id", id);
      root.replaceChild(replacement, frame);
      changed = true;
    }
    if (changed) zip.file(file.name, serialize(root));
  }
}
export async function writeTableSlicers(zip, model, types, report) {
  if (!model.sheets.some((s) => s.tables?.some((t) => t.tableSlicers?.length))) return;
  const path = "xl/workbook.xml";
  const book = xml(await zip.file(path).async("text"));
  const links = await relationships(zip, path);
  const used = new Set(descendants(book, "definedName").map((n) => n.getAttribute("name")?.toLowerCase()));
  for (const f of zip.file(/^xl\/slicers\/slicer\d+\.xml$/)) {
    for (const n of children(xml(await f.async("text")), "slicer"))
      used.add(n.getAttribute("name")?.toLowerCase());
  }
  function unique(base) {
    let name = base,
      i = 1;
    while (used.has(name.toLowerCase())) name = base + "_" + i++;
    used.add(name.toLowerCase());
    return name;
  }
  let changed = false;
  for (const [index, sheet] of model.sheets.entries()) {
    if (!sheet.tables?.some((t) => t.tableSlicers?.length)) continue;
    const sheetPath = "xl/worksheets/sheet" + (index + 1) + ".xml";
    const controls = [];
    const tables = await tableBindings(zip, sheet, sheetPath);
    for (const table of sheet.tables) {
      if (!table.tableSlicers?.length) continue;
      const binding = tables.find((b) => b.table === table);
      for (const { field, cachePath, style } of table.tableSlicers) {
        const col = binding?.columns[field];
        if (!col) {
          report?.("pivot", sheet.name);
          continue;
        }
        const caption = col.getAttribute("name");
        const id = binding.id,
          column = col.getAttribute("id");
        if (cachePath && /^xl\/slicerCaches\/slicerCache\d+\.xml$/.test(cachePath) && zip.file(cachePath)) {
          const root = xml(await zip.file(cachePath).async("text"));
          const node = descendants(root, "tableSlicerCache")[0];
          if (node) {
            if (style) await restyleTableControl(zip, root.getAttribute("name"), style);
            if (
              node.getAttribute("tableId") !== id ||
              node.getAttribute("column") !== column ||
              root.getAttribute("sourceName") !== caption
            ) {
              node.setAttribute("tableId", id);
              node.setAttribute("column", column);
              root.setAttribute("sourceName", caption);
              zip.file(cachePath, serialize(root));
            }
            continue;
          }
        }
        const part = nextPath(zip, "slicerCache");
        const cache = unique("Slicer_CWS_Table_" + id + "_" + column);
        const name = unique("CWS_Table_" + id + "_" + column);
        ensureSlicerName(book, cache);
        zip.file(
          part,
          '<slicerCacheDefinition xmlns="' +
            extNs +
            '" name="' +
            cache +
            '" sourceName="' +
            escapeXml(caption) +
            '">' +
            '<extLst><ext xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:tableSlicerCache tableId="' +
            id +
            '" column="' +
            column +
            '"/></ext></extLst></slicerCacheDefinition>',
        );
        contentType(types, part, "application/vnd.ms-excel.slicerCache+xml");
        bind(book, links, "slicerCache", part.slice(3));
        changed = true;
        controls.push({
          caption,
          name,
          cache,
          style,
          rows: table.range.bottom - table.range.top,
          right: table.range.right,
        });
      }
    }
    if (controls.length) await place(zip, types, { sheetPath, index }, controls);
  }
  if (changed) {
    zip.file(path, serialize(book));
    zip.file(relsPath(path), serialize(links));
  }
}
