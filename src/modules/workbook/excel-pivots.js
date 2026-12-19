import {
  child,
  children,
  descendants,
  xml,
  serialize,
  signature,
  relationships,
  relsPath,
  relId,
  relativePart,
  uniqueRelId,
  add,
  contentType,
} from "./excel-xml.js";
import { ensureSlicerName } from "./excel-slicer-writer.js";
import { retainedPivots } from "./excel-pivot-layout.js";
import { decodeRange } from "../ui/help-and-utilities.js";

const book = "xl/workbook.xml";
const partPattern =
  /^xl\/(?:pivotTables\/pivotTable|pivotCache\/pivotCache(?:Definition|Records)|slicers\/slicer|slicerCaches\/slicerCache|timelines\/timeline|timelineCaches\/timelineCache)\d+\.xml$/;
const category = /^xl\/(?:pivotTables|pivotCache|slicers|slicerCaches|timelines|timelineCaches)\//;
const officeRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const relationshipTypes =
  /^http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/(?:pivotCacheDefinition|pivotCacheRecords|pivotTable)|schemas\.microsoft\.com\/office\/\d{4}\/relationships\/(?:slicerCache|slicer|timelineCache|timeline))$/;
const extensionNames = new Set([
  "slicerList",
  "slicerCaches",
  "timelineRefs",
  "timelineCacheRefs",
  "pivotCaches",
  "timelineCachePivotCaches",
]);
const isPivotAnchor = (n) =>
  descendants(n, "graphicData").some((g) =>
    /\/(?:slicer|timeslicer|timeline)$/i.test(g.getAttribute("uri") || ""),
  );
export { isPivotAnchor };

function sourceSignature(doc, model, resolve) {
  const source = child(doc, "cacheSource");
  const ref = child(source, "worksheetSource");
  if (source?.getAttribute("type") !== "worksheet" || !ref || relId(ref))
    return null;
  const name = ref.getAttribute("name");
  let sheet = model.sheets.find((s) => s.name === ref.getAttribute("sheet"));
  let range = decodeRange((ref.getAttribute("ref") || "").replaceAll("$", ""));
  if (name) {
    const matches = model.sheets.flatMap((s) =>
      (s.tables || []).filter((t) => t.name === name).map((t) => ({ sheet: s, range: t.range })),
    );
    if (matches.length === 1) ({ sheet, range } = matches[0]);
  }
  if (!sheet || !range) return null;
  const { top, bottom, left, right } = range;
  const values = [];
  for (const c of Object.values(sheet.cells)) {
    if (c.row < top || c.row > bottom || c.col < left || c.col > right || (!c.formula && c.raw == null))
      continue;
    values.push([c.row, c.col, c.formula ? [c.formula, resolve ? resolve(sheet, c) : c.cached] : c.raw]);
  }
  values.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  return signature([top, left, bottom, right, values]);
}

function binding(link, owner, paths) {
  const target = relativePart(owner, link.getAttribute("Target") || "");
  const type = link.getAttribute("Type");
  if (!relationshipTypes.test(type) || link.getAttribute("TargetMode") === "External" || !paths.has(target))
    throw new Error("Unsupported pivot relationship");
  return { id: link.getAttribute("Id"), target, type };
}

// External worksheet caches can carry a path link instead of a local
// cache record. Keep this reference opaque and never fetch its target.
function dependencies(part){
  if(!part.links)return [];
  return children(xml(part.links)).filter(link=>!(
    part.key==null && part.path.includes("pivotCacheDefinition") &&
    link.getAttribute("TargetMode")==="External" &&
    link.getAttribute("Type")===officeRels+"/externalLinkPath"
  ));
}
function checkParts(parts) {
  const names = new Set(parts.map((p) => p.path));
  if (names.size !== parts.length) throw new Error("Duplicate pivot part");
  for (const part of parts) {
    if (
      !partPattern.test(part.path) ||
      !/^application\/vnd\.(?:openxmlformats-officedocument\.spreadsheetml\.(?:pivotTable|pivotCacheDefinition|pivotCacheRecords)|ms-excel\.(?:slicerCache|slicer|timelineCache|timeline))\+xml$/.test(
        part.mime,
      )
    )
      throw new Error("Invalid pivot part");
    for (const link of dependencies(part)) binding(link, part.path, names);
  }
  return names;
}

async function captureOwner(zip, path, owner, parts, name) {
  const links = children(await relationships(zip, path))
    .filter((link) => relationshipTypes.test(link.getAttribute("Type")))
    .map((link) => binding(link, path, parts));
  const ext = children(child(owner, "extLst"), "ext")
    .filter((e) => children(e).some((c) => extensionNames.has(c.localName)))
    .map(serialize);
  const caches = path === book && child(owner, "pivotCaches");
  return { name, links, ext, caches: caches ? serialize(caches) : null };
}

// Cache IDs are workbook-wide. Carry the parts as a connected set but bind
// them to the NEW workbook/sheet relationships at save time.
export async function capturePivots(zip, model, bookXml, sheets) {
  const files = Object.keys(zip.files).filter((p) => category.test(p) && !zip.files[p].dir);
  if (!files.length) return;
  try {
    const types = xml(await zip.file("[Content_Types].xml").async("text"));
    const parts = [];
    for (const path of files.filter((p) => partPattern.test(p))) {
      const mime = children(types, "Override")
        .find((t) => t.getAttribute("PartName") === "/" + path)
        ?.getAttribute("ContentType");
      const source = await zip.file(path).async("text");
      const links = await zip.file(relsPath(path))?.async("text");
      const key = path.includes("pivotCacheDefinition") ? sourceSignature(xml(source), model) : null;
      // Opaque caches retain their native graph. They have no local
      // precedent that CWS can evaluate and must never be adopted as editable.
      if(path.includes("pivotCacheDefinition") && key==null)model.excelWarnings.push("pivot");
      parts.push({ path, mime, source, links, key });
    }
    const paths = checkParts(parts);
    if (!parts.length || files.some((p) => !paths.has(p) && !parts.some((item) => relsPath(item.path) === p)))
      throw new Error("Unknown pivot part");
    const bookRoot = xml(bookXml);
    const sourceTabs = children(child(bookRoot, "sheets"), "sheet");
    const owners = [await captureOwner(zip, book, bookRoot, paths, null)];
    for (const { path, name, root } of sheets) {
      const owner = await captureOwner(zip, path, root, paths, name);
      owner.tabId = sourceTabs.find((s) => s.getAttribute("name") === name)?.getAttribute("sheetId");
      if (owner.links.length || owner.ext.length) owners.push(owner);
    }
    const reached = new Set(owners.flatMap((o) => o.links.map((l) => l.target)));
    const byPath = new Map(parts.map((p) => [p.path, p]));
    for (const path of reached) {
      const p = byPath.get(path);
      for (const l of dependencies(p)) reached.add(binding(l, path, paths).target);
    }
    if (reached.size !== parts.length) throw new Error("Unbound pivot part");
    model.excelPivots = { owners, parts };
  } catch {
    model.excelWarnings.push("pivot");
  }
}

function mapReferences(element, ids) {
  for (const node of [element, ...element.getElementsByTagName("*")]) {
    const id = relId(node);
    if (!id) continue;
    if (!ids.has(id)) throw new Error("Dangling pivot relationship");
    node.setAttributeNS(officeRels, "r:id", ids.get(id));
  }
  return element;
}

async function prepareOwner(zip, owner, model, paths) {
  const index = owner.name == null ? -1 : model.sheets.findIndex((s) => s.name === owner.name);
  if (owner.name != null && index < 0) throw new Error("Pivot destination was removed");
  const path = index < 0 ? book : "xl/worksheets/sheet" + (index + 1) + ".xml";
  const text = await zip.file(path).async("text");
  const data = index >= 0 && text.match(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/)?.[0];
  const root = xml(data ? text.replace(data, "<sheetData/>") : text);
  const links = await relationships(zip, path);
  const ids = new Map();
  for (const item of owner.links) {
    if (!paths.has(item.target) || !relationshipTypes.test(item.type))
      throw new Error("Invalid workbook pivot binding");
    const id = uniqueRelId(links);
    ids.set(item.id, id);
    add(links, "Relationship", { Id: id, Type: item.type, Target: "/" + item.target });
  }
  if (owner.caches) {
    const caches = mapReferences(xml(owner.caches), ids);
    if (index >= 0 || caches.localName !== "pivotCaches" || child(root, "pivotCaches"))
      throw new Error("Unexpected cache list");
    const next = children(root).find((n) =>
      /^(smartTagPr|smartTagTypes|webPublishing|fileRecoveryPr|webPublishObjects|extLst)$/.test(n.localName),
    );
    root.insertBefore(caches, next || null);
  }
  for (const text of owner.ext) {
    const extension = mapReferences(xml(text), ids);
    if (extension.localName !== "ext" || children(extension).some((n) => !extensionNames.has(n.localName)))
      throw new Error("Unexpected extension");
    const list = child(root, "extLst") || add(root, "extLst");
    list.appendChild(extension);
  }
  const result = serialize(root);
  return {
    path,
    text: data ? result.replace(/<sheetData\s*\/>/, () => data) : result,
    links: serialize(links),
  };
}

export async function restorePivots(zip, model, types, report, resolve, retiredNames) {
  const saved = retainedPivots(model);
  if (!saved) return false;
  try {
    const paths = checkParts(saved.parts);
    const owners = await Promise.all(saved.owners.map((o) => prepareOwner(zip, o, model, paths)));
    // Excel's tabId is a sheetId, not the position in the workbook.
    // Rebind after a reorder or whenever ExcelJS renumbers sheet IDs.
    const doc = xml(owners.find((o) => o.path === book)?.text || (await zip.file(book).async("text")));
    const sheets = children(child(doc, "sheets"), "sheet");
    const tabs = new Map(
      saved.owners
        .filter((o) => o.tabId)
        .map((o) => [
          o.tabId,
          sheets.find((s) => s.getAttribute("name") === o.name)?.getAttribute("sheetId"),
        ]),
    );
    const parts = saved.parts.map((part) => {
      if (part.path.startsWith("xl/slicerCaches/")||part.path.startsWith("xl/timelineCaches/")) {
        const cache = xml(part.source);
        let changed = false;
        for (const node of children(child(cache, "pivotTables"), "pivotTable")) {
          const old = node.getAttribute("tabId");
          const id = tabs.get(old);
          if (id && id !== old) {
            node.setAttribute("tabId", id);
            changed = true;
          }
        }
        return changed ? { ...part, source: serialize(cache) } : part;
      }
      if (!part.path.includes("pivotCacheDefinition") || part.key == null) return part;
      const source = xml(part.source);
      if (part.key === sourceSignature(source, model, resolve)) return part;
      // Never present cached numbers as refreshed after the source changed.
      source.setAttribute("refreshOnLoad", "1");
      report?.("pivotRefresh");
      return { ...part, source: serialize(source) };
    });
    for (const item of owners) {
      zip.file(item.path, item.text);
      zip.file(relsPath(item.path), item.links);
    }
    for (const p of parts) {
      zip.file(p.path, p.source);
      if (p.links) zip.file(relsPath(p.path), p.links);
      contentType(types, p.path, p.mime);
    }
    const defined = child(doc, "definedNames");
    for (const node of children(defined, "definedName")) {
      if (!node.hasAttribute("localSheetId") && saved.removedNames?.includes(node.getAttribute("name")) && node.textContent === "#N/A") {
        retiredNames?.add(node.getAttribute("name"));
        node.remove();
      }
    }
    if (defined && !children(defined).length) defined.remove();
    for (const p of parts.filter((part) => part.path.startsWith("xl/slicerCaches/"))) {
      const name = xml(p.source).getAttribute("name");
      if (name) ensureSlicerName(doc, name);
    }
    zip.file(book, serialize(doc));
    return saved.removedAnchors || new Set();
  } catch {
    report?.("pivot");
    return false;
  }
}
