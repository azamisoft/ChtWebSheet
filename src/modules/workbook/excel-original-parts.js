import {captureHostParts,writeHostParts} from "./excel-host-parts.js";
import { captureDocumentProperties, documentProperties } from "./excel-document-properties.js";
import { captureMargins, writeMargins } from "./excel-margin-images.js";
import { restorePrivateXml } from "./excel-private-xml.js";
import {
  add,
  child,
  children,
  descendants,
  serialize,
  xml,
  relativePart,
  relationships,
  relsPath,
  uniqueRelId,
  relation,
  contentType,
  typesOf,
} from "./excel-xml.js";
import {
  featureStyles,
  richPictures,
  readCellObjects,
  writeSparkLines,
  patchCellObjects,
} from "./excel-cell-objects.js";
import { readLegacy, writeLegacy } from "./excel-legacy-objects.js";

const book = "xl/workbook.xml";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const device = /^xl\/printerSettings\/[\w.-]+\.bin$/i;
// A producer may add a binary workbook metadata leaf without a file extension.
// It is unrelated to Excel's typed metadata.xml and must stay byte-for-byte.
function opaqueMetadata(path, type) {
  return (/^xl\/[\w-]+$/i.test(path) && /\/workbookmetadata$/i.test(type)) ||
    (/^xl\/model\/[\w.-]+\.data$/i.test(path) && /\/model$/i.test(type));
}
async function captureDevice(zip, sheet, path, saved) {
  const id = sheet.excelPrint?.printerId;
  if (!id) return;
  try {
    const rel = children(await relationships(zip, path)).find((r) => r.getAttribute("Id") === id);
    const key = relativePart(path, rel.getAttribute("Target"));
    if (
      !device.test(key) ||
      !validPath(key) ||
      rel.getAttribute("Type") !== office + "/printerSettings" ||
      rel.hasAttribute("TargetMode")
    )
      throw Error("Unsupported printer");
    sheet.excelPrint.device = { key, bytes: await zip.file(key).async("base64") };
    saved.inventory = saved.inventory.filter((k) => k !== key);
  } catch {
    saved.loss.push(sheet.name + " / printerSettings");
  }
}
async function restoreDevice(zip, sheet, path, root, types, report) {
  const deviceData = sheet.excelPrint?.device;
  if (!deviceData) return;
  const setup = child(root, "pageSetup");
  if (!setup || !device.test(deviceData.key) || !validPath(deviceData.key)) {
    report?.("loss", sheet.name + " / printerSettings");
    return;
  }
  const rels = await relationships(zip, path);
  let file = deviceData.key;
  for (let n = 1; zip.file(file); n++) file = "xl/printerSettings/printerSettings" + n + ".bin";
  zip.file(file, deviceData.bytes, { base64: true });
  contentType(types, file, "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings");
  setup.setAttributeNS(office, "r:id", relation(rels, "printerSettings", "../" + file.slice(3)));
  zip.file(relsPath(path), serialize(rels));
}
const preserved =
  /^(?:docProps\/custom\.xml|xl\/(?:connections\.xml|featurePropertyBag\/[\w.-]+\.xml|richData\/[\w.-]+\.xml|metadata\.xml))$/i;
// Managed parts may intentionally be deleted, renumbered, folded into another
// part or rebuilt by the editor. Audit the other payloads after all writers run.
const managed =
  /^(?:\[Content_Types\]\.xml|docProps\/(?:core|app)\.xml|xl\/(?:(?:workbook|styles|sharedStrings|calcChain|metadata)\.xml|comments\d*\.xml|(?:worksheets|threadedComments|persons|charts|drawings|media|pivotTables|pivotCache|slicers|slicerCaches|timelineCaches|timelines|tables|theme|ctrlProps)\/[^/]+))$/i;
const validPath = (path) =>
  typeof path === "string" && !path.includes("..") && !path.includes("\\") && !path.startsWith("/");
const image = /^xl\/media\/[\w.-]+\.(?:png|jpg|jpeg|gif|bmp|webp|tiff?)$/i;
async function linksAt(zip, path) {
  return path ? relationships(zip, path) : xml(await zip.file("_rels/.rels").async("text"));
}
function rebind(links, type, target) {
  const existing = children(links).find((n) => n.getAttribute("Type") === type);
  if (existing) {
    existing.setAttribute("Target", target);
    return;
  }
  add(links, "Relationship", { Id: uniqueRelId(links), Type: type, Target: target });
}
export async function readOriginals(zip, model, styleXml, owners) {
  const files = Object.keys(zip.files).filter((f) => !f.endsWith("/") && !f.endsWith(".rels"));
  const saved = { parts: [], media: [], loss: [], inventory: files.filter((f) => !managed.test(f)) };
  model.excelOriginal = saved;
  const chartPaths = new Set(model.sheets.map(s=>s.nativeChartSheet?.path).filter(Boolean));
  saved.inventory = saved.inventory.filter(path=>!chartPaths.has(path));
  await captureDocumentProperties(zip, saved);
  const ctx = {
    model,
    loss: saved.loss,
    pictures: {},
    features: featureStyles(
      styleXml ? xml(styleXml) : null,
      await zip.file("xl/featurePropertyBag/featurePropertyBag.xml")?.async("text"),
    ),
  };
  const mime = typesOf(xml(await zip.file("[Content_Types].xml").async("text")));
  for (const path of ["", book]) {
    const links = await linksAt(zip, path);
    for (const link of children(links)) {
      if (link.getAttribute("TargetMode") === "External") continue;
      const key = relativePart(path, link.getAttribute("Target"));
      const type = link.getAttribute("Type");
      const binary = opaqueMetadata(key, type);
      if ((!preserved.test(key) && !binary) || !validPath(key)) continue;
      if (key === "xl/metadata.xml" && !files.some((f) => f.startsWith("xl/richData/"))) continue;
      try {
        const source = await zip.file(key).async(binary ? "base64" : "text");
        const entry = { path: key, owner: path, type, mime: mime(key), source };
        if (zip.file(relsPath(key))) {
          const nested = await relationships(zip, key);
          for (const n of children(nested)) {
            const asset = relativePart(key, n.getAttribute("Target"));
            if (n.hasAttribute("TargetMode") || !image.test(asset) || !validPath(asset))
              throw Error("Unsupported nested relationship");
            if (!saved.media.some((m) => m.path === asset))
              saved.media.push({
                path: asset,
                mime: mime(asset),
                bytes: await zip.file(asset).async("base64"),
              });
          }
          entry.rels = serialize(nested);
        }
        saved.parts.push(entry);
      } catch {
        saved.loss.push(key);
      }
    }
  }
  try {
    ctx.pictures = await richPictures(zip, saved.media);
  } catch {
    saved.loss.push("xl/richData");
  }
  await captureHostParts(zip,model,owners);
  for (const { name, path, root } of owners) {
    const sheet = model.sheets.find((s) => s.name === name);
    await captureDevice(zip, sheet, path, saved);
    await captureMargins(zip, sheet, path, root, mime);
    const extras = children(child(root, "extLst"), "ext").filter(
      (e) =>
        !["{939AC294-8328-4F28-ABB7-005F133E9D72}", "{6C43A23C-2C28-4EE5-987C-250F07943A36}"].includes(
          e.getAttribute("uri"),
        ) &&
        !children(e).every((n) =>
          ["slicerList", "timelineRefs", "sparklineGroups", "conditionalFormattings", "dataValidations"].includes(n.localName),
        ),
    );
    if (extras.length)
      sheet.excelExtensions = extras.map((e) => ({ uri: e.getAttribute("uri"), label: child(e)?.localName }));
    try {
      if (
        ctx.features.size ||
        descendants(root, "sparklineGroup").length ||
        saved.parts.some((p) => p.path === "xl/metadata.xml")
      )
        readCellObjects(sheet, root, await zip.file(path).async("text"), ctx);
    } catch {
      saved.loss.push(name + " / cell objects");
    }
    try {
      await readLegacy(zip, sheet, path, root, ctx);
    } catch {
      saved.loss.push(name + " / notes, controls");
    }
  }
}

// Combine cell metadata generated for dynamic arrays with the imported
// value metadata. Preserve the 1-based vm indexes on cells and update type IDs.
async function metadata(zip, part) {
  const file = zip.file(part.path);
  if (!file) return part.source;
  const dest = xml(await file.async("text"));
  const src = xml(part.source);
  const types = child(dest, "metadataTypes");
  const mapping = new Map();
  children(child(src, "metadataTypes")).forEach((n, i) => {
    const name = n.getAttribute("name");
    let pos = children(types).findIndex((x) => x.getAttribute("name") === name);
    if (pos < 0) {
      pos = types.children.length;
      types.appendChild(n.cloneNode(true));
      for (const group of children(src, "futureMetadata").filter((g) => g.getAttribute("name") === name))
        dest.insertBefore(group.cloneNode(true), child(dest, "cellMetadata"));
    }
    mapping.set(String(i + 1), String(pos + 1));
  });
  types.setAttribute("count", types.children.length);
  const values = child(src, "valueMetadata");
  if (values) {
    for (const rc of descendants(values, "rc")) {
      const id = mapping.get(rc.getAttribute("t"));
      if (!id) throw Error("Unknown value metadata");
      rc.setAttribute("t", id);
    }
    dest.appendChild(values);
  }
  return serialize(dest);
}
function activeOriginals(model, saved) {
  // Edits can explicitly replace all images or remove control formatting.
  // In that case do not reattach the deleted payload under a stale vm index.
  const values =
    !saved.hadValues ||
    model.sheets.some((s) =>
      Object.values(s.cells).some((c) => c.excelValue && !c.formula && c.raw === c.excelValue.raw),
    );
  const features =
    !saved.hadFeatures || model.sheets.some((s) => Object.values(s.cells).some((c) => c.excelFeature));
  const keep = (path) =>
    !(
      (!values && /^xl\/(richData\/|metadata\.xml)/i.test(path)) ||
      (!features && /^xl\/featurePropertyBag\//i.test(path))
    );
  return {
    ...saved,
    media: values ? saved.media : [],
    parts: saved.parts.filter((p) => keep(p.path)),
    inventory: saved.inventory.filter(keep),
  };
}
async function restoreOriginals(zip, saved, types, report) {
  const media = new Map();
  for (const item of saved.media) {
    if (!image.test(item.path) || !validPath(item.path)) throw Error("Invalid rich media path");
    let file = item.path;
    let counter = 0;
    const suffix = file.split(".").at(-1);
    while (zip.file(file)) file = "xl/media/cwsValue" + ++counter + "." + suffix;
    zip.file(file, item.bytes, { base64: true });
    media.set(item.path, file);
    contentType(types, file, item.mime);
  }
  for (const owner of ["", book]) {
    const rels = await linksAt(zip, owner);
    let changed = false;
    for (const part of saved.parts.filter((p) => p.owner === owner)) {
      const binary = opaqueMetadata(part.path, part.type);
      if ((!preserved.test(part.path) && !binary) || !validPath(part.path) || !part.mime || !part.type)
        throw Error("Invalid original part");
      if (part.rels) {
        const links = xml(part.rels);
        for (const n of children(links)) {
          const asset = media.get(relativePart(part.path, n.getAttribute("Target")));
          if (!asset) throw Error("Missing rich media");
          n.setAttribute("Target", "../" + asset.slice(3));
        }
        zip.file(relsPath(part.path), serialize(links));
      }
      const content = part.path === "xl/metadata.xml" ? await metadata(zip, part) : part.source;
      zip.file(part.path, content, { base64: binary });
      contentType(types, part.path, part.mime);
      rebind(rels, part.type, owner ? part.path.slice(3) : part.path);
      changed = true;
    }
    if (changed) zip.file(owner ? relsPath(owner) : "_rels/.rels", serialize(rels));
  }
  await restorePrivateXml(zip, saved, types, report);
  for (const detail of saved.loss) report?.("loss", detail);
  for (const file of saved.inventory) if (!zip.file(file)) report?.("loss", file);
}
export async function restoreAndCheck(zip, model, types, styles, report) {
  const saved = model.excelOriginal;
  await documentProperties(zip, model, report);
  await writeHostParts(zip,model,types,report);
  if (saved && (saved.inventory.length || saved.parts.length || saved.privateXml?.length || saved.loss.length))
    await restoreOriginals(zip, activeOriginals(model, saved), types, report);
  const formats = new Map();
  for (const [index, sheet] of model.sheets.entries()) {
    const cells = Object.values(sheet.cells || {});
    const sparklines = cells.filter((c) => c.sparkline);
    const bound = cells.filter((c) => c.excelValue || c.excelFeature);
    if (
      !sheet.excelPrint?.device && !sheet.excelPrint?.pictures &&
      !sheet.excelExtensions &&
      !sheet.excelLegacy &&
      !sparklines.length &&
      !bound.length &&
      !cells.some((c) => c.excelNote)
    )
      continue;
    const path = "xl/worksheets/sheet" + (index + 1) + ".xml";
    const text = await zip.file(path).async("text");
    const data = text.match(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/)?.[0];
    const root = xml(data ? text.replace(data, "<sheetData/>") : text);
    if (sparklines.length) writeSparkLines(sheet, root);
    await restoreDevice(zip, sheet, path, root, types, report);
    await writeLegacy(zip, sheet, path, root, types, report);
    await writeMargins(zip, sheet, path, root, types, report);
    let result = serialize(root);
    if (data) result = result.replace(/<sheetData\s*\/>/, () => data);
    if (bound.length) result = patchCellObjects(sheet, result, styles, report, formats);
    zip.file(path, result);
    const loss = (detail) => report?.("loss", sheet.name + " / " + detail);
    for (const extension of sheet.excelExtensions || []) {
      const retained = children(child(root, "extLst"), "ext").some(
        (e) => e.getAttribute("uri") === extension.uri && child(e, extension.label),
      );
      if (!retained) loss(extension.label + " (" + extension.uri + ")");
    }
    if (sparklines.length !== descendants(root, "sparkline").length) loss("sparklines");
    if (bound.some((c) => c.excelFeature) && !zip.file(/^xl\/featurePropertyBag\//i).length)
      loss("cell controls");
    if (
      bound.some((c) => c.excelValue?.picture && !c.formula && c.raw === c.excelValue.raw) &&
      (!zip.file("xl/metadata.xml") || !zip.file(/^xl\/richData\//i).length)
    )
      loss("pictures");
    if (sheet.excelLegacy?.controls && !child(root, "legacyDrawing")) loss("form controls");
  }
  return formats.size > 0;
}
