import { normalizeCustomViewGuid } from "./import-model.js";
import { add, child, children, xml, serialize } from "./excel-xml.js";

// The presence of xl/workbook.xml alone says nothing about its locks. Keep
// these objects on the corresponding model, not on a sheet index or path.
const bookOrder = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets"];
const afterErrors = new Set([
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
]);
const attrs = (node) =>
  Object.fromEntries(
    [...node.attributes]
      .filter((a) => !a.namespaceURI)
      .map((a) => [a.localName, a.value])
      .sort(([a], [b]) => a.localeCompare(b)),
  );
const direct = (root, names) =>
  children(root)
    .filter((n) => names.includes(n.localName))
    .map((n) => n.localName);

// Merge only attributes not owned by an editable model property. In
// particular, never restore a stale calendar, object visibility or code name.
function rememberAttributes(metadata, root, tag, managed) {
  const node = child(root, tag);
  if (!node) return;
  const fields = attrs(node);
  for (const key of managed) delete fields[key];
  if (Object.keys(fields).length) metadata[tag] = fields;
}

const compatibilityURI = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";
const compatibilityNS = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";

function versionExtension(root) {
  return children(child(root, "extLst"), "ext").find(n => n.getAttribute("uri")?.toUpperCase() === compatibilityURI);
}

function versionNode(extension) {
  return children(extension, "version").find(n => n.namespaceURI === compatibilityNS);
}

export function readBookMetadata(root) {
  const metadata = {};
  const version = versionNode(versionExtension(root));
  if (version) metadata.compatibilityVersion = attrs(version);
  rememberAttributes(metadata, root, "workbookPr", [
    "date1904", "codeName", "filterPrivacy", "showObjects", "defaultThemeVersion",
  ]);
  for (const tag of ["workbookProtection", "fileSharing"]) {
    const node = child(root, tag);
    if (node) metadata[tag] = attrs(node);
  }
  const unmanaged = direct(root, [
    "fileRecoveryPr",
    "webPublishing",
    "webPublishObjects",
    "smartTagPr",
    "smartTagTypes",
    "oleSize",
    "functionGroups",
  ]);
  if (unmanaged.length) metadata.unmanaged = unmanaged;
  return metadata;
}

export function readSheetMetadata(root, fonts) {
  const metadata = {};
  rememberAttributes(metadata, root, "sheetPr", ["codeName"]);
  rememberAttributes(metadata, root, "sheetFormatPr", ["defaultColWidth","defaultRowHeight","outlineLevelRow","outlineLevelCol","customHeight"]);
  const code = child(root, "sheetPr")?.getAttribute("codeName");
  if (code) metadata.codeName = code;
  const phonetics = child(root, "phoneticPr");
  if (phonetics) {
    const { fontId, ...properties } = attrs(phonetics);
    const font = fonts?.[Number(fontId)];
    metadata.phoneticPr = { properties, fontXml: font ? serialize(font) : null };
  }
  const errors = children(child(root, "ignoredErrors"), "ignoredError").map(attrs);
  if (errors.length) metadata.ignoredErrors = errors;
  const unmanaged = direct(root, [
    "cellWatches",
    "scenarios",
    "sortState",
    "smartTags",
    "dataConsolidate",
    "webPublishItems",
  ]);
  if (unmanaged.length) metadata.unmanaged = unmanaged;
  return metadata;
}

function setAttributes(node, fields) {
  for (const [name, value] of Object.entries(fields)) {
    if (/^[a-zA-Z_][a-zA-Z_0-9.-]*$/.test(name) && name !== "xmlns") node.setAttribute(name, String(value));
  }
}

function restoreBookMetadata(root, metadata) {
  if (metadata.compatibilityVersion) {
    const list = child(root, "extLst") || add(root, "extLst");
    const extension = versionExtension(root) || add(list, "ext", { uri: compatibilityURI });
    const version = versionNode(extension) || root.ownerDocument.createElementNS(compatibilityNS, "xlwcv:version");
    if (!version.parentNode) extension.appendChild(version);
    setAttributes(version, metadata.compatibilityVersion);
  }
  for (const tag of ["fileSharing", "workbookPr", "workbookProtection"]) {
    if (!metadata[tag]) continue;
    const before = children(root).find((n) => bookOrder.indexOf(n.localName) > bookOrder.indexOf(tag));
    const node = child(root, tag) || add(root, tag, {}, before);
    setAttributes(node, metadata[tag]);
  }
}

function restoreSheetMetadata(root, metadata, fontList, report) {
  if (metadata.sheetFormatPr) {
    const node=child(root,"sheetFormatPr")||add(root,"sheetFormatPr",{defaultRowHeight:15},child(root,"cols")||child(root,"sheetData"));
    setAttributes(node,metadata.sheetFormatPr);
  }
  // A worksheet default is independent of per-string ruby. Map the original
  // font into the new stylesheet because ExcelJS can renumber all fonts.
  if (metadata.phoneticPr) {
    const { properties, fontXml } = metadata.phoneticPr;
    if (fontList && fontXml) {
      const fonts = children(fontList, "font");
      let id = fonts.findIndex((f) => serialize(f) === fontXml);
      if (id < 0) {
        const font = xml(fontXml);
        if (font.localName !== "font" || font.namespaceURI !== fontList.namespaceURI)
          throw Error("Invalid phonetic font");
        id = fonts.length;
        fontList.appendChild(fontList.ownerDocument.importNode(font, true));
        fontList.setAttribute("count", String(id + 1));
      }
      const before = children(root).find(
        (n) =>
          [
            "conditionalFormatting",
            "dataValidations",
            "hyperlinks",
            "printOptions",
            "pageMargins",
            "pageSetup",
            "headerFooter",
            "rowBreaks",
            "colBreaks",
            "customProperties",
            "cellWatches",
            "ignoredErrors",
          ].includes(n.localName) || afterErrors.has(n.localName),
      );
      const node = child(root, "phoneticPr") || add(root, "phoneticPr", {}, before);
      setAttributes(node, properties);
      node.setAttribute("fontId", String(id));
    } else report?.("loss", "phoneticPr / font");
  }
  if (metadata.codeName || metadata.sheetPr) {
    const node = child(root, "sheetPr") || add(root, "sheetPr", {}, root.firstElementChild);
    if (metadata.sheetPr) setAttributes(node, metadata.sheetPr);
    if (metadata.codeName) node.setAttribute("codeName", metadata.codeName);
  }
  if (metadata.ignoredErrors?.length) {
    const before = children(root).find((n) => afterErrors.has(n.localName));
    const block = child(root, "ignoredErrors") || add(root, "ignoredErrors", {}, before);
    for (const n of children(block, "ignoredError")) n.remove();
    for (const fields of metadata.ignoredErrors) setAttributes(add(block, "ignoredError"), fields);
  }
}

export function shiftIgnoredErrors(sheet, context, shift) {
  const metadata = sheet.excelMetadata;
  if (!metadata?.ignoredErrors) return false;
  let changed = false;
  metadata.ignoredErrors = metadata.ignoredErrors.filter((entry) => {
    const sqref = entry.sqref
      .split(/\s+/)
      .map((r) => shift(r, context))
      .filter((r) => r && r !== "#REF!")
      .join(" ");
    if (sqref !== entry.sqref) changed = true;
    entry.sqref = sqref;
    return !!sqref;
  });
  if (!metadata.ignoredErrors.length) delete metadata.ignoredErrors;
  return changed;
}

function check(expected, actual, where, report) {
  for (const key of Object.keys(expected)) {
    if (key === "unmanaged") {
      for (const tag of expected[key])
        if (!actual.unmanaged?.includes(tag)) report?.("loss", where + " / " + tag);
    } else if (JSON.stringify(expected[key]) !== JSON.stringify(actual[key]))
      report?.("loss", where + " / " + key);
  }
}

// Last pass after query/pivot patching. Keep the cell block byte-for-byte,
// including rich text and phonetic runs. Check the serialized package again.
export async function restoreMetadata(zip, model, report, styles) {
  const fonts = child(styles, "fonts");
  const fontCount = fonts?.childElementCount;
  // Custom views are editable. Compare against the live IDs so deleting a
  // view on purpose does not look like a lost opaque object.
  const viewIds = (model.customViews || [])
    .filter((v) => v?.name?.trim())
    .map((v) => normalizeCustomViewGuid(v.guid || v.id || v.name));
  function checkViews(root, path, isBook) {
    const tag = isBook ? "customWorkbookView" : "customSheetView";
    const actual = new Set(
      children(child(root, tag + "s"), tag).map((n) => n.getAttribute("guid")?.toUpperCase()),
    );
    for (const guid of viewIds) if (!actual.has(guid)) report?.("loss", path + " / " + tag + " " + guid);
  }
  async function update(path, source, isBook = false) {
    const meta = source.excelMetadata;
    const patch = meta && Object.keys(meta).length;
    if (!patch && !viewIds.length) return;
    const original = await zip.file(path)?.async("text");
    if (!original) {
      report?.("loss", path);
      return;
    }
    const data =
      !isBook && original.match(/<sheetData\b[^>]*\/>|<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/)?.[0];
    const root = xml(data ? original.replace(data, "<sheetData/>") : original);
    if (!patch) return checkViews(root, path, isBook);
    if (isBook) restoreBookMetadata(root, meta);
    else restoreSheetMetadata(root, meta, fonts, report);
    let text = serialize(root);
    if (data) {
      if (!/<sheetData\s*\/>/.test(text)) throw Error("Missing sheetData: " + path);
      text = text.replace(/<sheetData\s*\/>/, () => data);
    }
    zip.file(path, text);
    const output = await zip.file(path).async("text");
    const saved = xml(data ? output.replace(data, "<sheetData/>") : output);
    checkViews(saved, path, isBook);
    check(
      meta,
      isBook ? readBookMetadata(saved) : readSheetMetadata(saved, children(fonts, "font")),
      source.name || path,
      report,
    );
  }
  await update("xl/workbook.xml", model, true);
  for (const [index, sheet] of model.sheets.entries())
    await update("xl/worksheets/sheet" + (index + 1) + ".xml", sheet);
  return fonts?.childElementCount !== fontCount;
}
