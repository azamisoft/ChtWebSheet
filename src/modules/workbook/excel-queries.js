import {
  children,
  child,
  xml,
  serialize,
  relativePart,
  relationships,
  relsPath,
  contentType,
  relation,
} from "./excel-xml.js";
import { connections, modelTables, restoreRelationships } from "./pivot-model.js";
const book = "xl/workbook.xml";
const item = /^customXml\/item\d+\.xml$/i;
const props = /^customXml\/itemProps\d+\.xml$/i;
const query = /^xl\/queryTables\/queryTable\d+\.xml$/i;
const table = /^xl\/tables\/table\d+\.xml$/i;
const reference = (path, n) =>
  n.hasAttribute("TargetMode") ? "" : relativePart(path, n.getAttribute("Target") || "");
const kind = (n, k) => n.getAttribute("Type")?.endsWith("/" + k);
function decode(bytes) {
  const u16 = bytes[0] === 255 || bytes[1] === 0;
  return new TextDecoder(u16 ? "utf-16le" : bytes[0] === 254 ? "utf-16be" : "utf-8").decode(bytes);
}
// Extract the embedded M source for explicit local preview only. Keep the
// original Mashup container intact, including metadata and permissions.
async function definitions(text, Zip) {
  const bytes = Uint8Array.from(atob(text), (c) => c.charCodeAt(0)),
    view = new DataView(bytes.buffer);
  const len = view.getUint32(4, true);
  if (len > bytes.length - 8) throw Error("DataMashup");
  const archive = await Zip.loadAsync(bytes.subarray(8, 8 + len)),
    programs = [];
  for (const file of archive.file(/^Formulas\/[^/]+\.m$/i)) {
    const code = decode(await file.async("uint8array"));
    for (const match of code.matchAll(
      /(?:"(?:[^"]|"")*"|\/\/[^\n]*|\/\*[\s\S]*?\*\/|[^;"/]|\/(?![*/]))+;/g,
    )) {
      const m = match[0]
        .trim()
        .match(/^shared\s+(?:"([^"]+)"|#"((?:[^"]|"")+)"|([^\s=]+))\s*=\s*([\s\S]+);$/i);
      if (m) programs.push({ name: (m[1] || m[2] || m[3]).replaceAll('""', '"'), expression: m[4].trim() });
    }
  }
  return programs;
}
export async function readQueries(zip, model, Zip, owners) {
  const parts = (model.excelQueries = []);
  for (const n of children(await relationships(zip, book))) {
    const path = reference(book, n);
    if (!item.test(path) || !kind(n, "customXml")) continue;
    const root = xml(decode(await zip.file(path).async("uint8array")));
    if (root.namespaceURI === localNs && root.localName === "queries") {
      restoreLocal(model, root);
      model.excelOriginal.inventory = model.excelOriginal.inventory.filter((k) => k !== path);
      continue;
    }
    if (root.localName !== "DataMashup") continue;
    const entry = { path, bytes: await zip.file(path).async("base64"), properties: [] };
    for (const link of children(await relationships(zip, path))) {
      const part = reference(path, link);
      if (!props.test(part) || !kind(link, "customXmlProps")) throw Error("Custom XML");
      entry.properties.push({ path: part, bytes: await zip.file(part).async("base64") });
    }
    parts.push(entry);
    try {
      (model.excelPrograms ??= []).push(...(await definitions(root.textContent, Zip)));
    } catch {
      model.excelWarnings.push("links");
    }
  }
  const candidates = Object.keys(zip.files).filter((path) => query.test(path));
  if (!candidates.length) return;
  for (const path of [
    ...Object.keys(zip.files).filter((file) => table.test(file)),
    ...owners.map((s) => s.path),
  ]) {
    for (const n of children(await relationships(zip, path))) {
      const file = reference(path, n);
      if (!kind(n, "queryTable") || !query.test(file)) continue;
      const entry = { path: file, bytes: await zip.file(file).async("base64") };
      if (table.test(path)) {
        const root = xml(await zip.file(path).async("string"));
        entry.name = root.getAttribute("displayName") || root.getAttribute("name");
        entry.attrs = Object.fromEntries(
          ["tableType", "connectionId"]
            .filter((k) => root.hasAttribute(k))
            .map((k) => [k, root.getAttribute(k)]),
        );
        entry.fields = children(child(root, "tableColumns"), "tableColumn").map((c) => [
          c.getAttribute("name"),
          c.getAttribute("queryTableFieldId"),
        ]);
        const t = model.sheets
          .flatMap((s) => s.tables || [])
          .find((t) => (t.name || t.displayName) === entry.name);
        if (t) t.excelQueryPath = file;
      } else {
        const sheet = model.sheets.find((s) => s.name === owners.find((o) => o.path === path)?.name);
        if (!sheet) throw Error(file);
        (sheet.excelQueryPaths ??= []).push(file);
      }
      parts.push(entry);
    }
  }
}
async function link(zip, owner, kind, target) {
  const links = await relationships(zip, owner);
  relation(links, kind, target);
  zip.file(relsPath(owner), serialize(links));
}
export async function writeQueries(zip, model, types, report) {
  for (const { path, bytes, properties, name, attrs, fields } of model.excelQueries || []) {
    if (item.test(path)) {
      for (const prop of properties) {
        if (!props.test(prop.path)) throw Error("Custom XML");
        zip.file(prop.path, prop.bytes, { base64: true });
        contentType(
          types,
          prop.path,
          "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
        );
        await link(zip, path, "customXmlProps", prop.path.slice(10));
      }
      zip.file(path, bytes, { base64: true });
      contentType(types, path, "application/xml");
      await link(zip, book, "customXml", "../" + path);
      continue;
    }
    if (!query.test(path)) throw Error("Query table");
    let owner;
    if (name) {
      const original = model.sheets.flatMap((s) => s.tables || []).find((t) => t.excelQueryPath === path);
      const target = original?.name || original?.displayName || name;
      for (const file of Object.keys(zip.files).filter((f) => table.test(f))) {
        const root = xml(await zip.file(file).async("string"));
        if ((root.getAttribute("displayName") || root.getAttribute("name")) !== target) continue;
        const columns = children(child(root, "tableColumns"), "tableColumn");
        if (
          columns.length !== fields.length ||
          columns.some((c, i) => c.getAttribute("name") !== fields[i][0])
        )
          break;
        for (const k of ["tableType", "connectionId"]) if (attrs[k]) root.setAttribute(k, attrs[k]);
        columns.forEach((c, i) => {
          if (fields[i][1]) c.setAttribute("queryTableFieldId", fields[i][1]);
        });
        zip.file(file, serialize(root));
        owner = file;
        break;
      }
    } else {
      const i = model.sheets.findIndex((s) => s.excelQueryPaths?.includes(path));
      if (i >= 0) owner = "xl/worksheets/sheet" + (i + 1) + ".xml";
    }
    if (!owner) {
      report("loss", path);
      continue;
    }
    zip.file(path, bytes, { base64: true });
    contentType(types, path, "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml");
    await link(zip, owner, "queryTable", "../" + path.slice(3));
  }
  await writeLocal(zip, model, types, report);
}

// CWS-authored expressions are not native Power Pivot measures. Save local
// recipes separately from the producer's opaque Mashup and never store auth
// details, remote sources or automatic refresh instructions here.
const localNs = "urn:cht-websheet:queries:v1";
function restoreLocal(model, root) {
  const data = JSON.parse(root.textContent);
  for (const q of data.queries) {
    const index = model.sheets.findIndex((s) => s.name === q.sheet);
    if (index < 0) continue;
    const sheet = model.sheets[index],
      r = q.range;
    if (
      !r ||
      ![r.top, r.bottom, r.left, r.right].every((n) => Number.isInteger(n) && n >= 1) ||
      r.bottom < r.top ||
      r.right < r.left ||
      r.bottom > sheet.rowCount ||
      r.right > sheet.colCount
    )
      continue;
    if (
      !q.steps?.length ||
      !q.steps.every(
        (s) =>
          s.type === "expression" && typeof s.expression === "string" && ["M", "DAX"].includes(s.language),
      )
    )
      continue;
    const name = String(q.name);
    (sheet.queries ??= []).push({
      name,
      id: crypto.randomUUID(),
      sourceName: name,
      sourceType: "blankQuery",
      loadMode: "table",
      transformSteps: q.steps.map(({ type, language, expression }) => ({ type, language, expression })),
      hasHeader: true,
      refreshWithAll: true,
      range: { sheetIndex: index, top: r.top, left: r.left, bottom: r.bottom, right: r.right },
    });
  }
  restoreRelationships(model, data.edges || []);
}
async function writeLocal(zip, model, types, report) {
  const queries = [];
  for (const sheet of model.sheets) {
    for (const q of sheet.queries || []) {
      const steps = q.transformSteps;
      if (!steps?.some((s) => s.type === "expression")) continue;
      if (q.sourceType !== "blankQuery" || !q.range || !steps.every((s) => s.type === "expression")) {
        report?.("loss", q.name + " / M / DAX");
        continue;
      }
      queries.push({
        sheet: sheet.name,
        name: q.name,
        range: q.range,
        steps: steps.map(({ type, language, expression }) => ({ type, language, expression })),
      });
    }
  }
  if (!queries.length) return;
  const data = xml('<queries xmlns="' + localNs + '"/>');
  data.textContent = JSON.stringify({ queries, edges: connections(model, modelTables(model)) });
  let i = 1;
  while (
    zip.file("customXml/item" + i + ".xml") ||
    model.excelOriginal?.inventory?.includes("customXml/item" + i + ".xml")
  )
    i++;
  const path = "customXml/item" + i + ".xml";
  zip.file(path, serialize(data));
  contentType(types, path, "application/xml");
  await link(zip, book, "customXml", "../" + path);
}
