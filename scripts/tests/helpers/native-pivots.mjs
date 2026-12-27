import assert from "node:assert/strict";
import { mkdir, writeFile } from "node:fs/promises";
import { posix, join } from "node:path";
import JSZip from "jszip";
import { JSDOM } from "jsdom";

const relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const all = (node, tag) => Array.from(node.getElementsByTagNameNS("*", tag));
const one = (node, tag) => {
  const nodes = all(node, tag);
  assert.equal(nodes.length, 1, tag);
  return nodes[0];
};

// Verify the actual relationship targets, not just a set of conventional
// filenames. Excel can renumber relations when it saves the workbook.
export async function assertNativeReports(buffer, name, selected) {
  if (process.env.CWS_NATIVE_FIXTURE_DIR) {
    await mkdir(process.env.CWS_NATIVE_FIXTURE_DIR, { recursive: true });
    await writeFile(join(process.env.CWS_NATIVE_FIXTURE_DIR, name + ".xlsx"), buffer);
  }
  const zip = await JSZip.loadAsync(buffer);
  const parser = new new JSDOM("").window.DOMParser();
  const read = async (path) => {
    const file = zip.file(path);
    assert.ok(file, path);
    const doc = parser.parseFromString(await file.async("text"), "application/xml");
    assert.equal(all(doc, "parsererror").length, 0, path);
    return doc.documentElement;
  };
  const resolve = async (path, type, ref) => {
    const links = await read(posix.join(posix.dirname(path), "_rels", posix.basename(path) + ".rels"));
    const matches = all(links, "Relationship").filter(
      (n) =>
        n.getAttribute("Type").endsWith("/" + type) &&
        (!ref || ref.getAttributeNS(relationship, "id") === n.getAttribute("Id")),
    );
    assert.equal(matches.length, 1, path + " -> " + type);
    const rel = matches[0].getAttribute("Target");
    return rel.startsWith("/") ? rel.slice(1) : posix.join(posix.dirname(path), rel);
  };
  const book = "xl/workbook.xml",
    root = await read(book);
  const pc = one(root, "pivotCache");
  const cachePath = await resolve(book, "pivotCacheDefinition", pc);
  const cache = await read(cachePath);
  const cacheId = one(cache, "pivotCacheDefinition").getAttribute("pivotCacheId");
  assert.ok(Number(cacheId) > 0);
  const source = one(cache, "worksheetSource");
  assert.equal(source.getAttribute("sheet"), "Sales");
  assert.equal(source.getAttribute("ref"), "A1:D6");
  const fields = all(cache, "cacheField").map((f) => [
    f.getAttribute("name"),
    Array.from(one(f, "sharedItems").children, (x) => x.getAttribute("v")),
  ]);
  const records = await read(await resolve(cachePath, "pivotCacheRecords"));
  const rows = all(records, "r").map((r) =>
    all(r, "x").map((x, i) => fields[i][1][Number(x.getAttribute("v"))]),
  );
  assert.equal(rows.length, 5);
  assert.deepEqual(
    rows.map((r) => Number(r[1])),
    [10, 90, 30, 20, 50],
  );
  assert.equal(
    rows.reduce((s, r) => s + Number(r[1]), 0),
    200,
  );
  const sc = await read(await resolve(book, "slicerCache", one(root, "slicerCache")));
  const cacheName = sc.getAttribute("name");
  const dn = all(root, "definedName").filter((n) => n.getAttribute("name") === cacheName);
  assert.equal(dn.length, 1);
  assert.equal(dn[0].textContent, "#N/A");
  assert.equal(sc.getAttribute("sourceName"), "Year");
  assert.equal(one(sc, "tabular").getAttribute("pivotCacheId"), cacheId);
  const items = all(sc, "i");
  const active = items
    .filter((n) => n.getAttribute("s") === "1")
    .map((n) => fields[3][1][Number(n.getAttribute("x"))]);
  assert.deepEqual(active, selected);
  assert.equal(all(sc, "pivotTable").length, 2);
  const seen = new Set();
  for (const ref of all(sc, "pivotTable")) {
    const tab = all(root, "sheet").find((n) => n.getAttribute("sheetId") === ref.getAttribute("tabId"));
    const path = await resolve(book, "worksheet", tab);
    const page = await read(path);
    const defPath = await resolve(path, "pivotTable");
    const def = await read(defPath);
    assert.equal(def.getAttribute("name"), ref.getAttribute("name"));
    assert.equal(def.getAttribute("cacheId"), pc.getAttribute("cacheId"));
    assert.equal(await resolve(defPath, "pivotCacheDefinition"), cachePath);
    const rowFields = all(one(def, "rowFields"), "field").map((n) => n.getAttribute("x"));
    const colFields = all(one(def, "colFields"), "field").map((n) => n.getAttribute("x"));
    assert.deepEqual(rowFields, path.endsWith("sheet2.xml") ? ["0"] : ["0", "2"]);
    assert.deepEqual(colFields, rowFields.length === 1 ? ["2", "-2"] : ["-2"]);
    assert.deepEqual(
      all(def, "dataField").map((n) => n.getAttribute("subtotal")),
      ["count", rowFields.length === 1 ? "sum" : "average"],
    );
    const hidden = all(one(def, "pivotFields").children[3], "item")
      .filter((n) => n.getAttribute("h") === "1")
      .map((n) => fields[3][1][Number(n.getAttribute("x"))]);
    assert.deepEqual(
      hidden,
      ["2024", "2025"].filter((y) => !selected.includes(y)),
    );
    const view = one(await read(await resolve(path, "slicer", one(page, "slicer"))), "slicer");
    assert.equal(view.getAttribute("cache"), cacheName);
    const drawing = await read(await resolve(path, "drawing", one(page, "drawing")));
    const control = one(drawing, "slicer");
    assert.equal(control.getAttribute("name"), view.getAttribute("name"));
    assert.ok(!seen.has(defPath));
    seen.add(defPath);
  }
  assert.equal(seen.size, 2);
  for (const [folder, count] of [
    ["pivotTables", 2],
    ["pivotCache", 2],
    ["slicers", 2],
    ["slicerCaches", 1],
    ["tables", 0],
  ]) {
    assert.equal(zip.file(new RegExp("^xl/" + folder + "/[^/]+\\.xml$")).length, count, folder);
  }
  return zip;
}
