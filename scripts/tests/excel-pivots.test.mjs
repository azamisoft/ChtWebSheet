import assert from "node:assert/strict";
import { test } from "node:test";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import { session } from "./helpers/excel-session.mjs";

const ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const msRel = "http://schemas.microsoft.com/office/2007/relationships/";
const types = "[Content_Types].xml",
  book = "xl/workbook.xml",
  sheet = "xl/worksheets/sheet2.xml";
const cache = "xl/pivotCache/pivotCacheDefinition1.xml",
  table = "xl/pivotTables/pivotTable1.xml",
  records = "xl/pivotCache/pivotCacheRecords1.xml";
const slicer = "xl/slicers/slicer1.xml",
  slicerCache = "xl/slicerCaches/slicerCache1.xml";
const rels = (p) => p.replace(/([^/]+)$/, "_rels/$1.rels");
const get = (z, p) => z.file(p).async("text");
const doc = async (z, p) => new JSDOM(await get(z, p), { contentType: "text/xml" }).window.document;
const find = (d, n) => d.getElementsByTagNameNS("*", n)[0];

async function append(z, path, end, nodes) {
  const text = await get(z, path);
  assert.ok(text.includes(end), path);
  z.file(path, text.replace(end, nodes + end));
}
async function addSlicer(zip) {
  const link = (id, target, type) =>
    '<Relationship Id="' + id + '" Target="' + target + '" Type="' + type + '"/>';
  const ext = (uri, body) =>
    '<extLst><ext xmlns:x14="' + x14 + '" uri="{' + uri + '}">' + body + "</ext></extLst>";
  await append(
    zip,
    rels(book),
    "</Relationships>",
    link("rId52", "slicerCaches/slicerCache1.xml", msRel + "slicerCache"),
  );
  await append(
    zip,
    rels(sheet),
    "</Relationships>",
    link("rId54", "../slicers/slicer1.xml", msRel + "slicer") +
      link("rId55", "../drawings/drawing5.xml", ns + "/drawing"),
  );
  await append(
    zip,
    book,
    "</workbook>",
    ext(
      "BBE1A952-AA13-448E-AADC-164F8A28A991",
      '<x14:slicerCaches><x14:slicerCache r:id="rId52"/></x14:slicerCaches>',
    ),
  );
  await append(
    zip,
    sheet,
    "</worksheet>",
    '<drawing r:id="rId55"/>' +
      ext(
        "A8765BA9-456A-4DAB-B4F3-ACF838C121DE",
        '<x14:slicerList><x14:slicer r:id="rId54"/></x14:slicerList>',
      ),
  );
  zip.file(
    slicerCache,
    '<slicerCacheDefinition xmlns="' +
      x14 +
      '" name="Slicer_Region" sourceName="Region"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables><data><tabular pivotCacheId="1"><items count="2"><i x="0" s="1"/><i x="1" s="1"/></items></tabular></data></slicerCacheDefinition>',
  );
  zip.file(
    slicer,
    '<slicers xmlns="' +
      x14 +
      '"><slicer name="Region" cache="Slicer_Region" caption="Region" rowHeight="200000"/></slicers>',
  );
  const graphic = "http://schemas.openxmlformats.org/drawingml/2006/main",
    uri = "http://schemas.microsoft.com/office/drawing/2010/slicer";
  zip.file(
    "xl/drawings/drawing5.xml",
    '<xdr:wsDr xmlns:xdr="' +
      xdr +
      '" xmlns:a="' +
      graphic +
      '"><xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>12345</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>6789</xdr:rowOff></xdr:from><xdr:ext cx="1200000" cy="1800000"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Region"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="' +
      uri +
      '"><sle:slicer xmlns:sle="' +
      uri +
      '" name="Region"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>',
  );
  await append(
    zip,
    types,
    "</Types>",
    '<Override PartName="/' +
      slicer +
      '" ContentType="application/vnd.ms-excel.slicer+xml"/><Override PartName="/' +
      slicerCache +
      '" ContentType="application/vnd.ms-excel.slicerCache+xml"/><Override PartName="/xl/drawings/drawing5.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
  );
  return zip.generateAsync({ type: "nodebuffer" });
}

async function boundPart(z, path, name) {
  const element = find(await doc(z, path), name);
  const id = element?.getAttributeNS(ns, "id");
  assert.ok(id, name + " missing relationship");
  const link = [...(await doc(z, rels(path))).documentElement.children].find(
    (el) => el.getAttribute("Id") === id,
  );
  assert.ok(link, name + " dangling relationship");
  const dest = new URL(link.getAttribute("Target"), "https://local/" + path).pathname.slice(1);
  assert.ok(z.file(dest), dest);
  return dest;
}

test("Ribbon PivotTable, shared cache, slicer and EMU anchor round-trip with a new sheet relationship id", async (t) => {
  const { p, open, edit, save, errors, prompts, downloads } = await session(t);
  const w = new ExcelJS.Workbook(),
    s = w.addWorksheet("Sales");
  s.addRows([
    ["Region", "Revenue"],
    ["Tokyo", 40],
    ["Nara", 10],
    ["Tokyo", 5],
  ]);
  await open("data.xlsx", await w.xlsx.writeBuffer());
  const name = p.locator("#selectedCellLabel");
  await name.click();
  await name.fill("A1:B4");
  await name.press("Enter");
  await p.click('[data-ribbon-tab="insert"]');
  await p.click('[data-ribbon-command="insert-pivot-table"]');
  await p.waitForFunction(() => document.querySelectorAll(".sheet-tab").length === 2);
  await p.click('.sheet-tab[data-sheet-index="0"]');
  const initial = await save();
  assert.deepEqual(prompts, []);
  const z = await JSZip.loadAsync(initial);
  assert.ok(z.file(table));
  assert.equal(await boundPart(z, book, "pivotCache"), cache);
  assert.equal(await boundPart(z, cache, "pivotCacheDefinition"), records);
  assert.equal(find(await doc(z, cache), "worksheetSource").getAttribute("ref"), "A1:B4");
  assert.equal(find(await doc(z, table), "location").getAttribute("ref"), "A1:C3");
  assert.equal((await doc(z, records)).documentElement.children.length, 3);
  assert.equal(z.file(/^xl\/tables\/table\d+.xml/).length, 0);
  await open("slicer.xlsx", await addSlicer(z));
  await edit("D1", "outside the source");
  await open("slicer.html", await save("html"));
  const output = await save();
  const round = await JSZip.loadAsync(output);
  assert.deepEqual(prompts, []);
  for (const path of [table, cache, records, slicer, slicerCache])
    assert.equal(await get(round, path), await get(z, path), path);
  assert.equal(await boundPart(round, book, "pivotCache"), cache);
  assert.equal(await boundPart(round, book, "slicerCache"), slicerCache);
  assert.equal(await boundPart(round, sheet, "slicer"), slicer);
  const drawing = await boundPart(round, sheet, "drawing");
  assert.match(await get(round, drawing), /12345[\s\S]+6789[\s\S]+Region/);
  assert.equal((await doc(round, drawing)).getElementsByTagNameNS(xdr, "oneCellAnchor").length, 1);
  await open("again.xlsx", output);
  await edit("B2", "80");
  const changed = await JSZip.loadAsync(await save());
  assert.equal(find(await doc(changed, cache), "pivotCacheDefinition").getAttribute("refreshOnLoad"), "1");
  assert.equal(prompts.length, 1);
  assert.match(prompts[0], /元データ|Source data|源数据/);
  // A dangling pivot cache must not be advertised as preserved. Declining
  // the warning must leave the existing copy untouched.
  round.remove(records);
  await open("missing-records.xlsx", await round.generateAsync({ type: "nodebuffer" }));
  const before = downloads.length;
  await save("xlsx", false);
  assert.equal(downloads.length, before);
  assert.equal(prompts.length, 2);
  assert.match(prompts[1], /ピボット|Pivot|数据透视/);
  assert.deepEqual(errors, []);
});
