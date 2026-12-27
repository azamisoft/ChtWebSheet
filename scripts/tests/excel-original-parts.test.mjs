import { test } from "node:test";
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { session } from "./helpers/excel-session.mjs";
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { JSDOM } from "jsdom";

const fixture = (name) => readFile(new URL("./fixtures/office/" + name + ".xlsx", import.meta.url));
const parse = (text) => new JSDOM(text, { contentType: "text/xml" }).window.document;
const all = (root, tag) => Array.from(root.getElementsByTagNameNS("*", tag));
const sheet = "xl/worksheets/sheet1.xml";
const part = (zip, path) => zip.file(path).async("string");
const cell = (root, ref) => all(root, "c").find((c) => c.getAttribute("r") === ref);
const value = (root, ref) => all(cell(root, ref), "v")[0]?.textContent;
const exportCase = async (name, file) => {
  if (process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/office-" + name + ".xlsx", file);
};
async function links(z) {
  for (const f of z.file(/\.rels$/)) {
    const rels = all(parse(await f.async("text")), "Relationship");
    assert.equal(new Set(rels.map((n) => n.getAttribute("Id"))).size, rels.length);
    for (const r of rels) {
      if (r.getAttribute("TargetMode") === "External") continue;
      const target = new URL(
        r.getAttribute("Target"),
        "https://local/" + f.name.replace("_rels/", ""),
      ).pathname.slice(1);
      assert.ok(z.file(target), f.name + " -> " + target);
    }
  }
}
async function inspect(z, name) {
  await links(z);
  const s = parse(await part(z, sheet));
  assert.ok(cell(s, "H2"));
  if (name === "hidden" || name === "filter") {
    assert.equal(
      all(s, "row")
        .find((n) => n.getAttribute("r") === "3")
        .getAttribute("hidden"),
      "1",
    );
    assert.deepEqual(
      [1, 2, 3, 4].map((i) => +value(s, "C" + i)),
      name === "filter" ? [10, 8, 8, 8] : [10, 10, 8, 8],
    );
    if (name === "filter") assert.equal(all(s, "customFilter")[0].getAttribute("val"), "2");
  } else if (name === "inline") {
    const orig = await JSZip.loadAsync(await fixture("inline"));
    assert.equal(cell(s, "C2").getAttribute("vm"), "1");
    assert.equal(cell(s, "C2").getAttribute("t"), "e");
    assert.equal(value(s, "C2"), "#VALUE!");
    assert.match(await part(z, "xl/metadata.xml"), /XLRICHVALUE/);
    assert.deepEqual(
      await z.file(/^xl\/media\/.*\.png$/)[0].async("nodebuffer"),
      await orig.file("xl/media/image1.png").async("nodebuffer"),
    );
    for (const f of orig.file(/^xl\/richData\/[^/]+\.xml$/))
      assert.equal(await part(z, f.name), await f.async("text"));
  } else if (name === "empty" || name === "populated") {
    const root = parse(await z.file(/^xl\/comments\d*\.xml$/)[0].async("text"));
    const list = all(root, "comment");
    assert.equal(list.length, 1);
    assert.equal(list[0].getAttribute("ref"), "B3");
    assert.equal(list[0].textContent, "KeepThis123");
    assert.equal(all(root, "author")[list[0].getAttribute("authorId")].textContent, "NoteUser123");
    assert.ok(all(s, "legacyDrawing").length);
  } else if (name === "btn") {
    assert.equal(all(s, "legacyDrawing").length, 1);
    const vml = await z.file(/\.vml$/)[0].async("text");
    assert.match(vml, /ObjectType="Button"/);
    assert.match(vml, /\[0\]!RunReport/);
    assert.match(vml, /Execute/);
  } else if (name === "check") {
    const root = parse(await part(z, "xl/styles.xml"));
    const style = all(root, "cellXfs")[0].children[+cell(s, "C3").getAttribute("s")];
    assert.equal(all(style, "xfComplement")[0].getAttribute("i"), "0");
    assert.equal(value(s, "C3"), "1");
    assert.match(await part(z, "xl/featurePropertyBag/featurePropertyBag.xml"), /Checkbox/);
  } else if (name === "spark") {
    assert.equal(all(s, "sparkline").length, 1);
    assert.equal(all(s, "sqref")[0].textContent, "C1");
    assert.equal(all(s, "f")[0].textContent, "Sales!A2:A5");
  } else if (name === "prop") {
    assert.equal(
      await part(z, "docProps/custom.xml"),
      await part(await JSZip.loadAsync(await fixture("prop")), "docProps/custom.xml"),
    );
  } else if (name === "visibility") {
    const w = parse(await part(z, "xl/workbook.xml"));
    assert.deepEqual(
      all(w, "sheet")
        .slice(1)
        .map((n) => n.getAttribute("state")),
      ["veryHidden", "hidden"],
    );
    assert.equal(all(w, "calcPr")[0].getAttribute("calcMode"), "manual");
    assert.ok(
      all(w, "definedName").some(
        (n) => n.getAttribute("name") === "LocalName" && n.getAttribute("localSheetId") === "0",
      ),
    );
  } else if (name === "table") {
    assert.deepEqual(
      ["C2", "C3", "C4", "E1"].map((ref) => +value(s, ref)),
      [3, 10, 21, 6],
    );
    assert.match(await part(z, "xl/tables/table1.xml"), /calculatedColumnFormula/);
  } else {
    const ref = name === "threed" ? "C1" : "E1";
    assert.match(
      all(cell(s, ref), "f")[0].textContent,
      name === "threed" ? /Sales:Other!A2/ : /GETPIVOTDATA/,
    );
    assert.equal(value(s, ref), name === "getpivot" ? "30" : "11");
    if (name === "getpivot") assert.equal(z.file(/^xl\/pivotTables\/pivotTable\d+\.xml$/).length, 1);
  }
}

test("Independent audit workbooks retain objects, row-aware caches and formula warnings after unrelated edits", async (t) => {
  const { open, save, edit, p, grid, prompts, errors } = await session(t);
  const visible = async (name) => {
    if (name === "getpivot") assert.equal(await grid("E1"), "30");
    if (name === "threed") assert.equal(await grid("C1"), "11");
    if (name === "inline")
      await p.waitForFunction(
        () => document.querySelector('.sheet-cell[data-address="C2"] img')?.naturalWidth === 2,
      );
    if (["empty", "populated"].includes(name)) await p.locator('.has-note[data-address="B3"]').waitFor();
    if (name === "check") {
      const node = p.locator('.sheet-cell[data-address="C3"] [role=checkbox][aria-checked=true]');
      await node.waitFor();
      assert.equal(await node.evaluate((n) => getComputedStyle(n).opacity), "1");
    }
    if (name === "spark") await p.locator('.has-sparkline[data-address="C1"]').waitFor();
    if (["hidden", "filter"].includes(name)) {
      assert.equal(await grid("C4"), "8");
      assert.equal(await grid("C2"), name === "hidden" ? "10" : "8");
    }
  };
  for (const name of [
    "hidden",
    "filter",
    "inline",
    "empty",
    "populated",
    "btn",
    "check",
    "spark",
    "prop",
    "table",
    "visibility",
    "getpivot",
    "threed",
  ]) {
    await t.test(name, async () => {
      prompts.length = 0;
      await open(name + ".xlsx", await fixture(name));
      await visible(name);
      await edit("H2", "ok");
      const file = await save();
      await exportCase(name, file);
      await inspect(await JSZip.loadAsync(file), name);
      assert.deepEqual(prompts, []);
      await open(name + "-again.xlsx", file);
      await visible(name);
      assert.equal(await grid("H2"), "ok");
      await inspect(await JSZip.loadAsync(await save()), name);
      assert.deepEqual(prompts, []);
      assert.deepEqual(errors, []);
    });
  }
});

test("Changing visibility updates aggregate references, nested totals and dependent formula caches", async (t) => {
  const { open, edit, save, p, grid, errors } = await session(t);
  await open("filter.xlsx", await fixture("filter"));
  await edit("D1", "=C2*2");
  assert.equal(await grid("D1"), "16");
  await p.click('.sheet-cell[data-address="A1"]');
  await p.click('[data-ribbon-tab="data"]');
  await p.click('[data-ribbon-command="data-clear-filter"]');
  await p.waitForFunction(
    () => document.querySelector('.sheet-cell[data-address="D1"] .cell-content')?.textContent === "20",
  );
  await p.keyboard.press("Control+z");
  await p.waitForFunction(
    () => document.querySelector('.sheet-cell[data-address="D1"] .cell-content')?.textContent === "16",
  );
  assert.equal(value(parse(await part(await JSZip.loadAsync(await save()), sheet)), "D1"), "16");
  const w = new ExcelJS.Workbook(),
    a = w.addWorksheet("Sales"),
    b = w.addWorksheet("Other");
  b.addRows([[1], [2], [3]]);
  b.getRow(2).hidden = true;
  b.getCell("A4").value = { formula: "SUBTOTAL(9,A1:A3)", result: 6 };
  for (const [i, formula] of [
    "SUBTOTAL(109,Other!A1:A4)",
    "SUBTOTAL(9,Other!A1:A4)",
    "AGGREGATE(9,1,Other!A1:A4)",
    "AGGREGATE(9,5,Other!A1:A4)",
    "AGGREGATE(14,5,Other!A1:A3,2)",
    "SUBTOTAL(109,Other!A2,Other!A3)",
  ].entries())
    a.getCell(i + 1, 1).value = { formula };
  await open("references.xlsx", await w.xlsx.writeBuffer());
  assert.deepEqual(await Promise.all([1, 2, 3, 4, 5, 6].map((i) => grid("A" + i))), [
    "4",
    "6",
    "4",
    "10",
    "1",
    "3",
  ]);
  assert.deepEqual(errors, []);
});

const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const bytes = (z) => z.generateAsync({ type: "nodebuffer" });
async function append(z, path, closing, xml) {
  z.file(path, (await part(z, path)).replace("</" + closing + ">", xml + "</" + closing + ">"));
}

test("Opaque external pivot cache and local report remain independent across two saves", async (t) => {
  const z = await JSZip.loadAsync(await fixture("getpivot"));
  z.file(sheet, (await part(z, sheet)).replace(/<c r="E1">.*?<\/c>/, ""));
  const tab = "xl/pivotTables/pivotTable",
    cache = "xl/pivotCache/pivotCacheDefinition";
  const external = (await part(z, cache + "1.xml"))
    .replace(' r:id="rId1"', "")
    .replace(/<cacheSource.*?<\/cacheSource>/, '<cacheSource type="external" connectionId="1"/>')
    .replace('recordCount="5"', 'saveData="0" recordCount="0"');
  z.file(cache + "2.xml", external);
  z.file(
    tab + "2.xml",
    (await part(z, tab + "1.xml"))
      .replace('name="PivotTable1"', 'name="External"')
      .replace('cacheId="1"', 'cacheId="2"')
      .replace('ref="A1:D5"', 'ref="G1:J5"'),
  );
  const p = "xl/pivotTables/_rels/pivotTable";
  z.file(p + "2.xml.rels", (await part(z, p + "1.xml.rels")).replace("Definition1.xml", "Definition2.xml"));
  await append(
    z,
    "xl/worksheets/_rels/sheet2.xml.rels",
    "Relationships",
    '<Relationship Id="externalReport" Type="' +
      office +
      'pivotTable" Target="../pivotTables/pivotTable2.xml"/>',
  );
  await append(
    z,
    "xl/_rels/workbook.xml.rels",
    "Relationships",
    '<Relationship Id="otherCache" Type="' +
      office +
      'pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition2.xml"/><Relationship Id="otherConn" Type="' +
      office +
      'connections" Target="connections.xml"/>',
  );
  await append(z, "xl/workbook.xml", "pivotCaches", '<pivotCache cacheId="2" r:id="otherCache"/>');
  const conn =
    '<connections xmlns="' +
    main +
    '"><connection id="1" name="Offline" type="1" refreshedVersion="6"><dbPr connection="DSN=Offline" command="Sales"/></connection></connections>';
  z.file("xl/connections.xml", conn);
  for (const [file, type] of [
    [tab + "2.xml", "pivotTable"],
    [cache + "2.xml", "pivotCacheDefinition"],
    ["xl/connections.xml", "connections"],
  ])
    await append(
      z,
      "[Content_Types].xml",
      "Types",
      '<Override PartName="/' +
        file +
        '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.' +
        type +
        '+xml"/>',
    );
  const { open, edit, save, prompts, errors } = await session(t);
  let file = await bytes(z);
  for (let i = 0; i < 2; i++) {
    await open("mixed" + i + ".xlsx", file);
    await edit(i ? "B2" : "H2", i ? "12" : "ok");
    file = await save();
    const saved = await JSZip.loadAsync(file);
    await links(saved);
    assert.equal(await part(saved, cache + "2.xml"), external);
    assert.equal(await part(saved, "xl/connections.xml"), conn);
    assert.equal(saved.file(/^xl\/pivotTables\/pivotTable\d+\.xml$/).length, 2);
    assert.equal(all(parse(await part(saved, "xl/workbook.xml")), "pivotCache").length, 2);
    if (i) assert.match(await part(saved, cache + "1.xml"), /refreshOnLoad="1"/);
    else assert.equal(await part(saved, cache + "1.xml"), await part(z, cache + "1.xml"));
    assert.ok(prompts.splice(0).length);
  }
  await exportCase("mixed", file);
  assert.deepEqual(errors, []);
});

test("Notes and buttons share one VML layer, image indexes survive adding an array and deliberate replacement", async (t) => {
  const { open, edit, save, prompts, p, errors } = await session(t);
  const notes = await JSZip.loadAsync(await fixture("empty")),
    btn = await JSZip.loadAsync(await fixture("btn"));
  const path = "xl/drawings/vmlDrawing1.vml";
  const button = (await part(btn, path))
    .match(/<v:shapetype[\s\S]+?<\/v:shape>/)[0]
    .replace(/_x0000_s1025/g, "_x0000_s1030");
  await append(notes, path, "xml", button);
  await open("both.xlsx", await bytes(notes));
  await edit("A5", "15");
  const file = await save();
  const z = await JSZip.loadAsync(file);
  assert.equal(z.file(/\.vml$/).length, 1);
  const vml = await z.file(/\.vml$/)[0].async("text");
  assert.equal((vml.match(/RunReport/g) || []).length, 1);
  assert.equal((vml.match(/ObjectType="Note"/g) || []).length, 1);
  await exportCase("combined", file);
  await open("picture.xlsx", await fixture("inline"));
  await edit("E1", "=RANDARRAY(2,2)");
  const array = await save();
  const withArray = await JSZip.loadAsync(array);
  const metadata = await part(withArray, "xl/metadata.xml");
  assert.match(metadata, /XLRICHVALUE/);
  assert.match(metadata, /XLDAPR/);
  assert.equal(cell(parse(await part(withArray, sheet)), "C2").getAttribute("vm"), "1");
  await exportCase("array-picture", array);
  await open("again.xlsx", array);
  await p.waitForFunction(() => document.querySelector(".excel-cell-picture")?.naturalWidth === 2);
  await edit("C2", "replaced");
  assert.equal(await p.locator(".excel-cell-picture").count(), 0);
  const after = await JSZip.loadAsync(await save());
  assert.equal(cell(parse(await part(after, sheet)), "C2").hasAttribute("vm"), false);
  assert.equal(after.file(/^xl\/richData\/.*\.xml$/).length, 0);
  assert.equal(after.file(/^xl\/media\/.*\.png$/).length, 0);
  await p.keyboard.press("Control+z");
  await p.waitForFunction(() => document.querySelector(".excel-cell-picture")?.naturalWidth === 2);
  assert.deepEqual(prompts, []);
  assert.deepEqual(errors, []);
});

test("An unbound part still prompts for loss and allows cancellation next to valid custom XML", async (t) => {
  const z = await JSZip.loadAsync(await fixture("prop"));
  z.file("customXml/item1.xml", '<audit xmlns="urn:cws">preserve</audit>');
  z.file("customXml/unbound.xml", '<detached xmlns="urn:cws"/>');
  await append(
    z,
    "xl/_rels/workbook.xml.rels",
    "Relationships",
    '<Relationship Id="extra" Type="' + office + 'customXml" Target="../customXml/item1.xml"/>',
  );
  const { open, edit, save, downloads, prompts } = await session(t);
  await append(
    z,
    sheet,
    "worksheet",
    '<extLst><ext uri="{7C152931-BE51-4B34-81AF-31FA17C264C9}"><sampleFeature xmlns="urn:cws"/></ext></extLst>',
  );
  await open("unknown.xlsx", await bytes(z));
  await edit("H2", "ok");
  await save("xlsx", false);
  assert.equal(downloads.length, 0);
  assert.match(prompts[0], /customXml\/unbound\.xml/);
  assert.doesNotMatch(prompts[0], /customXml\/item1\.xml/);
  assert.match(prompts[0], /Sales \/ sampleFeature/);
  const out = await JSZip.loadAsync(await save());
  assert.match(prompts[1], /customXml\/unbound\.xml/);
  assert.equal(await part(out, "customXml/item1.xml"), await part(z, "customXml/item1.xml"));
  await links(out);
  assert.equal(await part(out, "docProps/custom.xml"), await part(z, "docProps/custom.xml"));
});

test("Office cell objects survive CWS HTML storage before Excel export", async (t) => {
  const { open, save, edit, prompts } = await session(t);
  for (const kind of ["empty", "inline", "check", "spark", "btn", "prop"]) {
    await open(kind + ".xlsx", await fixture(kind));
    await edit("H2", "ok");
    await open(kind + ".html", await save("html"));
    await inspect(await JSZip.loadAsync(await save()), kind);
  }
  assert.deepEqual(prompts, []);
});

test("Opaque workbook metadata and per-sheet printer settings retain their bytes and links", async (t) => {
  const z = await JSZip.loadAsync(await fixture("visibility"));
  const payload = Buffer.from([0, 255, 14, 2, 3, 0, 44, 201]);
  const meta = "xl/vendorInfo";
  z.file(meta, payload);
  await append(
    z,
    "xl/_rels/workbook.xml.rels",
    "Relationships",
    '<Relationship Id="vendor" Type="https://vendor.example/relationships/workbookmetadata" Target="vendorInfo"/>',
  );
  await append(
    z,
    "[Content_Types].xml",
    "Types",
    '<Override PartName="/xl/vendorInfo" ContentType="application/binary"/>',
  );
  for (const index of [1, 2]) {
    const file = "xl/worksheets/sheet" + index + ".xml";
    const key = "xl/printerSettings/device" + index + ".bin";
    z.file(key, Buffer.from([index, ...payload]));
    z.file(
      file,
      (await part(z, file)).replace(
        "</worksheet>",
        '<pageSetup orientation="portrait" r:id="printer"/></worksheet>',
      ),
    );
    z.file(
      "xl/worksheets/_rels/sheet" + index + ".xml.rels",
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="printer" Type="' +
        office +
        'printerSettings" Target="../' +
        key.slice(3) +
        '"/></Relationships>',
    );
    await append(
      z,
      "[Content_Types].xml",
      "Types",
      '<Override PartName="/' +
        key +
        '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>',
    );
  }
  const { open, save, edit, prompts } = await session(t);
  await open("device.xlsx", await bytes(z));
  await edit("H2", "ok");
  const exported = await JSZip.loadAsync(await save());
  assert.deepEqual(prompts, []);
  await links(exported);
  assert.deepEqual(await exported.file(meta).async("nodebuffer"), payload);
  for (const i of [1, 2]) {
    const page = parse(await part(exported, "xl/worksheets/sheet" + i + ".xml"));
    const id = all(page, "pageSetup")[0].getAttributeNS(office.slice(0, -1), "id");
    const rels = parse(await part(exported, "xl/worksheets/_rels/sheet" + i + ".xml.rels"));
    const rel = all(rels, "Relationship").find((n) => n.getAttribute("Id") === id);
    assert.equal(rel.getAttribute("Type"), office + "printerSettings");
    const file = rel.getAttribute("Target").replace("../", "xl/");
    assert.deepEqual(await exported.file(file).async("nodebuffer"), Buffer.from([i, ...payload]));
  }
});

test("P1B external cache can be analyzed offline without rewriting the binary model", async (t) => {
  const z = await JSZip.loadAsync(await fixture("getpivot"));
  const cache = "xl/pivotCache/pivotCacheDefinition1.xml";
  const def = (await part(z, cache)).replace(/ refreshedDate="[^"]+"/g,"").replace("<pivotCacheDefinition ", '<pivotCacheDefinition refreshedDate="45292.5" ').replace(
    /<cacheSource.*?<\/cacheSource>/,
    '<cacheSource type="external" connectionId="1"/>',
  );
  z.file(cache, def);
  const data = Buffer.from([0, 128, 255, 34, 0, 32, 19]);
  z.file("xl/model/item.data", data);
  await append(
    z,
    "xl/workbook.xml",
    "workbook",
    '<extLst><ext uri="{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}"><x15:dataModel xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:modelRelationships><x15:modelRelationship fromTable="Facts" fromColumn="Region" toTable="Areas" toColumn="Region"/></x15:modelRelationships></x15:dataModel></ext></extLst>',
  );
  z.file(
    "xl/connections.xml",
    '<connections xmlns="' +
      main +
      '"><connection id="1" name="Offline" type="1" refreshedVersion="6"><dbPr connection="DSN=Offline" command="Sales"/></connection></connections>',
  );
  await append(
    z,
    "xl/_rels/workbook.xml.rels",
    "Relationships",
    '<Relationship Id="offlineDS" Type="' +
      office +
      'connections" Target="connections.xml"/><Relationship Id="modelBin" Type="http://schemas.microsoft.com/office/2007/relationships/model" Target="model/item.data"/>',
  );
  await append(
    z,
    "[Content_Types].xml",
    "Types",
    '<Override PartName="/xl/model/item.data" ContentType="application/vnd.openxmlformats-officedocument.model+data"/><Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>',
  );
  const { open, p, save, errors } = await session(t);
  let file = await bytes(z);
  for (let i = 0; i < 2; i++) {
    await open("external.xlsx", file);
    await p.click("#workbookCompatibility");
    const host = await p.locator("#workbookCapabilities tbody").textContent();
    assert.match(host, /2024-01-01T12:00:00/);
    assert.match(host, /Power Pivot/);
    assert.doesNotMatch(host, /DSN=/);
    await p.click("#workbookCapabilities header button");
    await p.click('.sheet-tab[data-sheet-index="1"]');
    const grid = p.locator(".pivot-cache-body table");
    await grid.waitFor();
    assert.match(await grid.innerText(), /North\s+30/);
    await p.locator("[data-cache-field=values]").first().selectOption("3");
    assert.match(await grid.innerText(), /North\s+17/);
    await p.selectOption("[data-cache-field=filters]", "1");
    await p.selectOption("[data-cache-field=slicers]", [{ label: "North" }, { label: "South" }]);
    assert.match(await grid.innerText(), /North\s+17/);
    assert.doesNotMatch(await grid.innerText(), /West/);
    await p.selectOption("[data-cache-field=filters]", "0");
    assert.match(await grid.innerText(), /West/);
    await p.click('.sheet-tab[data-sheet-index="0"]');
    file = await save();
    const result = await JSZip.loadAsync(file);
    assert.equal(await part(result, cache), def);
    assert.equal(
      all(parse(await part(result, "xl/workbook.xml")), "modelRelationship")[0].getAttribute("toTable"),
      "Areas",
    );
    assert.deepEqual(await result.file("xl/model/item.data").async("nodebuffer"), data);
    await links(result);
  }
  await exportCase("model", file);
  assert.deepEqual(errors, []);
});
