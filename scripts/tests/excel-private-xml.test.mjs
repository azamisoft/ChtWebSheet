import { test } from "node:test";
import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { posix } from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import { session } from "./helpers/excel-session.mjs";

const book = "xl/workbook.xml";
const workbookLinks = "xl/_rels/workbook.xml.rels";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const wps = "http://www.wps.cn/officeDocument/2023/relationships/woinfos";
const wpsMime = "application/vnd.wps-officedocument.woinfos+xml";
const propsMime = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml";
const types = "[Content_Types].xml";
const bytes = (z) => z.generateAsync({ type: "nodebuffer" });
const read = (z, name) => z.file(name).async("text");
const parse = (text) => new JSDOM(text, { contentType: "text/xml" }).window.document.documentElement;
const rel = (id, type, target) =>
  '<Relationship Id="' + id + '" Type="' + type + '" Target="' + target + '"/>';
async function append(z, name, element, xml) {
  const marker = "</" + element + ">";
  const text = await read(z, name);
  assert.ok(text.includes(marker));
  z.file(name, text.replace(marker, xml + marker));
}
async function override(z, name, mime) {
  await append(z, types, "Types", '<Override PartName="/' + name + '" ContentType="' + mime + '"/>');
}

// Synthetic XML only. Use independent relationship and part numbers and a
// workbook rId that the generator will need for a different native part.
async function sample() {
  const b = new ExcelJS.Workbook();
  b.addWorksheet("Sales").addRows([
    ["Code", "Qty"],
    ["a", 3],
  ]);
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  for (const name of [book, workbookLinks])
    z.file(name, (await read(z, name)).replaceAll('"rId1"', '"rId81"'));
  for (const [index, prop] of [
    [1, 6],
    [3, 2],
  ]) {
    const path = "customXml/item" + index + ".xml";
    const props = "itemProps" + prop + ".xml";
    z.file(
      path,
      index === 1
        ? Buffer.from(
            '\uFEFF<woProps xmlns="https://web.wps.cn/et/2018/main"><woBookProps/></woProps>',
            "utf16le",
          )
        : '<audit xmlns="urn:example:metadata">A &amp; B</audit>',
    );
    z.file(
      "customXml/" + props,
      '<ds:datastoreItem ds:itemID="{714D9EB3-1FF2-4905-B885-113467A449C' +
        index +
        '}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>',
    );
    z.file(
      "customXml/_rels/item" + index + ".xml.rels",
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        rel("prop" + index, office + "customXmlProps", props) +
        "</Relationships>",
    );
    await override(z, "customXml/" + props, propsMime);
    await append(
      z,
      workbookLinks,
      "Relationships",
      rel(index === 1 ? "rId1" : "itemThree", office + "customXml", (index === 1 ? "../" : "/") + path),
    );
  }
  z.file("xl/woinfos.xml", '<woInfos xmlns="https://web.wps.cn/et/2018/main"><bookInfo/></woInfos>');
  await override(z, "xl/woinfos.xml", wpsMime);
  await append(z, workbookLinks, "Relationships", rel("wpsInfo", wps, "woinfos.xml"));
  return z;
}

async function inspect(input, bytes, extra = 0) {
  const z = await JSZip.loadAsync(bytes);
  const ct = Array.from(parse(await read(z, types)).children);
  function mime(path) {
    const overrides = ct.filter((n) => n.getAttribute("PartName") === "/" + path);
    assert.ok(overrides.length <= 1);
    return (overrides[0] || ct.find((n) => n.getAttribute("Extension") === "xml")).getAttribute(
      "ContentType",
    );
  }
  for (const { name } of input.file(/^(customXml\/.*\.(xml|rels)|xl\/woinfos\.xml)$/)) {
    assert.ok(z.file(name), name);
    assert.deepEqual(
      await z.file(name).async("nodebuffer"),
      await input.file(name).async("nodebuffer"),
      name,
    );
  }
  const links = Array.from(parse(await read(z, workbookLinks)).children);
  assert.equal(new Set(links.map((n) => n.getAttribute("Id"))).size, links.length);
  const targets = (type) =>
    links
      .filter((n) => n.getAttribute("Type") === type)
      .map((n) => {
        assert.notEqual(n.getAttribute("TargetMode"), "External");
        return posix.resolve("/xl", n.getAttribute("Target")).slice(1);
      })
      .sort();
  assert.deepEqual(targets(wps), ["xl/woinfos.xml"]);
  assert.equal(mime("xl/woinfos.xml"), wpsMime);
  const items = targets(office + "customXml");
  assert.equal(items.length, 2 + extra);
  for (const name of ["customXml/item1.xml", "customXml/item3.xml"]) {
    assert.ok(items.includes(name));
    assert.equal(mime(name), "application/xml");
  }
  for (const name of ["customXml/itemProps6.xml", "customXml/itemProps2.xml"])
    assert.equal(mime(name), propsMime);
  return z;
}
test("workbook XML and property links survive edits, ID conflicts and a second round trip", async (t) => {
  const source = await sample();
  const { open, edit, grid, save, errors, prompts } = await session(t);
  await open("extensions.xlsx", await bytes(source));
  await edit("B2", "42");
  for (const name of ["xml-extensions", "xml-reopened"]) {
    const file = await save();
    await inspect(source, file);
    if (process.env.CWS_NATIVE_FIXTURE_DIR)
      await writeFile(posix.join(process.env.CWS_NATIVE_FIXTURE_DIR, name + ".xlsx"), file);
    await open(name + ".xlsx", file);
    assert.equal(await grid("B2"), "42");
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("HTML storage and CWS expression recipes coexist with private XML without multiplying query parts", async (t) => {
  const source = await sample();
  const z = await JSZip.loadAsync(await bytes(source));
  const recipe = {
    sheet: "Sales",
    name: "Keep",
    range: { top: 1, left: 1, right: 2, bottom: 2 },
    steps: [{ type: "expression", language: "M", expression: "Layout" }],
  };
  z.file(
    "customXml/item7.xml",
    '<queries xmlns="urn:cht-websheet:queries:v1">' +
      JSON.stringify({ queries: [recipe], edges: [] }) +
      "</queries>",
  );
  await append(
    z,
    workbookLinks,
    "Relationships",
    rel("recipe", office + "customXml", "../customXml/item7.xml"),
  );
  const { open, save, prompts, errors } = await session(t);
  await open("queries.xlsx", await bytes(z));
  await open("stored.html", await save("html"));
  for (let step = 0; step < 2; step++) {
    const file = await save();
    const output = await inspect(source, file, 1);
    assert.equal(output.file("customXml/item7.xml"), null);
    const root = parse(await read(output, "customXml/item2.xml"));
    assert.equal(root.namespaceURI, "urn:cht-websheet:queries:v1");
    assert.equal(JSON.parse(root.textContent).queries[0].name, "Keep");
    await open("query-" + step + ".xlsx", file);
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(prompts, []);
});

test("missing, external and out-of-package property links cannot silently save a partial item", async (t) => {
  const { open, save, prompts, downloads, errors } = await session(t);
  for (const [i, target] of [
    "missing.xml",
    "../../customXml/itemProps6.xml",
    "https://example.invalid/props.xml",
  ].entries()) {
    const z = await sample();
    const path = "customXml/_rels/item1.xml.rels";
    z.file(
      path,
      (await read(z, path))
        .replace("itemProps6.xml", target)
        .replace('Id="prop1"', i === 2 ? 'Id="prop1" TargetMode="External"' : 'Id="prop1"'),
    );
    await open("broken-" + i + ".xlsx", await bytes(z));
    const count = downloads.length;
    await save("xlsx", false);
    assert.equal(downloads.length, count);
    assert.match(prompts.at(-1), /customXml\/item1\.xml/);
    const partial = await JSZip.loadAsync(await save());
    assert.equal(partial.file("customXml/item1.xml"), null);
    assert.ok(partial.file("customXml/item3.xml"));
    assert.ok(partial.file("xl/woinfos.xml"));
    assert.doesNotMatch(await read(partial, workbookLinks), /item1\.xml/);
  }
  assert.deepEqual(errors, []);
});
