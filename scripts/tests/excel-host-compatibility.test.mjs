import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import * as XLSX from "@e965/xlsx";
import { session } from "./helpers/excel-session.mjs";
import { action, fixture, nodes, parse, tick, cell } from "./helpers/excel-object-scenarios.mjs";
import { hostCalls } from "../../src/modules/formula/function-spelling.js";
import { protectedContainer } from "../../src/modules/workbook/excel-file-access.js";
const bytefile = (z) => z.generateAsync({ type: "nodebuffer" });
const contents = (z, path) => z.file(path).async("text");
const change = async (z, k, a, b) => {
  const source = await contents(z, k);
  const result = source.replace(a, b);
  assert.notEqual(result, source, k);
  z.file(k, result);
};
const capabilities = async (p) => {
  await p.click("#workbookCompatibility");
  const info = await p.locator("#workbookCapabilities tbody").textContent();
  await p.click("#workbookCapabilities header button");
  return info;
};
const file = "xl/worksheets/sheet1.xml";
const types = "[Content_Types].xml";
const rels = "xl/_rels/workbook.xml.rels";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const ms = "http://schemas.microsoft.com/office/2011/relationships/";
const links = (body) =>
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  body +
  "</Relationships>";
const link = (id, type, target) =>
  '<Relationship Id="' + id + '" Type="' + type + '" Target="' + target + '"/>';
async function add(z, owner, id, type, target, path, data, mime) {
  await change(z, owner, "</Relationships>", link(id, type, target) + "</Relationships>");
  await change(
    z,
    types,
    "</Types>",
    '<Override PartName="/' + path + '" ContentType="' + mime + '"/></Types>',
  );
  z.file(path, data);
}
test("Chart sheet in the middle of the book follows source edits and renames through HTML and XLSX", async (t) => {
  const x = await session(t),
    p = x.p,
    z = await JSZip.loadAsync(await fixture("chartonly"));
  await change(
    z,
    "xl/workbook.xml",
    /(<sheet name="Rates"[^>]*\/><sheet name="Review"[^>]*\/>)(<sheet name="Report"[^>]*\/>)/,
    "$2$1",
  );
  await x.open("source.xlsx", await bytefile(z));
  const names = ["Sales", "Report", "Rates", "Review"];
  assert.deepEqual(await p.locator(".sheet-tab").allTextContents(), names);
  await action(x, "chartonly", "price");
  await action(x, "chartonly", "name");
  names[0] = "Q4 Sales";
  const show = async () => {
    assert.deepEqual(await p.locator(".sheet-tab").allTextContents(), names);
    await p.click('.sheet-tab[data-sheet-index="1"]');
    await tick(p);
    const img = p.locator(".sheet-image img").first();
    await img.waitFor({ state: "visible", timeout: 3000 });
    assert.ok(
      await img.evaluate(async (n) => {
        await n.decode();
        return n.naturalWidth > 100 && n.naturalHeight > 100;
      }),
    );
    await p.click('.sheet-tab[data-sheet-index="0"]');
    await tick(p);
  };
  await show();
  await x.open("edit.html", await x.save("html"), names[0]);
  await show();
  const bytes = await x.save(),
    out = await JSZip.loadAsync(bytes);
  const doc = parse(await contents(out, out.file(/^xl\/charts\/chart.*xml$/)[0].name));
  assert.ok(
    nodes(doc, "f").some((n) => n.textContent.includes("Q4 Sales") && n.textContent.includes("$B$2:$B$7")),
  );
  assert.ok(nodes(doc, "v").some((n) => n.textContent === "123"));
  assert.equal(out.file(/^xl\/chartsheets\/sheet\d+\.xml$/).length, 1);
  await x.open("second.xlsx", bytes, names[0]);
  await show();
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
test("Legacy form button overlays F8, describes the binding and stays inert", async (t) => {
  const x = await session(t),
    p = x.p;
  await x.open("controls.xlsx", await fixture("widget"));
  for (const n of [0, 1]) {
    const el = p.locator(".excel-form-control");
    assert.equal(await el.textContent(), "Submit");
    assert.match(await el.getAttribute("title"), /\[0\]!Submit/);
    assert.equal(await el.getAttribute("aria-disabled"), "true");
    const a = await el.boundingBox(),
      b = await p.locator(cell("E9")).first().boundingBox();
    assert.ok(Math.abs(a.x - b.x - b.width) < 2 && Math.abs(a.y + a.height - b.y) < 2 && a.width >= 80);
    await el.dispatchEvent("click");
    assert.match(await capabilities(p), /\[0\]!Submit/);
    if (!n) await x.open("second.xlsx", await x.save());
  }
  assert.deepEqual(x.prompts, []);
  assert.deepEqual(x.errors, []);
});
test("ActiveX, task panes, web add-ins and Data Model remain opaque with working relationships", async (t) => {
  const x = await session(t),
    p = x.p,
    z = await JSZip.loadAsync(await fixture("widget"));
  const data = Buffer.from([0, 3, 5, 177, 64]),
    srels = "xl/worksheets/_rels/sheet1.xml.rels";
  const active = "xl/activeX/activeX1.xml",
    bin = "xl/activeX/activeX1.bin",
    pane = "xl/webextensions/taskpanes.xml",
    addIn = "xl/webextensions/webextension1.xml",
    model = "xl/model/item.data";
  await change(
    z,
    file,
    "</worksheet>",
    '<controls><control shapeId="1025" name="Disabled" r:id="rCtrl"/></controls></worksheet>',
  );
  await add(
    z,
    srels,
    "rCtrl",
    R + "control",
    "../activeX/activeX1.xml",
    active,
    '<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" xmlns:r="' +
      R.slice(0, -1) +
      '" r:id="rBin"/>',
    "application/vnd.ms-office.activeX+xml",
  );
  const ar = "xl/activeX/_rels/activeX1.xml.rels";
  z.file(ar, links(""));
  await add(
    z,
    ar,
    "rBin",
    "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary",
    "activeX1.bin",
    bin,
    data,
    "application/vnd.ms-office.activeX",
  );
  await add(
    z,
    "_rels/.rels",
    "rPane",
    ms + "webextensiontaskpanes",
    "xl/webextensions/taskpanes.xml",
    pane,
    '<taskpanes xmlns:r="' + R.slice(0, -1) + '"><webextensionref r:id="rWeb"/></taskpanes>',
    "application/vnd.ms-office.webextensiontaskpanes+xml",
  );
  const pr = "xl/webextensions/_rels/taskpanes.xml.rels";
  z.file(pr, links(""));
  await add(
    z,
    pr,
    "rWeb",
    ms + "webextension",
    "webextension1.xml",
    addIn,
    '<webextension id="inert"/>',
    "application/vnd.ms-office.webextension+xml",
  );
  await add(
    z,
    rels,
    "rModel",
    "http://schemas.microsoft.com/office/2007/relationships/model",
    "model/item.data",
    model,
    data,
    "application/vnd.openxmlformats-officedocument.model+data",
  );
  await x.open("host.xlsx", await bytefile(z));
  await x.edit("B5", "123");
  for (const n of [0, 1]) {
    const info = await capabilities(p);
    for (const name of ["Office.js", "Disabled", "Power Pivot", "DAX"]) assert.ok(info.includes(name), info);
    const bytes = await x.save(),
      out = await JSZip.loadAsync(bytes);
    for (const path of [pane, addIn, active, bin, model])
      assert.deepEqual(
        await out.file(path)?.async("nodebuffer"),
        await z.file(path).async("nodebuffer"),
        path,
      );
    const control = nodes(parse(await contents(out, file)), "control");
    assert.equal(control.length, 1);
    const binding = nodes(parse(await contents(out, srels)), "Relationship").find(
      (l) => l.getAttribute("Id") === control[0].getAttribute("r:id"),
    );
    assert.equal(binding.getAttribute("Target"), "/" + active);
    for (const [owner, key] of [
      ["_rels/.rels", pane],
      [ar, "activeX1.bin"],
      [pr, "webextension1.xml"],
    ])
      assert.ok((await contents(out, owner)).includes(key));
    assert.equal(await x.grid("B5"), "123");
    if (!n) await x.open("second.xlsx", bytes);
  }
  assert.ok(x.prompts.every((s) => !s.includes("埋め込み") && !s.includes("item.data")));
  await p.evaluate(() => {
    const write = XMLSerializer.prototype.serializeToString;
    XMLSerializer.prototype.serializeToString = function (node) {
      const result = write.call(this, node);
      if (node.localName !== "worksheet" || !result.includes('shapeId="1025"')) return result;
      XMLSerializer.prototype.serializeToString = write;
      return result.replace('shapeId="1025"', 'shapeId="9999"');
    };
  });
  const count = x.downloads.length;
  await x.save("xlsx", false);
  assert.equal(x.downloads.length, count);
  assert.match(x.prompts.at(-1), /activeX1.xml/);
  assert.deepEqual(x.errors, []);
});
function ole(name, buffer = Buffer.alloc(8)) {
  const c = XLSX.CFB.utils.cfb_new();
  XLSX.CFB.utils.cfb_add(c, name, buffer);
  return Buffer.from(XLSX.CFB.write(c, { type: "buffer" }));
}
test("Restricted containers stop before import and recover the previous workbook", async (t) => {
  const x = await session(t),
    p = x.p;
  assert.equal(protectedContainer(XLSX, ole("Workbook", Buffer.from([47, 0, 2, 0, 0, 0]))), "encrypted");
  await x.open("old.xlsx", await fixture("widget"));
  await x.edit("B5", "123");
  for (const [stream, match] of [
    ["EncryptedPackage", /暗号化/],
    ["DRMEncryptedDataSpace", /組織/],
  ]) {
    const buffer = ole(stream);
    await p.setInputFiles("#fileInput", {
      name: "restricted.xlsx",
      mimeType: "application/octet-stream",
      buffer,
    });
    const discard = p.locator('[data-message-box-result="discard"]');
    if (await discard.isVisible()) await discard.click();
    await p.locator("#appAlert.is-error").filter({ hasText: match }).waitFor({ timeout: 3500 });
    assert.match(await p.locator("#statusText").textContent(), /失敗/);
    assert.match(await p.locator("#appAlert").textContent(), match);
    assert.equal(await x.grid("B5"), "123");
    assert.equal(await p.title(), "old.xlsx");
  }
  assert.deepEqual(x.errors, []);
});
test("Offline host-only functions retain original caches and never reuse them after replacement", async (t) => {
  assert.deepEqual(hostCalls('="PY(5)" & A1'), []);
  const x = await session(t),
    p = x.p,
    z = await JSZip.loadAsync(await fixture("widget"));
  await change(z, file, '<c r="B2"><v>25</v></c>', '<c r="B2"><f>_xlfn._xlws.PY("2+3",0)</f><v>5</v></c>');
  await change(
    z,
    file,
    '<c r="B3"><v>50</v></c>',
    '<c r="B3"><f>_xlfn.CUBEVALUE("Cube","Fee")</f><v>70</v></c>',
  );
  await x.open("offline.xlsx", await bytefile(z));
  await x.edit("B5", "123");
  for (const n of [0, 1]) {
    assert.equal(await x.grid("B2"), "5");
    assert.equal(await x.grid("B3"), "70");
    const info = await capabilities(p);
    assert.match(info, /Sales!B2.*PY/);
    assert.match(info, /Sales!B3.*CUBEVALUE/);
    const bytes = await x.save(),
      out = await JSZip.loadAsync(bytes);
    const c = parse(await contents(out, file)).querySelector('c[r="B2"]');
    assert.equal(c.querySelector("v")?.textContent, "5");
    assert.equal(c.querySelector("f").textContent, '_xlfn._xlws.PY("2+3",0)');
    assert.match(x.prompts.at(-1), /オンライン/);
    if (!n) await x.open("second.xlsx", bytes);
  }
  // A change of the look alone stores the cell anew; the result stays with it.
  await p.evaluate(() => window.ChtWebSheetAgentRuntime.operations.applyOps(
    [{ type: "setStyle", sheetName: "Sales", range: "B2", style: { bold: true } }]));
  assert.equal(await x.grid("B2"), "5");
  await x.edit("B2", "=3+4");
  assert.equal(await x.grid("B2"), "7");
  assert.doesNotMatch(await capabilities(p), /Sales!B2/);
  assert.deepEqual(x.errors, []);
});
