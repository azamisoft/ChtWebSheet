import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import { session } from "./helpers/excel-session.mjs";
import {
  action,
  cell,
  fixture,
  nodes,
  parse,
  rejectInput,
  structure,
  tick,
} from "./helpers/excel-object-scenarios.mjs";

const sheet1 = "xl/worksheets/sheet1.xml";
async function variant(name, edits) {
  const z = await JSZip.loadAsync(await fixture(name));
  for (const [part, change] of Object.entries(edits)) {
    if (change == null) z.remove(part);
    else {
      const original = await z.file(part).async("string");
      const text = change(original);
      assert.notEqual(text, original);
      z.file(part, text);
    }
  }
  return z.generateAsync({ type: "nodebuffer" });
}

test("Validation continuity on both axes, distinct rules and atomic text paste after reopening", async (t) => {
  const x = await session(t);
  const { open, save, p, edit } = x;
  const data = await variant("valid", {
    [sheet1]: (s) => s.replace('sqref="C2:C7"', 'sqref="C2:E7"').replace('sqref="D2:D7"', 'sqref="F2:F7"'),
  });
  await open("tiers.xlsx", data);
  await structure(p, "D2", "insert", "entire-column");
  await structure(p, "G2", "insert", "entire-column");
  await structure(p, "A4", "insert", "entire-row");
  const out = await save();
  const z = await JSZip.loadAsync(out);
  const rules = nodes(parse(await z.file(sheet1).async("string")), "dataValidation");
  assert.deepEqual(rules.map((n) => n.getAttribute("sqref")).sort(), ["B2:B8", "C2:F8", "H2:H8"]);
  await open("tiers2.xlsx", out);
  await edit("D4", "-3");
  await rejectInput(p, "Invalid");
  await edit("G4", "allowed");
  assert.equal(await x.grid("G4"), "allowed");
  const box = p.locator("#selectedCellLabel");
  await box.click();
  await box.fill("C4");
  await box.press("Enter");
  await tick(p);
  await p.evaluate(() => {
    const d = new DataTransfer();
    d.setData("text/plain", "4\t-1");
    document.dispatchEvent(
      new ClipboardEvent("paste", { clipboardData: d, bubbles: true, cancelable: true }),
    );
  });
  await rejectInput(p, "Invalid");
  const after = await JSZip.loadAsync(await save());
  assert.equal(
    parse(await after.file(sheet1).async("string")).querySelectorAll('c[r="C4"] v,c[r="D4"] v').length,
    0,
  );
  assert.deepEqual(x.prompts, []);
});

test("Print titles and multiple areas follow insert, delete, rename and undo", async (t) => {
  const x = await session(t);
  await x.open("bands.xlsx", await fixture("areas"));
  await structure(x.p, "A1", "insert", "entire-row");
  await structure(x.p, "A2", "insert", "entire-column");
  await structure(x.p, "B4", "delete", "entire-row");
  await action(x, "areas", "name");
  const out = await x.save();
  const z = await JSZip.loadAsync(out);
  const names = nodes(parse(await z.file("xl/workbook.xml").async("string")), "definedName");
  const text = (key) =>
    names.find((n) => n.getAttribute("name") === "_xlnm.Print_" + key).textContent.replaceAll("$", "");
  assert.equal(text("Area"), "'Q4 Sales'!B2:F9,'Q4 Sales'!I3:K12");
  assert.deepEqual(text("Titles").split(",").sort(), ["'Q4 Sales'!2:2", "'Q4 Sales'!B:B"]);
  await x.open("after.xlsx", out, "Q4 Sales");
  await action(x, "areas", "undo");
  const copy = await JSZip.loadAsync(await x.save());
  const ref = nodes(parse(await copy.file("xl/workbook.xml").async("string")), "definedName").find(
    (n) => n.getAttribute("name") === "_xlnm.Print_Area",
  );
  assert.equal(ref.textContent.replaceAll("$", ""), text("Area"));
  assert.deepEqual(x.prompts, []);
});

test("First, even and odd header/footer pictures, copied sheets and missing image cancellation", async (t) => {
  const x = await session(t);
  const raw = await variant("plate", {
    "xl/workbook.xml": (s) => s.replace("$A$1:$J$10", "$A$1:$D$10"),
    [sheet1]: (s) =>
      s
        .replace('fitToHeight="0"', 'scale="100"')
        .replace('fitToPage="1"', 'fitToPage="0"')
        .replace("<headerFooter>", '<headerFooter differentFirst="1" differentOddEven="1">')
        .replace(
          "</headerFooter>",
          '<evenFooter>&amp;R&amp;G</evenFooter><firstHeader>&amp;C&amp;G</firstHeader></headerFooter><rowBreaks count="2" manualBreakCount="2"><brk id="4" max="16383" man="1"/><brk id="7" max="16383" man="1"/></rowBreaks>',
        ),
    "xl/drawings/vmlDrawing1.vml": (s) =>
      s.replace(
        /<v:shape .*?<\/v:shape>/,
        (shape) =>
          shape +
          shape.replace('"LH"', '"RFEVEN"').replace("s1025", "s1026") +
          shape.replace('"LH"', '"CHFIRST"').replace("s1025", "s1027"),
      ),
  });
  await x.open("pictures.xlsx", raw);
  await action(x, "plate", "dup");
  const out = await x.save();
  const z = await JSZip.loadAsync(out);
  assert.equal(z.file(/^xl\/drawings\/.*\.vml$/).length, 2);
  await x.open("reopened.xlsx", out, "Sales (2)");
  await x.p.evaluate(() => {
    window.print = () => {
      window.called = true;
    };
  });
  await x.p.keyboard.press("Control+p");
  await x.p.click('[data-data-dialog-action="print-now"]');
  await x.p.waitForFunction(() => window.called);
  const pictures = await x.p
    .locator("#workbookPrintSurface [data-print-picture]")
    .evaluateAll((images) => images.map((img) => [img.dataset.printPicture, img.naturalWidth > 0]));
  assert.deepEqual(pictures, [
    ["CHfirst", true],
    ["RFeven", true],
    ["LH", true],
  ]);
  await x.p.evaluate(() => window.dispatchEvent(new Event("afterprint")));
  assert.deepEqual(x.prompts, []);
  const broken = await variant("plate", { "xl/media/image1.png": null });
  await x.open("missing.xlsx", broken);
  x.downloads.length = 0;
  await x.save("xlsx", false);
  assert.equal(x.downloads.length, 0);
  assert.match(x.prompts.at(-1), /legacyDrawingHF/);
});

test("Deleted link target cannot jump to another record or launch an external page", async (t) => {
  const x = await session(t);
  await x.open("links.xlsx", await fixture("core"));
  await structure(x.p, "A5", "delete", "entire-row");
  await x.p.click('.sheet-tab[data-sheet-index="2"]');
  const a = x.p.locator(cell("A8")).first();
  assert.match(await a.locator("a").getAttribute("href"), /#REF!/);
  await a.click({ position: { x: 7, y: 7 } });
  await tick(x.p);
  assert.equal(await x.p.locator(".sheet-tab.is-active").textContent(), "Review");
  assert.equal(x.context.pages().length, 1);
  await x.save("xlsx", false);
  assert.equal(x.downloads.length, 0);
  assert.match(x.prompts.at(-1), /hyperlink.*#REF!/);
});

// Change otherwise well-formed serialized objects, without removing any of
// them. The last verification pass must block a silent successful save.
for (const [file, issue] of [
  ["all", /Print_Area/],
  ["props", /core.xml.*title/],
  ["plate", /legacyDrawingHF/],
])
  test("Final package audit can cancel altered " + file + " bindings", async (t) => {
    const x = await session(t);
    await x.open("fault.xlsx", await fixture(file));
    await x.p.evaluate(() => {
      const original = XMLSerializer.prototype.serializeToString;
      XMLSerializer.prototype.serializeToString = function (n) {
        const s = original.call(this, n);
        if (n.localName === "workbook") return s.replace("$A$1:$J$12", "$A$1:$I$12");
        if (n.localName === "coreProperties") return s.replace("Travel summary", "Other");
        if (n.localName === "worksheet")
          return s
            .replace(/(<legacyDrawingHF[^>]*r:id=")[^"]+/, "$1absent")
            .replace('location="Sales!A5"', 'location="Sales!A6"')
            .replace("Sales!B2:B7", "Sales!B3:B8")
            .replace('sqref="C2:C7"', 'sqref="C3:C7"')
            .replace('<brk id="5"', '<brk id="6"');
        return s;
      };
    });
    await x.save("xlsx", false);
    assert.equal(x.downloads.length, 0);
    const message = x.prompts.at(-1);
    assert.match(message, issue);
    if (file === "all")
      for (const pattern of [/hyperlink/, /sparkline/, /validation/, /rowBreaks/])
        assert.match(message, pattern);
    assert.deepEqual(x.errors, []);
  });

test("Privacy flag suppresses personal fields without replacing the original title", async (t) => {
  const x = await session(t);
  const raw = await variant("props", {
    "xl/workbook.xml": (s) => s.replace("<workbookPr ", '<workbookPr filterPrivacy="1" '),
  });
  await x.open("private.xlsx", raw);
  const z = await JSZip.loadAsync(await x.save());
  const core = await z.file("docProps/core.xml").async("string");
  const app = await z.file("docProps/app.xml").async("string");
  assert.match(core, /Travel summary/);
  assert.doesNotMatch(core, /Demo writer/);
  assert.doesNotMatch(app, /Acme|>Manager</);
  assert.deepEqual(x.prompts, []);
});

test("Cross-sheet sparklines follow a source rename, while copies bind to their own range", async (t) => {
  const x = await session(t);
  const raw = await variant("chart", {
    [sheet1]: (s) => s.replace(/<extLst>.*?<\/extLst>/, ""),
  });
  const original = await JSZip.loadAsync(await fixture("chart"));
  const block = (await original.file(sheet1).async("string")).match(/<extLst>.*?<\/extLst>/)[0];
  const zip = await JSZip.loadAsync(raw);
  const part = "xl/worksheets/sheet3.xml";
  zip.file(part, (await zip.file(part).async("string")).replace("</worksheet>", block + "</worksheet>"));
  await x.open("cross.xlsx", await zip.generateAsync({ type: "nodebuffer" }));
  await action(x, "chart", "col");
  await action(x, "chart", "name");
  const read = async (part) => {
    const z = await JSZip.loadAsync(await x.save());
    const line = nodes(parse(await z.file(part).async("string")), "sparkline")[0];
    return [nodes(line, "sqref")[0].textContent, nodes(line, "f")[0].textContent];
  };
  assert.deepEqual(await read(part), ["G9", "'Q4 Sales'!C2:C7"]);
  await x.open("copy.xlsx", await fixture("chart"));
  await action(x, "chart", "dup");
  assert.deepEqual(await read("xl/worksheets/sheet4.xml"), ["G9", "'Sales (2)'!B2:B7"]);
  assert.deepEqual(x.prompts, []);
});
