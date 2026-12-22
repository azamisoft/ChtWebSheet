import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { test } from "node:test";
import { session } from "./helpers/excel-session.mjs";
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { JSDOM } from "jsdom";
const all = (doc, k) => Array.from(doc.getElementsByTagNameNS("*", k));
const one = (doc, k) => all(doc, k)[0];
const part = async (z, path) =>
  new JSDOM(await z.file(path).async("string"), { contentType: "text/xml" }).window.document;
const sheetPath = "xl/worksheets/sheet1.xml",
  drawingPath = "xl/drawings/drawing1.xml";
const modelOf = async (save) =>
  JSON.parse(
    (await save("html"))
      .toString()
      .match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );
const standalone = (model) =>
  Buffer.from(
    '<script id="websheet-model" type="application/json">' +
      JSON.stringify(model).replace(/</g, "\\u003c") +
      "</script>",
  );
async function emit(name, data) {
  if (process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/data-" + name + ".xlsx", data);

  return JSZip.loadAsync(data);
}
import { dataExpression } from "../../src/modules/data/query-expressions.js";
import { checkLock, rangePermitted } from "../../src/modules/workbook/excel-permissions.js";
import {
  readPackage,
  sheetMetadata,
  releasePackage,
} from "../../src/modules/workbook/excel-package-reader.js";
import { binaryWorkbook } from "../../src/modules/workbook/excel-binary.js";
import * as XLSX from "@e965/xlsx";
const pack = (z) => z.generateAsync({ type: "nodebuffer" });
const base = () => {
  const b = new ExcelJS.Workbook();
  b.addWorksheet("Sales").addRows([
    ["Key", "Qty"],
    ["A", 2],
    ["B", 3],
  ]);
  return b;
};
const archive = async (b) => JSZip.loadAsync(await b.xlsx.writeBuffer());
async function change(z, path, from, to) {
  const xml = await z.file(path).async("string");
  assert.ok(xml.includes(from), path);
  z.file(path, xml.replace(from, to));
}
const mExpr =
  'let T = #table({"Zone","Qty"}, {{"East","2"},{"West","1"},{"East","5"}}), Typed = Table.TransformColumnTypes(T,{{"Qty", Int64.Type}}), #"Selected Rows" = Table.SelectRows(Typed, each [Qty] > 1) in Table.Group(#"Selected Rows", {"Zone"}, {{"Total", each List.Sum([Qty]), type number}})';
test("M and DAX local expressions handle grouping and related filters without executing unsupported connectors", () => {
  const m = (expression) => dataExpression({ language: "M", expression }, null, () => null);
  assert.deepEqual(m(mExpr).rows, [["East", 7]]);
  assert.throws(() => m('Web.Contents("https://example.invalid")'), /web.contents/);
  assert.throws(() => m('Table.RemoveColumns(#table({"Qty"},{{1}}),{"Oops"})'), /Oops/);
  const dax = (expression) =>
    dataExpression({ language: "DAX", expression }, null, () => ({
      columns: ["Qty", "Cost.Price", "Cost.Area"],
      rows: [
        [2, 5, "East"],
        [3, 4, "West"],
      ],
    }));
  assert.deepEqual(
    dax(
      'EVALUATE ROW("Amount", SUMX(Sales,Sales[Qty]*RELATED(Cost[Price])),"East",CALCULATE(SUM(Sales[Qty]),Cost[Area]="East"))',
    ).rows,
    [[22, 2]],
  );
  assert.throws(() => dax("SUM(Sales[Missing])"), /Missing/);
});
async function go(p, addr) {
  const box = p.locator("#selectedCellLabel");
  await box.click();
  await box.fill(addr);
  await box.press("Enter");
  await p.waitForFunction((a) => document.querySelector("#selectedCellLabel")?.textContent === a, addr);
}
async function query(p, expr, language) {
  for (const sel of [
    '[data-ribbon-tab="data"]',
    '[data-ribbon-command="data-get-menu"]',
    '[data-data-menu-action="other-data-sources"]',
    '[data-data-menu-action="get-blank-query"]',
  ])
    await p.click(sel);
  await p.selectOption("[data-expression-language]", language);
  await p.fill("[data-query-expression]", expr);
  await p.click('[data-data-dialog-action="query-transform-expression"]');
  await p.waitForSelector("[data-query-expression]:placeholder-shown");
  await p.click('[data-data-dialog-action="query-transform-load"]:visible');
}
test("Power Query editor previews and loads M, then DAX over a workbook table", async (t) => {
  const { open, save, edit, p, grid, errors } = await session(t);
  const book = base();
  book.getWorksheet(1).getCell("H9").value = "end";
  book.getWorksheet(1).addTable({
    name: "SalesData",
    ref: "A1",
    columns: [{ name: "Key" }, { name: "Qty" }],
    rows: [
      ["A", 2],
      ["B", 3],
    ],
  });
  await open("query.xlsx", await book.xlsx.writeBuffer());
  await go(p, "D1");
  await query(
    p,
    'let T=Excel.CurrentWorkbook(){[Name="SalesData"]}[Content] in Table.AddColumn(T, "Total", each [Qty] * 3)',
    "M",
  );
  assert.equal(await grid("F3"), "9");
  await go(p, "D6");
  await query(p, 'EVALUATE ROW("Total",SUM(SalesData[Qty]))', "DAX");
  assert.equal(await grid("D7"), "5");
  const model = await modelOf(save);
  assert.deepEqual(
    model.sheets[0].queries.map((q) => q.transformSteps.at(-1).language),
    ["M", "DAX"],
  );
  const bytes = await save();
  await emit("steps", bytes);
  await open("steps.xlsx", bytes);
  await edit("B3", "6");
  await p.click('[data-ribbon-tab="data"]');
  await p.click('[data-ribbon-command="data-refresh-menu"]');
  await p.click('[data-data-menu-action="refresh-all"]');
  await p.waitForFunction(
    () => document.querySelector('.sheet-cell[data-address="F3"] .cell-content')?.textContent === "18",
  );
  assert.equal(await grid("D7"), "8");
  assert.deepEqual(errors, []);
});
test("VBA calls parameterized procedures with local variables, Set, With, and no fall-through", async (t) => {
  const { open, save, grid, p, errors } = await session(t);
  await open("entry.xlsx", await base().xlsx.writeBuffer());
  const model = await modelOf(save);
  model.macros = [
    {
      id: "m1",
      name: "Calculate",
      code: 'Sub Dangerous()\nRange("B2") = 123\nEnd Sub\nSub Calculate()\n Application.Worksheets("sales").Range("B1:C2").Cells(2,2).Value2 = 21\n Application.EnableEvents = False\n n = 2\n Call Bump(n)\n Set dest = Range("F2")\n With dest\n .Value = Multiply(n, 4)\n End With\n Call Pair(value:=n, count:=n)\n Range("G2")=Multiply(y:=3, x:=n)\n Range("H2")=Multiply(x:=n)\nEnd Sub\nSub Pair(ByRef count As Long, ByRef value As Long)\n count=count+1\n value=value+count\nEnd Sub\nPrivate Sub Worksheet_Change(ByVal Target As Range)\n Range("D2").Value = Target.Value2 + 1\nEnd Sub\nSub Bump(ByRef n As Long)\n n = n + 1\nEnd Sub\nFunction Multiply(ByVal x As Long, Optional ByVal y As Long = 2) As Long\n Multiply = x * y\nEnd Function',
    },
  ];
  await open("code.html", standalone(model));
  await p.click('[data-ribbon-tab="view"]');
  await p.click('[data-ribbon-command="view-macros"]');
  await p.click('[data-data-dialog-action="macro-run"]');
  await p.click("#workbookCompatibility");
  assert.match(await p.locator("#workbookCapabilities tbody").textContent(), /実行済み/);
  await p.click("#workbookCapabilities header button");
  assert.equal(await grid("F2"), "12");
  assert.equal(await grid("G2"), "24");
  assert.equal(await grid("H2"), "16");
  assert.equal(await grid("C2"), "21");
  assert.equal(await grid("D2"), "22");
  assert.equal(await grid("B2"), "2");
  assert.deepEqual(errors, []);
});
test("binary downloads have native signatures and preserve original bytes until a cell changes", async (t) => {
  const { open, save, grid, edit, errors, prompts } = await session(t);
  for (const format of ["xls", "xlsb"]) {
    await open("start.xlsx", await base().xlsx.writeBuffer());
    const bytes = await save(format);
    assert.equal(bytes.subarray(0, 4).toString("hex"), format === "xls" ? "d0cf11e0" : "504b0304");
    if (format === "xlsb") assert.ok((await JSZip.loadAsync(bytes)).file("xl/workbook.bin"));
    await open("binary." + format, bytes);
    assert.equal(await grid("B2"), "2");
    assert.ok((await save(format)).equals(bytes));
    const count = prompts.length;
    await edit("B2", "17");
    const updated = await save(format);
    assert.equal(prompts.length, count, format + " rebuilt");
    if (format === "xls") {
      assert.equal(updated.length, bytes.length);
      assert.ok(updated.filter((v, j) => v !== bytes[j]).length <= 8);
    } else {
      const a = await JSZip.loadAsync(bytes),
        b = await JSZip.loadAsync(updated);
      for (const name of Object.keys(a.files))
        if (a.file(name) && !name.endsWith("/sheet1.bin"))
          assert.deepEqual(
            await a.file(name).async("nodebuffer"),
            await b.file(name).async("nodebuffer"),
            name,
          );
    }
    assert.equal(XLSX.read(updated, { type: "buffer" }).Sheets.Sales.B2.v, 17);
    await open("check." + format, updated);
    assert.equal(await grid("B2"), "17");
    const replacement = format === "xls" ? "東" : "東京・大阪";
    await edit("A2", replacement);
    const textUpdate = await save(format);
    assert.equal(prompts.length, count, format + " converted a native label");
    await open("labels." + format, textUpdate);
    assert.equal(await grid("A2"), replacement);
    assert.equal(await grid("A3"), "B");
    assert.equal(await grid("B2"), "17");
  }
  assert.deepEqual(errors, []);
});
test("Excel templates use native content types and reopen in CWS", async (t) => {
  const { open, save, grid, errors } = await session(t);
  await open("start.xlsx", await base().xlsx.writeBuffer());
  for (const format of ["xltx", "xltm"]) {
    const bytes = await save(format);
    const z = await JSZip.loadAsync(bytes);
    assert.match(
      await z.file("[Content_Types].xml").async("text"),
      format === "xltx" ? /spreadsheetml.template.main\+xml/ : /excel.template.macroEnabled.main\+xml/i,
    );
    await open("template." + format, bytes);
    assert.equal(await grid("B2"), "2");
  }
  assert.deepEqual(errors, []);
});
test("large sheet with a distant formula does not materialize a rectangle", async (t) => {
  const { open, save, grid, errors } = await session(t);
  const book = base(),
    source = book.addWorksheet("Lookup");
  source.getCell("XFD1").value = 15;
  for (let i = 2; i <= 4000; i++) source.getCell("A" + i).value = i;
  book.getWorksheet(1).getCell("B2").value = { formula: "Lookup!XFD1+Lookup!A4000", result: 4015 };
  const bytes = await book.xlsx.writeBuffer();
  await open("large.xlsx", bytes);
  assert.equal((await grid("B2")).replaceAll(",", ""), "4015");

  const z = await emit("sparse", await save());
  assert.ok((await z.file("xl/worksheets/sheet2.xml").async("string")).includes('r="XFD1"'));
  assert.throws(() => binaryWorkbook(XLSX, bytes, "xls"), /XLS/);
  const first = await readPackage(bytes, JSZip);
  assert.equal(await readPackage(bytes, JSZip), first);
  assert.throws(() => first.file(sheetPath, "<worksheet/>"), /read-only/);
  assert.equal(first.file(sheetPath).async("text"), first.file(sheetPath).async("text"));
  assert.doesNotMatch(await sheetMetadata(first, sheetPath), /<sheetData/);
  releasePackage(bytes);
  assert.notEqual(await readPackage(bytes, JSZip), first);
  assert.deepEqual(errors, []);
});

const posts = (p) => p.locator("#cellCommentThreadPopup .comment-thread-text").allTextContents();
async function thread(p, address = "A2") {
  await p.hover('.sheet-cell[data-address="' + address + '"] .cell-annotation-marker.is-comment');
  await p.waitForSelector("#cellCommentThreadPopup");
}
test("thread authors, identifiers, appended replies and resolution survive a second save", async (t) => {
  const ui = await session(t);
  const { open, p, save, errors } = ui;
  await open("review.xlsx", await base().xlsx.writeBuffer());
  const model = await modelOf(save);
  model.sheets[0].cells["2:1"].comment = {
    replies: [
      { author: "Akira", text: "Review?", createdAt: "2026-01-02T11:21:00Z" },
      { author: "Yun", text: "OK" },
    ],
  };
  model.sheets[0].cells["2:2"].comment = { replies: [{ author: "Akira", text: "Second" }] };
  await open("review.html", standalone(model));
  const bytes = await save();
  const first = await JSZip.loadAsync(bytes);
  const path = "xl/threadedComments/threadedComment1.xml";
  const original = one(await part(first, path), "threadedComment").getAttribute("id");
  await open("discuss.xlsx", bytes);
  const other = await session(t, ui);
  await other.open("copy.xlsx", bytes);
  const sync = '[data-comment-thread-action="sync"]';
  for (const page of [other.p, p]) {
    await thread(page);
    assert.equal(await page.getAttribute(sync, "aria-pressed"), "false");
    await page.click(sync);
    assert.equal(await page.getAttribute(sync, "aria-pressed"), "true");
  }
  for (const page of [p, other.p]) {
    await thread(page, "B2");
    await page.waitForSelector('#cellCommentThreadPopup[data-col="2"]');
    await page.click(sync);
    await thread(page);
    await page.waitForSelector('#cellCommentThreadPopup[data-col="1"]');
    assert.equal(await page.getAttribute(sync, "aria-pressed"), "true");
  }
  await other.p.fill("#cellCommentThreadPopup textarea", "unsent");
  await thread(p, "B2");
  await p.waitForSelector('#cellCommentThreadPopup[data-col="2"]');
  await p.fill("#cellCommentThreadPopup textarea", "Separate");
  await p.click('[data-comment-thread-action="reply"]');
  await thread(p);
  await p.waitForSelector('#cellCommentThreadPopup[data-col="1"]');
  assert.deepEqual(await posts(p), ["Review?", "OK"]);
  await p.fill("#cellCommentThreadPopup textarea", "Thanks");
  await p.click('[data-comment-thread-action="reply"]');
  await thread(p);
  await p.click('[data-comment-thread-action="resolve"]');
  await other.p.waitForSelector('[data-comment-thread-action="resolve"][aria-pressed="true"]');
  assert.deepEqual(await posts(other.p), ["Review?", "OK", "Thanks"]);
  assert.equal(await other.p.inputValue("#cellCommentThreadPopup textarea"), "unsent");
  await other.p.click(sync);
  assert.equal(await other.p.getAttribute(sync, "aria-pressed"), "false");
  await thread(other.p, "B2");
  await other.p.waitForSelector('#cellCommentThreadPopup[data-col="2"]');
  assert.equal(await other.p.getAttribute(sync, "aria-pressed"), "true");
  assert.deepEqual(await posts(other.p), ["Second", "Separate"]);
  const copy = await JSZip.loadAsync(await other.save());
  const forCell = (xml, address) =>
    all(xml, "threadedComment").filter((n) => n.getAttribute("ref") === address);
  const peerComments = forCell(await part(copy, path), "A2");
  assert.equal(forCell(await part(copy, path), "B2").length, 2);
  assert.equal(peerComments.length, 3);
  const result = await save(),
    z = await emit("threads", result);
  const comments = forCell(await part(z, path), "A2");
  assert.equal(comments.length, 3);
  assert.equal(comments[0].getAttribute("id"), original);
  assert.equal(comments[0].getAttribute("done"), "1");
  assert.equal(comments[2].getAttribute("parentId"), original);
  assert.equal(comments[2].getAttribute("id"), peerComments[2].getAttribute("id"));
  for (const post of comments)
    assert.match(post.getAttribute("id"), /^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/);
  assert.deepEqual(other.errors, []);
  assert.deepEqual(
    all(await part(z, "xl/persons/person.xml"), "person")
      .slice(0, 2)
      .map((n) => n.getAttribute("displayName")),
    ["Akira", "Yun"],
  );
  await open("discussed.xlsx", result);
  await thread(p);
  assert.equal(await p.getAttribute('[data-comment-thread-action="resolve"]', "aria-pressed"), "true");
  assert.deepEqual(await posts(p), ["Review?", "OK", "Thanks"]);
  assert.deepEqual(errors, []);
});
test("anonymous, password and restricted editable ranges stay distinct after reopening", async (t) => {
  const { open, edit, save, p, grid, errors } = await session(t);
  const z = await archive(base());
  await change(
    z,
    sheetPath,
    "</sheetData>",
    '</sheetData><sheetProtection sheet="1" password="83AF" insertHyperlinks="0" sort="0"/><protectedRanges><protectedRange name="Free" sqref="B2 D5"/><protectedRange name="Team" password="83AF" sqref="B3"/></protectedRanges>',
  );
  assert.equal(await checkLock({ password: "83AF" }, "password"), true);
  assert.equal(await checkLock({ password: "83AF" }, "bad"), false);
  assert.equal(await checkLock({ securityDescriptor: "opaque" }, ""), false);
  await open("grants.xlsx", await pack(z));
  await edit("B2", "9");
  assert.equal(await grid("B2"), "9");
  await p.click(".sheet-tab.is-active", { button: "right" });
  await p.click('[data-sheet-menu-action="protect"]');
  await p.selectOption('[data-data-field="unlockArea"]', { label: "Team (B3)" });
  await p.fill('[data-data-field="sheetUnprotectPassword"]', "password");
  await p.click('[data-data-dialog="sheet-unprotect"] [data-data-dialog-action="ok"]');
  await edit("B3", "12");
  assert.equal(await grid("B3"), "12");
  const bytes = await save(),
    xml = await part(await emit("grants", bytes), sheetPath);
  assert.equal(one(xml, "sheetProtection").getAttribute("password"), "83AF");
  assert.equal(one(xml, "sheetProtection").getAttribute("insertHyperlinks"), "0");
  assert.equal(all(xml, "protectedRange").length, 2);
  await open("protected.xlsx", bytes);
  const sheet = (await modelOf(save)).sheets[0];
  assert.ok(sheet.protection.enabled);
  assert.equal(rangePermitted(sheet, 2, 2), true);
  assert.equal(rangePermitted(sheet, 3, 2), false);
  assert.equal(rangePermitted(sheet, 2, 1), false);
  assert.deepEqual(errors, []);
});
test("x14 spill dropdown and relative custom validation keep cross-sheet anchors on save", async (t) => {
  const { open, edit, save, p, grid, errors } = await session(t);
  const book = base(),
    sheet = book.getWorksheet(1),
    lookup = book.addWorksheet("Source");
  lookup.getCell("A1").value = { formula: "_xlfn.SEQUENCE(3,1,10,2)", result: 10 };
  lookup.getCell("B2").value = 2;
  lookup.getCell("B3").value = 8;
  sheet.getCell("D4").value = "end";
  sheet.dataValidations.add("D2:D3", {
    type: "custom",
    showErrorMessage: true,
    formulae: ["AND(D2>Source!$B2,D2<20)"],
  });
  const z = await archive(book);
  await change(
    z,
    sheetPath,
    "</worksheet>",
    '<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" showErrorMessage="1"><x14:formula1><xm:f>_xlfn.ANCHORARRAY(Source!$A$1)</xm:f></x14:formula1><xm:sqref>C2:C3</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>',
  );
  await open("validate.xlsx", await pack(z));
  async function choose() {
    await go(p, "C3");
    await p.keyboard.press("Alt+ArrowDown");
    await p.waitForSelector("[data-validation-dropdown-choice]");
    assert.deepEqual(await p.locator("[data-validation-dropdown-choice]").allTextContents(), [
      "10",
      "12",
      "14",
    ]);
    await p.click('[data-validation-dropdown-choice="12"]');
  }
  await choose();
  assert.equal(await grid("C3"), "12");
  await edit("D2", "4");
  assert.equal(await grid("D2"), "4");
  await edit("D3", "11");
  assert.equal(await grid("D3"), "11");
  const bytes = await save(),
    xml = await part(await emit("validation", bytes), sheetPath);
  assert.equal(one(xml, "sqref").textContent, "C2:C3");
  assert.match(one(xml, "f").textContent, /ANCHORARRAY/);
  await open("validated.xlsx", bytes);
  await choose();
  await edit("D3", "4");
  await p.click('[data-message-box-result="cancel"]');
  assert.equal(await grid("D3"), "11");
  assert.deepEqual(errors, []);
});

test("native Power Query mashup, queryTable and connection survive edits and a second import", async (t) => {
  const { open, edit, save, errors, p } = await session(t);
  const b = base();
  b.getWorksheet(1).addTable({
    name: "SourceData",
    ref: "A1",
    columns: [{ name: "Key" }, { name: "Qty" }],
    rows: [
      ["A", 2],
      ["B", 3],
    ],
  });
  const z = await archive(b),
    m = new JSZip();
  m.file("Formulas/Section1.m", 'section Section1;\nshared #"By region" = ' + mExpr + ";");
  const payload = await pack(m),
    header = Buffer.alloc(8);
  header.writeUInt32LE(payload.length, 4);
  const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const root = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  const rel = (type, target) =>
    '<Relationship Id="' + type + '" Type="' + root + type + '" Target="' + target + '"/>';
  const links = (text) =>
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    text +
    "</Relationships>";
  const custom = "customXml/item1.xml",
    props = "customXml/itemProps1.xml",
    qt = "xl/queryTables/queryTable1.xml",
    cn = "xl/connections.xml";
  const xml = Buffer.from(
    '\uFEFF<DataMashup xmlns="http://schemas.microsoft.com/DataMashup">' +
      Buffer.concat([header, payload]).toString("base64") +
      "</DataMashup>",
    "utf16le",
  );
  z.file(custom, xml);
  z.file(
    props,
    '<ds:datastoreItem ds:itemID="{714D9EB3-1FF2-4905-B885-113467A449C6}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>',
  );
  z.file("customXml/_rels/item1.xml.rels", links(rel("customXmlProps", "itemProps1.xml")));
  z.file(
    cn,
    '<connections xmlns="' +
      main +
      '"><connection id="1" name="Query - By region" type="1" refreshedVersion="6"><dbPr connection="DSN=Offline" command="Sales"/></connection></connections>',
  );
  z.file(
    qt,
    '<queryTable xmlns="' +
      main +
      '" name="SourceData" connectionId="1"><queryTableRefresh nextId="3"><queryTableFields count="2"><queryTableField id="1" tableColumnId="1"/><queryTableField id="2" tableColumnId="2"/></queryTableFields></queryTableRefresh></queryTable>',
  );
  await change(z, "xl/tables/table1.xml", "<table ", '<table tableType="queryTable" connectionId="1" ');
  z.file("xl/tables/_rels/table1.xml.rels", links(rel("queryTable", "../queryTables/queryTable1.xml")));
  await change(
    z,
    "xl/_rels/workbook.xml.rels",
    "</Relationships>",
    rel("customXml", "../" + custom) + rel("connections", "connections.xml") + "</Relationships>",
  );
  await change(
    z,
    "[Content_Types].xml",
    "</Types>",
    [
      [props, "customXmlProperties"],
      [qt, "spreadsheetml.queryTable"],
      [cn, "spreadsheetml.connections"],
    ]
      .map(
        ([file, mime]) =>
          '<Override PartName="/' +
          file +
          '" ContentType="application/vnd.openxmlformats-officedocument.' +
          mime +
          '+xml"/>',
      )
      .join("") + "</Types>",
  );
  await open("native.xlsx", await pack(z));
  const model = await modelOf(save);
  await p.click("#workbookCompatibility");
  const native = p.locator("#workbookCapabilities tbody tr").filter({hasText:"M · By region"});
  await native.locator("button").click();
  assert.match(await native.textContent(), /East \| 7/);
  await p.click("#workbookCapabilities header button");
  assert.deepEqual(model.excelPrograms, [{ name: "By region", expression: mExpr }]);
  await edit("B2", "7");
  for (const n of [1, 2]) {
    const bytes = await save(),
      saved = await emit("query", bytes);
    for (const path of [custom, props, cn, qt]) {
      assert.ok(saved.file(path), path);
      assert.ok(
        (await saved.file(path).async("nodebuffer")).equals(await z.file(path).async("nodebuffer")),
        path,
      );
    }
    assert.match(
      await saved.file("xl/tables/_rels/table1.xml.rels").async("text"),
      /queryTables\/queryTable1.xml/,
    );
    await open("n" + n + ".xlsx", bytes);
  }
  assert.deepEqual(errors, []);
});

test("DAX follows Excel model keys and refreshes both a related sum and a sliced metric", async (t) => {
  const { open, save, edit, p, grid, errors } = await session(t);
  const book = base();
  book.getWorksheet(1).getCell("G9").value = "end";
  const make = (s, name, col, rows) =>
    s.addTable({ name, ref: "A1", columns: [{ name: "Key" }, { name: col }], rows });
  make(book.getWorksheet(1), "Facts", "Qty", [
    ["A", 2],
    ["B", 3],
  ]);
  make(book.addWorksheet("Lookup"), "Costs", "Price", [
    ["B", 5],
    ["A", 10],
  ]);
  const z = await archive(book);
  await change(
    z,
    "xl/workbook.xml",
    "</workbook>",
    '<extLst><ext uri="{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}"><x15:dataModel xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:modelRelationships><x15:modelRelationship fromTable="Facts" fromColumn="Key" toTable="Costs" toColumn="Key"/></x15:modelRelationships></x15:dataModel></ext></extLst></workbook>',
  );
  await open("relation.xlsx", await pack(z));
  await go(p, "D1");
  await query(
    p,
    'EVALUATE ROW("Value", SUMX(Facts, Facts[Qty]*RELATED(Costs[Price])), "Count", CALCULATE(SUM(Facts[Qty]),Costs[Price]>6))',
    "DAX",
  );
  assert.equal(await grid("D2"), "35");
  assert.equal(await grid("E2"), "2");
  const bytes = await save();
  await open("model.xlsx", bytes);
  await edit("B2", "4");
  await p.click('[data-ribbon-tab="data"]');
  await p.click('[data-ribbon-command="data-refresh-menu"]');
  await p.click('[data-data-menu-action="refresh-all"]');
  await p.waitForFunction(
    () => document.querySelector('.sheet-cell[data-address="D2"] .cell-content')?.textContent === "55",
  );
  assert.equal(await grid("E2"), "4");
  assert.deepEqual(errors, []);
});
test("modern sheet lock verification rejects a bad password and mixed ACLs", async (t) => {
  const { open, save, errors } = await session(t);
  const book = base();
  await book.getWorksheet(1).protect("春🌱", { spinCount: 7 });
  await open("policy.xlsx", await book.xlsx.writeBuffer());
  const lock = (await modelOf(save)).sheets[0].protection.excelLock;
  assert.equal(await checkLock(lock, "春🌱"), true);
  assert.equal(await checkLock(lock, "bad"), false);
  assert.equal(await checkLock({ ...lock, restricted: true }, "春🌱"), false);
  const xml = await part(await JSZip.loadAsync(await save()), sheetPath);
  assert.equal(one(xml, "sheetProtection").getAttribute("hashValue"), lock.hashValue);
  assert.deepEqual(errors, []);
});
test("unsupported VBA does not advance last success or write the result as plain text", async (t) => {
  const { open, save, p, grid, errors } = await session(t);
  await open("fail.xlsx", await base().xlsx.writeBuffer());
  const model = await modelOf(save);
  model.macros = [
    {
      id: "local",
      name: "BadCommand",
      code: 'Sub BadCommand()\nRange("B2") = 999\nRange("B3") = UnsupportedFunction(42)\nEnd Sub',
    },
  ];
  await open("fail.html", standalone(model));
  await p.click('[data-ribbon-tab="view"]');
  await p.click('[data-ribbon-command="view-macros"]');
  await p.click('[data-data-dialog-action="macro-run"]');
  await p.waitForSelector('[data-message-box-result="ok"]');
  assert.match(await p.locator("body").textContent(), /UnsupportedFunction/);
  await p.click('[data-message-box-result="ok"]');
  assert.equal(await grid("B2"), "2");
  await p.click("#workbookCompatibility");
  assert.match(await p.locator("#workbookCapabilities tbody").textContent(), /ロールバック/);
  await p.click("#workbookCapabilities header button");
  assert.ok(!(await modelOf(save)).macros[0].lastRunAt);
  assert.deepEqual(errors, []);
});
test("repeated images keep separate anchors, reuse media, and survive reimport", async (t) => {
  const { open, save, errors, p } = await session(t);
  const b = base(),
    png = Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aXgAAAABJRU5ErkJggg==",
      "base64",
    );
  const id = b.addImage({ buffer: png, extension: "png" });
  for (let i = 0; i < 20; i++)
    b.getWorksheet(1).addImage(id, {
      tl: { col: 2, row: i * 2 },
      br: { col: 3, row: i * 2 + 1 },
      editAs: "twoCell",
    });
  await open("pictures.xlsx", await b.xlsx.writeBuffer());
  const bytes = await save();
  const out = await JSZip.loadAsync(bytes);
  assert.equal(out.file(/^xl\/media\/[^/]+\.png$/).length, 1);
  assert.equal(all(await part(out, "xl/drawings/drawing1.xml"), "pic").length, 20);
  await open("saved.xlsx", bytes);
  await p.evaluate(() => {
    const previous = HTMLCanvasElement.prototype.toBlob;
    window.imageReencodes = 0;
    HTMLCanvasElement.prototype.toBlob = function (callback, type, ...rest) {
      if (type === "image/webp") window.imageReencodes++;
      return previous.call(this, callback, type, ...rest);
    };
  });
  for (let i = 1; i <= 2; i++) {
    const model = await modelOf(save);
    const images = model.sheets[0].images;
    assert.equal(images.length, 20);
    assert.equal(Object.keys(model.assets.images).length, 1);
    assert.equal(new Set(images.map((i) => i.assetId)).size, 1);
    assert.equal(await p.evaluate(() => window.imageReencodes), i);
  }
  assert.deepEqual(errors, []);
});
test("canceling a lossy format conversion produces no file and preserves formulas", async (t) => {
  const { open, save, grid, downloads, prompts, errors } = await session(t);
  const b = base();
  b.getWorksheet(1).getCell("C2").value = { formula: "B2+B3", result: 5 };
  await open("formulas.xlsx", await b.xlsx.writeBuffer());
  await save("xlsb", false);
  assert.equal(downloads.length, 0);
  assert.match(prompts.at(-1), /XLSB/);
  assert.equal(await grid("C2"), "5");
  assert.deepEqual(errors, []);
});

test("macro-enabled templates keep the opaque project and its relationship across two saves", async (t) => {
  const { open, save, edit, errors, p } = await session(t);
  const z = await archive(base());
  // Inert bytes. This checks package identity without running any imported code.
  const payload = Buffer.from([0, 3, 233, 10, 0, 128, 255, 32]);
  z.file("xl/vbaProject.bin", payload);
  await change(
    z,
    "xl/_rels/workbook.xml.rels",
    "</Relationships>",
    '<Relationship Id="rVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
  );
  await change(
    z,
    "[Content_Types].xml",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
  );
  await change(
    z,
    "[Content_Types].xml",
    "</Types>",
    '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
  );
  await open("source.xlsm", await pack(z));
  await p.click("#workbookCompatibility");
  assert.match(await p.locator("#workbookCapabilities tbody").textContent(), /XLSM \/ XLTM/);
  await p.click("#workbookCapabilities header button");
  await edit("B3", "8");
  for (const format of ["xltm", "xlsm"]) {
    const bytes = await save(format);
    const out = await JSZip.loadAsync(bytes);
    assert.deepEqual(await out.file("xl/vbaProject.bin").async("nodebuffer"), payload);
    const rels = await part(out, "xl/_rels/workbook.xml.rels");
    assert.equal(
      all(rels, "Relationship").filter((r) => r.getAttribute("Type").endsWith("/vbaProject")).length,
      1,
    );
    await open("retained." + format, bytes);
  }
  assert.deepEqual(errors, []);
});

test("M nested expansion and grouped DAX measures refresh after an Excel round trip", async (t) => {
  const { p, open, save, edit, grid, errors } = await session(t);
  const b = base();
  b.getWorksheet(1).addTable({
    name: "SalesData",
    ref: "A1",
    columns: [{ name: "Key" }, { name: "Qty" }],
    rows: [
      ["A", 2],
      ["B", 3],
    ],
  });
  await open("linked.xlsx", await b.xlsx.writeBuffer());
  await go(p, "D1");
  await query(
    p,
    'let T=Excel.CurrentWorkbook(){[Name="SalesData"]}[Content], J=Table.NestedJoin(T,{"Key"},T,{"Key"},"Items",JoinKind.LeftOuter) in Table.ExpandTableColumn(J,"Items",{"Qty"},{"Units"})',
    "M",
  );
  assert.equal(await grid("F3"), "3");
  await go(p, "D6");
  await query(
    p,
    'DEFINE MEASURE SalesData[Units]=SUM(SalesData[Qty]) EVALUATE SUMMARIZECOLUMNS(SalesData[Key],"Projected",VAR total=[Units] RETURN total*2)',
    "DAX",
  );
  assert.equal(await grid("E8"), "6");
  await go(p, "D10");
  await query(p, "EVALUATE TOPN(1,SalesData,SalesData[Qty],DESC)", "DAX");
  assert.equal(await grid("E11"), "3");
  await open("saved.xlsx", await save());
  await edit("B3", "7");
  for (const sel of [
    '[data-ribbon-tab="data"]',
    '[data-ribbon-command="data-refresh-menu"]',
    '[data-data-menu-action="refresh-all"]',
  ])
    await p.click(sel);
  await p.waitForFunction(
    () => document.querySelector('.sheet-cell[data-address="E8"] .cell-content')?.textContent === "14",
  );
  assert.equal(await grid("F3"), "7");
  assert.equal(await grid("E11"), "7");
  assert.deepEqual(errors, []);
});

test("Workbook benchmark records heap and validates long dependencies plus shared images on three sequential saves", async (t) => {
  const { open, save, p, errors } = await session(t);
  const b = base(),
    s = b.getWorksheet(1);
  const rows = 1800,
    count = 120;
  s.getCell("C1").value = 1;
  for (let i = 2; i <= rows; i++) s.getCell("C" + i).value = { formula: "C" + (i - 1) + "+1", result: i };
  const id = b.addImage({
    buffer: Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aXgAAAABJRU5ErkJggg==",
      "base64",
    ),
    extension: "png",
  });
  for (let j = 0; j < count; j++)
    s.addImage(id, { tl: { col: 4, row: 10 * j }, br: { col: 5, row: 10 * j + 1 }, editAs: "twoCell" });
  const cdp = await p.context().newCDPSession(p),
    metrics = [];
  const start = performance.now();
  await open("load.xlsx", await b.xlsx.writeBuffer());
  const loadMs = Math.round(performance.now() - start);
  let bytes;
  for (let i = 0; i < 3; i++) {
    const now = performance.now();
    bytes = await save();
    const saveMs = Math.round(performance.now() - now);
    await cdp.send("HeapProfiler.collectGarbage");
    const heap = await cdp.send("Runtime.getHeapUsage");
    metrics.push({ saveMs, bytes: bytes.length, heapMiB: Math.round(heap.usedSize / 1048576) });
    const z = await JSZip.loadAsync(bytes);
    assert.equal(z.file(/^xl\/media\/[^/]+\.png$/).length, 1);
    assert.equal(all(await part(z, drawingPath), "pic").length, count);
    const cell = (await part(z, sheetPath)).querySelector('c[r="C' + rows + '"]');
    assert.equal(one(cell, "f").textContent, "C" + (rows - 1) + "+1");
    assert.equal(+one(cell, "v").textContent, rows);
  }
  console.log("CWS-BENCH", JSON.stringify({ rows, count, loadMs, metrics }));
  await open("reload.xlsx", bytes);
  assert.equal((await modelOf(save)).sheets[0].images.length, count);
  assert.deepEqual(errors, []);
});

test("Refresh capability distinguishes local models, a controlled JSON connection and unavailable providers", async t=>{
 const {open,save,p,grid,errors,origin}=await session(t);
 await open("input.xlsx",await base().xlsx.writeBuffer());
 const model=await modelOf(save);
 const sourceUrl=origin+"/controlled.json";
 let reads=0;
 await p.route(sourceUrl,async r=>{
  reads++;
  if(reads===1)await r.fulfill({json:[{Key:"OK",Count:7}]});
  else await r.fulfill({status:503,body:"unavailable"});
 });
 const range={sheetIndex:0,top:1,left:5,bottom:2,right:6};
 model.sheets[0].queries=[
 {name:"Stock",id:"stock",sourceType:"json",sourceUrl,hasHeader:true,loadMode:"table",range,transformSteps:[]},
 {name:"Unavailable",id:"native",sourceType:"olap",loadMode:"connectionOnly"}
 ];
 await open("connected.html",standalone(model));
 const refresh=async()=>{
  await p.click("#workbookCompatibility");
  const rows=p.locator("#workbookCapabilities tbody tr");
  assert.equal(await rows.filter({hasText:"Unavailable"}).locator("button").count(),0);
  await rows.filter({hasText:"Stock"}).locator("button").click();
 };
 assert.equal(reads,0);
 await refresh();
 await p.waitForFunction(()=>document.querySelector('.sheet-cell[data-address="F2"] .cell-content')?.textContent==="7",null,{timeout:4000});
 assert.equal(await grid("E2"),"OK");
 await refresh();
 await p.click('[data-message-box-result="ok"]',{timeout:4000});
 assert.equal(reads,2);
 assert.equal(await grid("F2"),"7");
 await p.click("#workbookCompatibility");
 assert.match(await p.locator("#workbookCapabilities tbody").textContent(),/failed/);
 assert.deepEqual(errors,[]);
});
