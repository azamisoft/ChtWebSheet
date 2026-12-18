import { reportMatrix } from "../../src/modules/workbook/pivot-layout.js";
import { pivotValue } from "../../src/modules/formula/pivot-value.js";
import { test } from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { renameFormulaSheet, exportSpillReferences } from "../../src/modules/formula/excel-references.js";
import { parseCalendar } from "../../src/modules/formula/calendar.js";
import { readFile, writeFile } from "node:fs/promises";
import { session } from "./helpers/excel-session.mjs";

function book() {
  const w = new ExcelJS.Workbook();
  return { w, s: w.addWorksheet("Sales") };
}
function formulas(s, map) {
  for (const [addr, formula] of Object.entries(map)) s.getCell(addr).value = { formula, result: 999 };
}
async function patch(w, change) {
  const zip = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  const path = "xl/workbook.xml";
  zip.file(path, change(await zip.file(path).async("text"), zip));
  return zip.generateAsync({ type: "nodebuffer" });
}
async function check(session, map) {
  const values = await Promise.all(
    Object.keys(map).map((addr) =>
      map[addr] === ""
        ? session.p.evaluate(
            (a) => document.querySelector('.sheet-cell[data-address="' + a + '"]')?.textContent ?? "",
            addr,
          )
        : session.grid(addr),
    ),
  );
  assert.deepEqual(values, Object.values(map).map(String), Object.keys(map).join(","));
}
async function roundtrip(ui, expected, fixture) {
  await check(ui, expected);
  const file = await ui.save();
  if (fixture && process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/engine-" + fixture + ".xlsx", file);
  assert.deepEqual(ui.prompts, []);
  const zip = await JSZip.loadAsync(file);
  const xml = await zip.file("xl/worksheets/sheet1.xml").async("text");
  assert.doesNotMatch(xml, /CWS(?:MATRIX|APPLY|SPILL|EXTERNAL|INVOKE|NAMED)/i);
  await ui.open("restored.xlsx", file);
  await check(ui, expected);
  assert.deepEqual(ui.errors, []);
  return zip;
}
test("GETPIVOTDATA resolves visible measure, anchor and item expressions; unsupported formulas still warn", async (t) => {
  const ui = await session(t);
  await ui.open("report.xlsx", await readFile(new URL("./fixtures/office/getpivot.xlsx", import.meta.url)));
  await ui.edit("E2", "=GETPIVOTDATA(B1,PivotTable1!C3,A1,A3)");
  await ui.edit("E3", '=GETPIVOTDATA("Sales",PivotTable1!A1,"Region","unavailable")');
  await roundtrip(ui, { E1: 30, E2: 80, E3: "#REF!" });
  await ui.edit("E4", "=UNSUPPORTEDFUNC(1)");
  await ui.save("xlsx", false);
  assert.match(ui.prompts.join(" "), /Sales!E4/);
  assert.equal(ui.downloads.length, 1);
});
test("3D spans including quoted names, nested and qualified table references follow source edits", async (t) => {
  const { s, w } = book();
  const first = w.addWorksheet("North 1"),
    middle = w.addWorksheet("Middle"),
    last = w.addWorksheet("South 2");
  first.getCell("A1").value = 10;
  middle.getCell("A1").value = 20;
  last.getCell("A1").value = 30;
  middle.addTable({
    name: "Orders",
    ref: "A3",
    columns: [{ name: "Rate" }, { name: "Qty" }, { name: "Price" }],
    rows: [
      [1, 2, 10],
      [2, 3, 5],
    ],
  });
  formulas(s, {
    A1: "SUM('North 1:South 2'!A1)",
    A2: "AVERAGE('South 2:North 1'!A1)",
    A3: "SUMPRODUCT(Orders[Qty],Orders[Price])",
    A4: "SUM('Middle'!Orders[[#Data],[Qty]:[Price]])",
    A5: "SUM(Orders[@[Rate]:[Qty]])",
    A6: '"Other:Else!A1"',
    A7: "SUM(Missing:Middle!A1)",
  });
  const ui = await session(t);
  await ui.open("spans.xlsx", await w.xlsx.writeBuffer());
  await check(ui, { A1: 60, A2: 20, A3: 35, A4: 20, A5: 5, A6: "Other:Else!A1", A7: "#REF!" });
  await ui.p.locator(".sheet-tab", { hasText: "Middle" }).first().click();
  await ui.p.waitForFunction(() => document.querySelector(".sheet-tab.is-active")?.textContent === "Middle");
  await ui.p.locator('.sheet-cell[data-address="A1"]').click();
  await ui.edit("A1", "50");
  await check(ui, { A1: 50 });
  await ui.edit("B5", "5");
  await ui.p.locator(".sheet-tab", { hasText: "Sales" }).first().click();
  await roundtrip(ui, { A1: 90, A2: 30, A3: 45, A4: 22, A5: 7 }, "references");
});
test("Nested arrays resize across worksheets, with closures, recursion and lazy branches", async (t) => {
  const { s, w } = book();
  s.getCell("A1").value = 3;
  formulas(s, {
    B1: "LET(factor,2,MAP(SEQUENCE(A1),LAMBDA(x,x*factor)))",
    C1: "SUM(Other!A1#)",
    D1: "SUM(Other!A1:A4)",
    E1: "LET(x,3,LET(x,5,ROUND(x*1.25,1))+x)",
    E2: "LAMBDA(x,y,x^y)(2,3)",
    E3: "Factorial(5)",
    E4: "LET(mult,LAMBDA(x,x*4),mult(7))",
    E5: "LET(offsetN,2,REDUCE(0,B1#,LAMBDA(acc,item,acc+item+offsetN)))",
    E6: '"A1#"',
    E7: "SUM(_xlfn.ANCHORARRAY(B1))",
  });
  formulas(w.addWorksheet("Other"), { A1: "MAP(Sales!B1#,LAMBDA(v,v+1))" });
  const ui = await session(t);
  await ui.open(
    "lambda.xlsx",
    await patch(w, (x) =>
      x.replace(
        "<calcPr",
        '<definedNames><definedName name="Factorial">_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n=0,1,_xlpm.n*Factorial(_xlpm.n-1)))</definedName></definedNames><calcPr',
      ),
    ),
  );
  await check(ui, {
    B1: 2,
    B2: 4,
    B3: 6,
    C1: 15,
    D1: 15,
    E1: 9.3,
    E2: 8,
    E3: 120,
    E4: 28,
    E5: 18,
    E6: "A1#",
    E7: 12,
  });
  await ui.edit("A1", "2");
  await roundtrip(
    ui,
    { B1: 2, B2: 4, B3: "", C1: 8, D1: 8, E1: 9.3, E2: 8, E3: 120, E4: 28, E5: 10, E7: 6 },
    "nested",
  );
});

test("Nested horizontal and vertical reducer vectors, variance and named functions", async (t) => {
  const { w, s } = book();
  s.addRows([
    ["A", "X", 2],
    ["A", "X", 4],
    ["B", "X", 4],
    ["B", "X", 8],
  ]);
  formulas(s, {
    D1: "GROUPBY(A1:A4,C1:C4,HSTACK(SUM,HSTACK(VAR.P,STDEV.P),Spread),0,0)",
    D5: "PIVOTBY(A1:A4,B1:B4,C1:C4,VSTACK(SUM,VSTACK(AVERAGE,Spread)),0,0,,0)",
    G5: "SUM(D1#)",
  });
  const ui = await session(t);
  await ui.open(
    "group.xlsx",
    await patch(w, (x) =>
      x.replace(
        "<calcPr",
        '<definedNames><definedName name="Spread">_xlfn.LAMBDA(_xlpm.x,MAX(_xlpm.x)-MIN(_xlpm.x))</definedName></definedNames><calcPr',
      ),
    ),
  );
  await roundtrip(
    ui,
    {
      D1: "A",
      E1: 6,
      F1: 1,
      G1: 1,
      H1: 2,
      E2: 12,
      F2: 4,
      G2: 2,
      H2: 4,
      E5: "X",
      E6: 6,
      E7: 3,
      E8: 2,
      E9: 12,
      E10: 6,
      E11: 4,
      G5: 32,
    },
    "groups",
  );
});
test("Iterative dependencies across sheets converge, recompute and report divergence without stale caches", async (t) => {
  const { w, s } = book();
  s.getCell("A1").value = 12;
  formulas(s, { B1: "(Other!A1+A1)/2", C1: "ROUND(B1*2,2)", D1: "(D1+10)/2", E1: "ROUND(D1,6)" });
  formulas(w.addWorksheet("Other"), { A1: "Sales!B1/2" });
  formulas(s, { F5: "(F5+ROW()*10+COLUMN())/2", G5: "ROUND(F5,6)", F6: 'IF(F6="ROW()","ROW()","ROW()")' });
  const ui = await session(t);
  await ui.open(
    "cycles.xlsx",
    await patch(w, (x) =>
      x.replace("<calcPr ", '<calcPr iterate="1" iterateCount="80" iterateDelta="0.000000000001" '),
    ),
  );
  await check(ui, { C1: 16, E1: 10, G5: 56, F6: "ROW()" });
  await ui.edit("A1", "24");
  const z = await roundtrip(ui, { C1: 32, E1: 10, G5: 56, F6: "ROW()" }, "iterations");
  assert.match(await z.file("xl/workbook.xml").async("text"), /iterate="1"/);
  await ui.edit("D1", "=D1+1");
  await check(ui, { D1: "#NUM!" });
  await ui.save("xlsx", false);
  assert.match(ui.prompts.join(" "), /Sales!D1/);
  await ui.edit("D1", "=A1+1");
  await check(ui, { D1: 25 });
});
test("Calendar boundaries, localized dates, Excel day 60, invalid dates and 1904 epoch", async (t) => {
  const { w, s } = book();
  formulas(s, {
    A1: 'DATEVALUE("令和元年5月1日")-DATEVALUE("平成31年4月30日")',
    A2: 'DATEVALUE("平成31年5月1日")',
    A3: 'DATEVALUE("１９００年１月１日")',
    A4: 'DATEVALUE("1900-02-29")',
    A5: 'DATEVALUE("2023-02-29")',
    A6: 'DATEVALUE("29/02/2024")-DATEVALUE("20240228")',
    A7: 'DATEVALUE("R6.2.29")-DATEVALUE("February 28, 2024")',
    A8: "DATE(1900,1,1)",
    A9: "DAY(60)",
    A10: 'DATEVALUE("2024-02-29T23:30:00-09:00")-DATE(2024,2,29)',
  });
  const ui = await session(t);
  await ui.open("dates.xlsx", await w.xlsx.writeBuffer());
  await roundtrip(ui, {
    A1: 1,
    A2: "#VALUE!",
    A3: 1,
    A4: 60,
    A5: "#VALUE!",
    A6: 1,
    A7: 1,
    A8: 1,
    A9: 29,
    A10: 0,
  });
  const mac = book();
  mac.w.properties.date1904 = true;
  formulas(mac.s, { A1: 'DATEVALUE("1904-01-01")', A2: "DATE(2024,1,1)", A3: "A2+1" });
  mac.s.getCell("A3").numFmt = "yyyy-mm-dd";
  await ui.open("mac.xlsx", await mac.w.xlsx.writeBuffer());
  await roundtrip(ui, { A1: 0, A2: "43,830", A3: "2024-01-02" }, "dates");
});
test("External workbook cache, range and explicit local refresh preserve relationships and source formulas", async (t) => {
  const { w, s } = book();
  formulas(s, {
    A1: "'[1]Price List'!A1",
    A2: "SUM('[1]Price List'!A1:A2)",
    A3: "'[1]Price List'!A8",
    A4: '"[1]Missing!A1"',
    A5: "'[1]Price List'!A3",
    A6: "IFERROR('[1]Price List'!A3,55)",
  });
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const path = "xl/externalLinks/externalLink1.xml";
  const rpath = "xl/externalLinks/_rels/externalLink1.xml.rels";
  const b = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  async function replace(p, from, to) {
    b.file(p, (await b.file(p).async("text")).replace(from, to));
  }
  await replace(
    "xl/workbook.xml",
    "</sheets>",
    '</sheets><externalReferences><externalReference r:id="rExt"/></externalReferences>',
  );
  await replace(
    "xl/_rels/workbook.xml.rels",
    "</Relationships>",
    '<Relationship Id="rExt" Type="' +
      rel +
      '/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>',
  );
  await replace(
    "[Content_Types].xml",
    "</Types>",
    '<Override PartName="/' +
      path +
      '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>',
  );
  b.file(
    path,
    '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' +
      rel +
      '"><externalBook r:id="rId1"><sheetNames><sheetName val="Price List"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t="n"><v>4</v></cell></row><row r="2"><cell r="A2" t="n"><v>7</v></cell></row><row r="3"><cell r="A3" t="e"><v>#DIV/0!</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>',
  );
  b.file(
    rpath,
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' +
      rel +
      '/externalLinkPath" Target="file:///tmp/prices.xlsx" TargetMode="External"/></Relationships>',
  );
  const ui = await session(t);
  await ui.open("links.xlsx", await b.generateAsync({ type: "nodebuffer" }));
  const saved = await roundtrip(ui, {
    A1: 4,
    A2: 11,
    A3: "#REF!",
    A4: "[1]Missing!A1",
    A5: "#DIV/0!",
    A6: 55,
  });
  for (const p of [path, rpath])
    assert.equal(await saved.file(p).async("text"), await b.file(p).async("text"));
  const prices = new ExcelJS.Workbook();
  prices.addWorksheet("Price List").addRows([[9], [2], [{ error: "#N/A" }]]);
  const p = ui.p;
  await p.click('[data-ribbon-tab="data"]');
  await p.click('[data-ribbon-command="data-refresh-menu"]');
  await p.click('[data-data-menu-action="workbook-links"]');
  assert.equal(await p.locator("[data-workbook-link-list] option").count(), 5);
  const choose = p.waitForEvent("filechooser");
  await p.click('[data-data-dialog-action="workbook-link-update"]');
  await (
    await choose
  ).setFiles({
    name: "prices.xlsx",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer: await prices.xlsx.writeBuffer(),
  });
  const wait = (n) =>
    p.waitForFunction(
      (v) => document.querySelector('.sheet-cell[data-address="A1"] .cell-content')?.textContent === v,
      String(n),
    );
  await wait(9);
  await p.keyboard.press("Escape");
  await p.keyboard.press("Control+z");
  await wait(4);
  await p.keyboard.press("Control+y");
  await wait(9);
  await roundtrip(ui, { A1: 9, A2: 11, A3: "#REF!", A5: "#N/A", A6: 55 }, "external");
});
test("Token-aware name rewrites preserve quoted text, structured headings and external sheet names", () => {
  assert.equal(
    renameFormulaSheet("=SUM('North 1:South 2'!A1)+Sales!A2+\"Sales!A3\"", "North 1", "O'Brien"),
    "=SUM('O''Brien:South 2'!A1)+Sales!A2+\"Sales!A3\"",
  );
  assert.equal(
    renameFormulaSheet('=SUM(Sales:Q4!A2)+[1]Sales!A3+"Sales!A1"', "Sales", "North"),
    "=SUM('North:Q4'!A2)+[1]Sales!A3+\"Sales!A1\"",
  );
  assert.equal(exportSpillReferences('SUM(A1#)&"A1#"'), 'SUM(_xlfn.ANCHORARRAY(A1))&"A1#"');
  assert.deepEqual(parseCalendar("02/03/2024", "en-GB"), { year: 2024, month: 3, day: 2 });
  assert.deepEqual(parseCalendar("02/03/2024", "en-US"), { year: 2024, month: 2, day: 3 });
});
test("Nested FILTER / SORT / UNIQUE arrays and cell-driven SEQUENCE change shape together", async (t) => {
  const { w, s } = book();
  s.addRows([
    [3, 1],
    [9, 0],
    [3, 1],
    [5, 3],
  ]);
  formulas(s, {
    C1: "SORT(UNIQUE(FILTER(A1:A4,B1:B4>0)))",
    D1: "SUM(C1#)",
    E1: "SEQUENCE(B4)",
    F1: "SUM(E1#)",
    G1: "SUM(E1:E5)",
    H1: "ROWS(C1#)",
  });
  const ui = await session(t);
  await ui.open("resize.xlsx", await w.xlsx.writeBuffer());
  await check(ui, { C1: 3, C2: 5, D1: 8, E1: 1, E3: 3, F1: 6, G1: 6, H1: 2 });
  await ui.edit("B2", "1");
  await ui.edit("B4", "2");
  await roundtrip(ui, { C1: 3, C2: 5, C3: 9, D1: 17, E1: 1, E2: 2, E3: "", F1: 3, G1: 3, H1: 3 });
});
test("Visible pivot axes disambiguate multiple measures and totals independent of criteria order", () => {
  const layout = {
    rows: [0],
    columns: [1],
    values: [
      { op: "SUM", field: 2 },
      { op: "SUM", field: 3 },
    ],
    slicers: [],
    selections: {},
    totals: { right: true, bottom: true, subtotals: false },
  };
  const headers = ["Dept", "Year", "Sales", "Cost"],
    records = [
      ["A", 2024, 1, 2],
      ["B", 2025, 3, 4],
      ["A", 2025, 5, 6],
    ];
  const out = reportMatrix(layout, headers, records, (x) => x);
  const cells = (m) =>
    Object.fromEntries(m.flatMap((r, i) => r.map((raw, j) => [i + 1 + ":" + (j + 1), { raw }])));
  const table = {
    range: { left: 1, top: 1, right: out[0].length, bottom: out.length },
    pivotSource: { sheet: "Raw", range: { top: 1, left: 1 } },
    pivotLayout: layout,
  };
  const model = {
    sheets: [
      { name: "Raw", cells: cells([headers, ...records]) },
      { name: "Pivot", cells: cells(out), tables: [table] },
    ],
  };
  for (const [m, p, e] of [
    ["Sales", ["Year", 2025, "Dept", "A"], 5],
    ["Cost", ["Dept", "A"], 8],
    ["Sales", [], 9],
    ["Sales", ["Year", 2025], 8],
    ["Cost", ["Dept", "C"], "error"],
  ]) {
    assert.equal(pivotValue(model, "Pivot", 1, 1, m, p, "error"), e);
  }
});

test("Three-dimensional whole columns compose with spills and scalar iteration across saves", async (t) => {
  const ui = await session(t),
    { w, s } = book();
  for (const n of [1, 2, 3]) w.addWorksheet("Q " + n).getCell("A3").value = n;
  formulas(s, {
    A1: "SUM('Q 1:Q 3'!A:A)",
    B1: 'IF(C1=1,"ready","wait")',
    C1: 'IF(B1="ready",1,1)',
    D1: "MAP(SEQUENCE(2),LAMBDA(x,x*A1))",
  });
  await ui.open(
    "span.xlsx",
    await patch(w, (x) =>
      x.replace("<calcPr ", '<calcPr iterate="1" iterateCount="40" iterateDelta="0.001" '),
    ),
  );
  await roundtrip(ui, { A1: 6, B1: "ready", C1: 1, D1: 6, D2: 12 }, "span");
});
