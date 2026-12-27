import { test } from "node:test";
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { session } from "./helpers/excel-session.mjs";
import { verifyExportedStyles } from "../../src/modules/workbook/excel-style-audit.js";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import ExcelJS from "exceljs";
import * as XLSX from "@e965/xlsx";

async function emit(name, bytes) {
  if (process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/semantic-" + name + ".xlsx", bytes);
}
const fixture = (name) => readFile(new URL("./fixtures/excel-compat/" + name, import.meta.url));
const expected = JSON.parse(await fixture("expected.json"));
const xml = async (z, path) =>
  new JSDOM(await z.file(path).async("string"), { contentType: "text/xml" }).window.document;
const cells = async (bytes) => xml(await JSZip.loadAsync(bytes), "xl/worksheets/sheet1.xml");
const cell = (sheet, a) => sheet.querySelector('c[r="' + a + '"]');
const edits = { verified: ["A1", "Plum"], wildcard: ["A1", "Plum"], operators: ["B2", "27"] };
assert.equal(
  Object.entries(expected).reduce(
    (n, [name, rows]) => n + Object.keys(rows).length * (edits[name] ? 2 : 1),
    0,
  ),
  156,
);

for (const [name, cases] of Object.entries(expected))
  test("Excel semantics across edits, typed caches and archived exports: " + name, async (t) => {
    const { p, open, edit, save, errors, prompts } = await session(t);
    const failures = [];
    const screen = () =>
      p.evaluate(
        (addrs) =>
          addrs.map(
            (a) => document.querySelector('.sheet-cell[data-address="' + a + '"] .cell-content')?.textContent,
          ),
        Object.keys(cases),
      );
    const load = async (file) => open(file, await fixture(file));
    await load(name + ".xlsx");
    for (let phase = 0; phase <= (edits[name] ? 1 : 0); phase++) {
      if (phase) await edit(...edits[name]);
      const first = await screen(),
        bytes = await save(),
        sheet = await cells(bytes);
      await emit(name + "-" + phase, bytes);
      await open("roundtrip-" + name + phase + ".xlsx", bytes);
      const second = await screen();
      await load(name + "-" + phase + ".xlsx");
      const legacy = await screen();
      for (const [i, [a, [formula, before, after = before]]] of Object.entries(cases).entries()) {
        const want = phase ? after : before,
          c = cell(sheet, a);
        const type = c?.getAttribute("t") || "n",
          value = c?.querySelector("v")?.textContent;
        const kind =
          typeof want === "number"
            ? "n"
            : typeof want === "boolean"
              ? "b"
              : want.startsWith("#")
                ? "e"
                : "str";
        const visible = [first[i], second[i], legacy[i]];
        const correct = visible.every((v) =>
          kind === "n"
            ? v?.length && Number(v.replaceAll(",", "")) === want
            : v === (kind === "b" ? String(want).toUpperCase() : want),
        );
        const cached =
          value != null &&
          type === kind &&
          (kind === "n" ? +value === want : kind === "b" ? String(+want) === value : want === value);
        if (!correct || !cached || c?.querySelector("f")?.textContent !== formula)
          failures.push([a, phase, formula, want, visible, type, value]);
      }
      if (!phase && edits[name]) await open("current-" + name + ".xlsx", bytes);
    }
    assert.deepEqual({ failures, errors, prompts }, { failures: [], errors: [], prompts: [] });
  });

function sheetStyle(sheet, styles) {
  const xf = (n) =>
    styles.querySelector("cellXfs").children[Number(n?.getAttribute("s") || n?.getAttribute("style") || 0)];
  const format = (a, type) =>
    styles.querySelector(type + "s").children[+xf(cell(sheet, a)).getAttribute(type + "Id")];
  return { xf, format };
}
test("Retain original unedited worksheet properties even after an unrelated edit", async (t) => {
  const { open, edit, save, prompts, errors } = await session(t);
  await open("checked0.xlsx", await fixture("checked0.xlsx"));
  for (let i = 1; i <= 2; i++) {
    if (i === 2) await edit("C2", "37");
    const bytes = await save(),
      z = await JSZip.loadAsync(bytes),
      sheet = await cells(bytes);
    const { format } = sheetStyle(sheet, await xml(z, "xl/styles.xml"));
    const border = format("A4", "border"),
      fill = format("C3", "fill");
    assert.equal(border.getAttribute("diagonalUp"), "1");
    assert.equal(border.getAttribute("diagonalDown"), "1");
    assert.equal(border.querySelector("diagonal")?.getAttribute("style"), "dotted");
    assert.equal(border.querySelector("diagonal color")?.getAttribute("rgb"), "FF0055DD");
    assert.equal(fill.querySelector("gradientFill")?.getAttribute("degree"), "30");
    assert.deepEqual(
      Array.from(fill.querySelectorAll("stop color"), (e) => e.getAttribute("rgb")),
      ["FF123456", "FFABCDEF"],
    );
    assert.equal(sheet.querySelector("hyperlink")?.getAttribute("tooltip"), "test tooltip");
    assert.equal(sheet.querySelector("sheetFormatPr")?.getAttribute("zeroHeight"), "1");
    assert.equal(cell(sheet, "C2").querySelector("v").textContent, i === 1 ? "60" : "37");
    const lost = await cells(await fixture("checked" + i + ".xlsx"));
    assert.equal(lost.querySelector("sheetFormatPr").hasAttribute("zeroHeight"), false);
    await emit("checked-" + i, bytes);
    await open("styles" + i + ".xlsx", bytes);
  }
  assert.deepEqual([...prompts, ...errors], []);
});
test("Protected formulas are hidden and sparse rows and columns inherit unlocks and number formats", async (t) => {
  const { open, p, edit, save, errors, prompts } = await session(t);
  await open("rights0.xlsx", await fixture("rights0.xlsx"));
  for (let phase = 1; phase <= 2; phase++) {
    for (const [a, text] of [
      ["B2", "=A2*17"],
      ["B1", ""],
    ]) {
      await p
        .locator('.sheet-cell[data-address="' + a + '"]')
        .first()
        .click();
      assert.equal(await p.inputValue("#formulaInput"), text);
    }
    for (const a of ["D4", "C50", "C2", "B1", "B3"]) await edit(a, String(64 + phase));
    const bytes = await save(),
      sheet = await cells(bytes),
      z = await JSZip.loadAsync(bytes),
      styles = await xml(z, "xl/styles.xml");
    const { xf } = sheetStyle(sheet, styles);
    const unlocked = (n) => assert.equal(xf(n).querySelector("protection")?.getAttribute("locked"), "0");
    const col = Array.from(sheet.querySelectorAll("col")).find(
      (c) => +c.getAttribute("min") <= 3 && +c.getAttribute("max") >= 3,
    );
    unlocked(col);
    unlocked(sheet.querySelector('row[r="4"]'));
    assert.equal(xf(col).getAttribute("numFmtId"), "10");
    for (const a of ["D4", "C50", "C2", "B3"]) {
      const n = cell(sheet, a);
      const rate = a === "C2" || a === "C50";
      if (rate) assert.equal(xf(n).getAttribute("numFmtId"), "10");
      assert.equal(n?.querySelector("v")?.textContent, String((64 + phase) / (rate ? 100 : 1)), a);
      unlocked(n);
    }
    assert.equal(xf(cell(sheet, "C50")).getAttribute("numFmtId"), "10");
    assert.equal(cell(sheet, "B1").querySelector("f").textContent, "A1*17");
    assert.equal(xf(cell(sheet, "B1")).querySelector("protection").getAttribute("hidden"), "1");
    const old = await cells(await fixture("rights" + phase + ".xlsx"));
    assert.equal(cell(old, "C50"), null);
    await emit("rights-" + phase, bytes);
    await open("reprotected" + phase + ".xlsx", bytes);
    if (phase === 1) await open("permissions.html", await save("html"));
  }
  assert.deepEqual([...errors, ...prompts], []);
});
test("Binary conversion never silently flattens dependent formula cells", async (t) => {
  const { open, edit, save, prompts, grid, errors } = await session(t);
  const original = await fixture("cache0.xlsb"),
    archived = await fixture("cache1.xlsb");
  const parse = (bytes) => XLSX.read(bytes, { type: "buffer", cellFormula: true }).Sheets.Sales.A2;
  assert.equal(parse(original).f, "$A$1");
  assert.equal(parse(archived).f, undefined);
  await open("cache0.xlsb", original);
  await edit("A1", "19");
  assert.equal(await grid("A2"), "19");
  const out = await save("xlsb");
  if (!parse(out).f) assert.ok(prompts.some((s) => s.includes("XLSB")));
  else assert.equal(parse(out).f, parse(original).f);
  assert.equal(parse(out).v, 19);
  assert.deepEqual(errors, []);
});

test("Style audit compares resolved properties, detects independent losses, ignores renumbering", async () => {
  const bytes = await fixture("checked0.xlsx"),
    z = await JSZip.loadAsync(bytes);
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(bytes);
  const s = book.worksheets[0];
  const model = {
    sheets: [
      {
        name: "Audit",
        excelMetadata: { sheetFormatPr: { zeroHeight: "1" } },
        cells: {
          x: { row: 4, col: 1, excelDecoration: { diagonal: s.getCell("A4").border.diagonal } },
          y: { row: 3, col: 3, excelDecoration: { fill: s.getCell("C3").fill, background: "" } },
          z: {
            row: 1,
            col: 2,
            hyperlink: "target",
            excelLink: { target: "target", tooltip: "test tooltip" },
          },
          t: { row: 2, col: 1, protection: { locked: false, hidden: true } },
        },
      },
    ],
  };
  const parse = (text) => new JSDOM(text, { contentType: "text/xml" }).window.document.documentElement;
  const verify = async () => {
    const problems = [];
    await verifyExportedStyles(
      z,
      model,
      (code, where) => problems.push([code, where]),
      (i) => String.fromCharCode(64 + i),
      {},
      parse,
    );
    return problems;
  };
  assert.deepEqual(await verify(), []);
  const stylePath = "xl/styles.xml",
    tab = "xl/worksheets/sheet1.xml";
  const styles = await xml(z, stylePath);
  const borders = styles.querySelector("borders");
  borders.appendChild(borders.children[1].cloneNode(true));
  borders.setAttribute("count", borders.children.length);
  for (const xf of styles.querySelectorAll('cellXfs xf[borderId="1"]'))
    xf.setAttribute("borderId", String(borders.children.length - 1));
  z.file(stylePath, styles.documentElement.outerHTML);
  assert.deepEqual(await verify(), []);
  for (const border of borders.children) border.removeAttribute("diagonalUp");
  styles.querySelector("gradientFill stop color").setAttribute("rgb", "FFFFFFFF");
  styles.querySelector('protection[locked="0"]').removeAttribute("hidden");
  z.file(stylePath, styles.documentElement.outerHTML);
  z.file(
    tab,
    (await z.file(tab).async("string")).replace('tooltip="test tooltip"', "").replace('zeroHeight="1"', ""),
  );
  assert.deepEqual(
    (await verify()).sort(),
    ["A2 / protection", "A4 / diagonal", "B1 / tooltip", "C3 / fill", "sheet / zeroHeight"]
      .map((k) => ["loss", "Audit!" + k])
      .sort(),
  );
});
test("Post-serialization loss warns before download, cancellation keeps the original workbook", async (t) => {
  const { open, p, prompts, downloads, save, errors } = await session(t);
  await open("checked0.xlsx", await fixture("checked0.xlsx"));
  await p.evaluate(() => {
    const serializer = XMLSerializer.prototype.serializeToString;
    window.undoFault = () => (XMLSerializer.prototype.serializeToString = serializer);
    XMLSerializer.prototype.serializeToString = function (node) {
      const text = serializer.call(this, node);
      return node.localName === "worksheet" ? text.replace('tooltip="test tooltip"', "") : text;
    };
  });
  await save("xlsx", false);
  assert.match(prompts.at(-1), /Sales!B1.*tooltip/);
  assert.equal(downloads.length, 0);
  await p.evaluate(() => window.undoFault());
  const sheet = await cells(await save());
  assert.equal(sheet.querySelector("hyperlink").getAttribute("tooltip"), "test tooltip");
  assert.equal(prompts.length, 1);
  assert.deepEqual(errors, []);
});
test("Protected sheet formula view and clipboard hide the expression without rewriting it", async (t) => {
  const { open, p, grid, save, errors } = await session(t);
  await open("rights0.xlsx", await fixture("rights0.xlsx"));
  await p.click('[data-ribbon-tab="formula"]');
  const toggle = '[data-ribbon-command="formula-show-formulas"]';
  await p.click(toggle);
  assert.equal(await grid("B1"), "51");
  assert.equal(await grid("B2"), "=A2*17");
  await p.click(toggle);
  await p.click('.sheet-cell[data-address="B1"]');
  const contents = await p.evaluate(() => {
    const data = new DataTransfer();
    document.dispatchEvent(
      new ClipboardEvent("copy", { clipboardData: data, bubbles: true, cancelable: true }),
    );
    return data.types.map((t) => data.getData(t));
  });
  assert.ok(contents.some((s) => s.includes("51")));
  assert.ok(contents.every((s) => !s.includes("A1*17")));
  const sheet = await cells(await save());
  assert.equal(cell(sheet, "B1").querySelector("f").textContent, "A1*17");
  assert.deepEqual(errors, []);
});

test("Mixed expression errors, predicates, literal patterns, unions and intersections remain independent", async (t) => {
  const { open, save, errors, prompts, grid } = await session(t);
  const book = new ExcelJS.Workbook(),
    ws = book.addWorksheet("Sales");
  ws.addRows([
    [1, 10],
    [2, 20],
    [3, 30],
    [null, 40],
    [0, 50],
    [false, 60],
    [true, 70],
  ]);
  const cases = {
    D1: ["IFS(FALSE,NA(),TRUE,42)", 42],
    D2: ["IFS(1/0,3,TRUE,42)", "#DIV/0!"],
    D3: ["IFS(TRUE,NA(),TRUE,42)", "#N/A"],
    D4: ["IFS(FALSE,1,FALSE,2)", "#N/A"],
    D5: ["IFERROR(IFS(TRUE,9,1/0,20),0)", 9],
    D6: ["COUNTIFS(A1:A7,A4)", 1],
    D13: ["COUNTIF(A1:A7,FALSE)", 1],
    D14: ["SUMIF(A1:A7,1,B1:B7)", 10],
    D7: ['SUMIFS(B1:B5,A1:A5,"")', 40],
    D8: ["SUMIFS(B1:B7,A1:A7,A4)", 50],
    D9: ["SUM(IFS(A1:A3>1,A1:A3,TRUE,0))", 5],
    D10: ['"A1:A3 B2:C3"', "A1:A3 B2:C3"],
    D11: ["SUM((A1:A2,B2:B3),5)", 58],
    D12: ["SUM($A$1:$B$2 A2:B3)", 22],
    E1: ["IFERROR(0^0,15)", 15],
    E2: ["POWER(2,0)", 1],
    E3: ["0^2", 0],
    E4: ["0^-2", "#DIV/0!"],
    E5: ["POWER(-2,3)", -8],
    E6: ["(-2)^0.5", "#NUM!"],
    E7: ["FORMULATEXT(D1)", "#N/A"],
    E8: ["IFERROR(D2,64)", 64],
    E9: ["MOD(-5,3)", 1],
    E10: ["SUM((A1:A2,B2:B3))", 53],
    E11: ["TRUNC(-2.78,1)", -2.7],
  };
  for (const [a, [formula]] of Object.entries(cases)) ws.getCell(a).value = { formula };
  ws.getCell("D1").protection = { hidden: true, locked: true };
  await ws.protect("test", { spinCount: 7 });
  await open("mixed.xlsx", await book.xlsx.writeBuffer());
  const sheet = await cells(await save());
  for (const [a, [formula, want]] of Object.entries(cases)) {
    assert.equal(await grid(a), String(want), formula);
    assert.equal(cell(sheet, a)?.querySelector("v")?.textContent, String(want), formula);
  }
  assert.deepEqual([...prompts, ...errors], []);
});

test("An explicit blank keeps its own alignment and General format after paste, undo and redo", async (t) => {
  const { p, context, open, save, prompts, errors } = await session(t);
  const book = new ExcelJS.Workbook();
  const ws = book.addWorksheet("Sales");
  ws.getColumn("B").alignment = { wrapText: true };
  ws.getColumn("B").numFmt = "0.00%";
  ws.getCell("B2").style = { alignment: { horizontal: "center" } };
  ws.getCell("B4").value = "anchor";
  await open("style-priority.xlsx", await book.xlsx.writeBuffer());
  await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  const label = p.locator("#selectedCellLabel");
  await label.click();
  await label.fill("B2");
  await label.press("Enter");
  await p.waitForFunction(() => document.querySelector("#selectedCellLabel")?.textContent === "B2");
  await p.evaluate(() => navigator.clipboard.writeText("17\t18\n19\t20"));
  const wait = (set) =>
    p.waitForFunction(
      (filled) =>
        (document.querySelector('.sheet-cell[data-address="B2"] .cell-content')?.textContent === "17") ===
        filled,
      set,
    );
  const verify = async () => {
    await wait(true);
    const wrap = (a) =>
      p
        .locator('.sheet-cell[data-address="' + a + '"]')
        .first()
        .evaluate((el) => getComputedStyle(el).whiteSpace === "pre-wrap");
    assert.equal(await wrap("B2"), false);
    assert.equal(await wrap("B3"), true);
    assert.equal(await p.locator('.sheet-cell[data-address="B3"] .cell-content').textContent(), "19.00%");
  };
  await p.keyboard.press("ControlOrMeta+V");
  await verify();
  await p.keyboard.press("Control+Z");
  await wait(false);
  await p.keyboard.press("Control+Y");
  await verify();
  const bytes = await save();
  const sheet = await cells(bytes);
  const { xf } = sheetStyle(sheet, await xml(await JSZip.loadAsync(bytes), "xl/styles.xml"));
  assert.equal(+xf(cell(sheet, "B2")).getAttribute("numFmtId"), 0);
  assert.equal(+xf(cell(sheet, "B3")).getAttribute("numFmtId"), 10);
  assert.equal(cell(sheet, "B2").querySelector("v").textContent, "17");
  assert.equal(cell(sheet, "B3").querySelector("v").textContent, "0.19");
  await open("style-priority-again.xlsx", bytes);
  await verify();
  assert.deepEqual([...prompts, ...errors], []);
});
