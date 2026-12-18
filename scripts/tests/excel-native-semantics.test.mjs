import test from "node:test";
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { JSDOM } from "jsdom";
import JSZip from "jszip";
import {
  nativePropertyReader,
  restoreNativeProperties,
  verifyNativeProperties,
} from "../../src/modules/workbook/excel-native-properties.js";
import ExcelJS from "exceljs";
import * as XLSX from "@e965/xlsx";
import { session } from "./helpers/excel-session.mjs";

const fixture = (name) => readFile(new URL("./fixtures/excel-b9ccba3/" + name, import.meta.url));
const expected = JSON.parse(await fixture("expected.json"));
const changes = {
  verify: ["A2", "20"],
  dates: ["A1", "2958466"],
  datesMac: ["A1", "2957004"],
  money: ["A1", "6"],
  decision: ["A1", "2"],
};
const sheetPath = "xl/worksheets/sheet1.xml";
const xml = async (z, path) =>
  new JSDOM(await z.file(path).async("string"), { contentType: "text/xml" }).window.document;
const readSheet = async (bytes) => xml(await JSZip.loadAsync(bytes), sheetPath);
const find = (sheet, addr) => sheet.querySelector('c[r="' + addr + '"]');
async function emit(name, bytes) {
  if (process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(process.env.CWS_NATIVE_FIXTURE_DIR + "/native-" + name + ".xlsx", bytes);
}

const count = Object.values(expected).flatMap((group) => Object.values(group));
assert.equal(count.length, 318);
assert.equal(
  count.reduce((n, row) => n + row.length - 1, 0),
  396,
);

function matches(number, target, formula) {
  if (typeof target !== "number") return number === target;
  if (!Number.isFinite(number)) return false;
  // RATE is an iterative solver. Check its residual separately from exact zeros.
  if (formula.startsWith("RATE(")) return Math.abs(number - target) < 1e-9;
  return target === 0 ? number === 0 : Math.abs(number - target) <= Math.abs(target) * 1e-12;
}
function onScreen(text, want, formula) {
  if (typeof want === "number") return !!text && matches(Number(text.replaceAll(",", "")), want, formula);
  return text === (typeof want === "boolean" ? String(want).toUpperCase() : want);
}
for (const [name, cases] of Object.entries(expected))
  test("Native calculations and persisted values / " + name, async (t) => {
    const { open, edit, save, p, errors, prompts } = await session(t);
    const grid = () =>
      p.evaluate(
        (keys) =>
          keys.map(
            (a) => document.querySelector('.sheet-cell[data-address="' + a + '"] .cell-content')?.textContent,
          ),
        Object.keys(cases),
      );
    const failures = [];
    await open(name + ".xlsx", await fixture(name + ".xlsx"));
    for (let phase = 0; phase <= (changes[name] ? 1 : 0); phase++) {
      if (phase) await edit(...changes[name]);
      const label = name + "-" + phase;
      const initial = await grid(),
        file = await save(),
        doc = await readSheet(file);
      await emit(label, file);
      await open("result-" + label + ".xlsx", file);
      const reopened = await grid();
      // The archived bad exports can contain stale typed values or omitted caches.
      await open("legacy-" + label + ".xlsx", await fixture(label + ".xlsx"));
      const old = await grid();
      for (const [i, [a, [formula, ...answers]]] of Object.entries(cases).entries()) {
        const want = answers[phase];
        assert.notEqual(want, undefined);
        const c = find(doc, a),
          v = c?.querySelector("v")?.textContent,
          type = c?.getAttribute("t") || "n";
        const kind =
          typeof want === "number"
            ? "n"
            : typeof want === "boolean"
              ? "b"
              : want.startsWith("#")
                ? "e"
                : "str";
        const got = type === "n" && v != null ? Number(v) : type === "b" ? v === "1" : v;
        const shown = [initial[i], reopened[i], old[i]];
        if (
          type !== kind ||
          v == null ||
          !matches(got, want, formula) ||
          !shown.every((s) => onScreen(s, want, formula)) ||
          c?.querySelector("f")?.textContent !== formula
        )
          failures.push([phase, a, formula, want, got, type, shown, c?.querySelector("f")?.textContent]);
      }
    }
    assert.equal(failures.length, 0, JSON.stringify(failures));
    assert.deepEqual([...errors, ...prompts], []);
  });

async function resolved(bytes) {
  const zip = await JSZip.loadAsync(bytes),
    sheet = await xml(zip, sheetPath),
    styles = await xml(zip, "xl/styles.xml");
  const xf = (a) => styles.querySelector("cellXfs").children[+find(sheet, a)?.getAttribute("s") || 0];
  const part = (a, k) => styles.querySelector(k + "s").children[+xf(a).getAttribute(k + "Id")];
  return {
    sheet,
    styles,
    xf,
    font: (a) => part(a, "font"),
    border: (a) => part(a, "border"),
    align: (a) => xf(a).querySelector("alignment"),
  };
}
async function assertOriginal(bytes) {
  const { sheet, xf, font, border, align } = await resolved(bytes);
  for (const field of ["strike", "shadow", "outline"]) assert.ok(font("A1").querySelector(field), field);
  assert.equal(font("B1").querySelector("vertAlign")?.getAttribute("val"), "superscript");
  assert.equal(font("A3").querySelector("u")?.getAttribute("val"), "doubleAccounting");
  assert.equal(xf("A2").getAttribute("quotePrefix"), "1");
  assert.equal(align("C1").getAttribute("vertical"), "justify");
  assert.equal(align("C1").getAttribute("horizontal"), "distributed");
  assert.equal(align("C1").getAttribute("justifyLastLine"), "1");
  assert.equal(align("C1").getAttribute("readingOrder"), "2");
  assert.equal(border("B3").querySelector("top").getAttribute("style"), "mediumDashDot");
  assert.equal(border("B3").querySelector("bottom").getAttribute("style"), "dashDotDot");
  assert.equal(border("B3").querySelector("bottom color").getAttribute("rgb"), "FF012345");
  assert.equal(sheet.querySelector('row[r="2"]').getAttribute("ph"), "1");
  assert.equal(sheet.querySelector('row[r="3"]').getAttribute("thickBot"), "1");
  return sheet;
}
test("Source style properties survive direct export and an unrelated edit through HTML", async (t) => {
  const { open, p, edit, save, errors, prompts } = await session(t);
  const original = await fixture("props0.xlsx");
  await assertOriginal(original);
  await open("props0.xlsx", original);
  const line = await p
    .locator('[data-address="A1"].sheet-cell')
    .first()
    .evaluate((e) => getComputedStyle(e).textDecorationLine);
  assert.match(line, /line-through/);
  for (const i of [1, 2]) {
    if (i === 2) {
      await open("styles.html", await save("html"));
      await edit("D5", "15");
    }
    const bytes = await save();
    assert.deepEqual(prompts, []);
    const sheet = await assertOriginal(bytes);
    if (i === 2) assert.equal(find(sheet, "D5").querySelector("v").textContent, "15");
    const prior = await resolved(await fixture("props" + i + ".xlsx"));
    assert.equal(prior.xf("A2").hasAttribute("quotePrefix"), false);
    await emit("props" + i, bytes);
    await open("roundtrip" + i + ".xlsx", bytes);
  }
  assert.deepEqual(errors, []);
});
test("A post-serialization loss of a source-only property blocks download until confirmed", async (t) => {
  const { open, p, save, errors, prompts, downloads } = await session(t);
  await open("properties.xlsx", await fixture("props0.xlsx"));
  await p.evaluate(() => {
    const original = XMLSerializer.prototype.serializeToString;
    window.restoreSerializer = () => (XMLSerializer.prototype.serializeToString = original);
    XMLSerializer.prototype.serializeToString = function (node) {
      const xml = original.call(this, node);
      return node.localName === "styleSheet"
        ? xml.replaceAll('quotePrefix="1"', "").replaceAll('justifyLastLine="1"', "")
        : xml;
    };
  });
  await save("xlsx", false);
  assert.match(prompts.at(-1), /Sales!A2.*quotePrefix/);
  assert.match(prompts.at(-1), /Sales!C1.*justifyLastLine/);
  assert.equal(downloads.length, 0);
  await p.evaluate(() => window.restoreSerializer());
  await assertOriginal(await save());
  assert.equal(prompts.length, 1);
  assert.deepEqual(errors, []);
});
test("Editing font and alignment overrides only the changed properties and does not affect a shared style", async (t) => {
  const { open, p, save, errors, prompts } = await session(t);
  const book = new ExcelJS.Workbook(),
    ws = book.addWorksheet("Sales");
  ws.addRows([["A", "B"]]);
  for (const k of ["A1", "B1"]) {
    ws.getCell(k).alignment = { vertical: "distributed", wrapText: true };
    ws.getCell(k).font = { outline: true, underline: "doubleAccounting", vertAlign: "subscript" };
  }
  await open("shared.xlsx", await book.xlsx.writeBuffer());
  await p.click('.sheet-cell[data-address="A1"]');
  await p.click('[data-ribbon-command="bold"]');
  await p.click("[data-ribbon-underline-apply]");
  await p.click('[data-ribbon-command="valign-top"]');
  const { font, align } = await resolved(await save());
  assert.ok(font("A1").querySelector("b"));
  assert.ok(!font("B1").querySelector("b"));
  assert.notEqual(font("A1").querySelector("u")?.getAttribute("val"), "doubleAccounting");
  assert.equal(font("B1").querySelector("u")?.getAttribute("val"), "doubleAccounting");
  for (const a of ["A1", "B1"]) {
    assert.ok(font(a).querySelector("outline"));
    assert.equal(font(a).querySelector("vertAlign").getAttribute("val"), "subscript");
    assert.equal(align(a).getAttribute("vertical"), a === "A1" ? "top" : "distributed");
  }
  assert.deepEqual([...errors, ...prompts], []);
});
test("Guarded formulas, sparse permission defaults and explicit overrides survive both saved formats", async (t) => {
  const { open, edit, save, p, errors, prompts } = await session(t);
  await open("guard0.xlsx", await fixture("guard0.xlsx"));
  for (const phase of [1, 2]) {
    if (phase === 2) await open("guard.html", await save("html"));
    for (const a of ["B1", "B2", "C4"]) {
      await p
        .locator('.sheet-cell[data-address="' + a + '"]')
        .first()
        .click();
      assert.equal(await p.inputValue("#formulaInput"), "");
    }
    for (const a of ["A1", "C1", "C2", "C3", "C4", "C22"]) await edit(a, String(69 + phase));
    const bytes = await save(),
      sheet = await readSheet(bytes),
      prior = await readSheet(await fixture("guard" + phase + ".xlsx"));
    for (const a of ["A1", "C1", "C2", "C3", "C4", "C22", "B1", "B2"]) {
      const content = (c) => c.querySelector("f")?.textContent ?? c.querySelector("v")?.textContent;
      assert.equal(content(find(sheet, a)), content(find(prior, a)), a);
    }
    for (const a of ["F1", "F2", "F3"]) assert.equal(find(sheet, a).querySelector("v")?.textContent, "#N/A");
    await emit("guard" + phase, bytes);
    await open("guarded" + phase + ".xlsx", bytes);
  }
  assert.deepEqual([...errors, ...prompts], []);
});
test("XLSB dependent values stay live before conversion and declining a lossy save makes no download", async (t) => {
  const { open, edit, grid, save, prompts, downloads, errors } = await session(t);
  const original = await fixture("binary.xlsb"),
    archived = await fixture("binary-0.xlsb");
  const parse = (b) => XLSX.read(b, { type: "buffer", cellFormula: true }).Sheets.Sales.A2;
  assert.equal(parse(original).f, "$A$1");
  assert.equal(parse(archived).v, 19);
  await open("binary.xlsb", original);
  await edit("A1", "19");
  assert.equal(await grid("A2"), "19");
  await save("xlsb", false);
  assert.match(prompts.at(-1), /XLSB/);
  assert.equal(downloads.length, 0);
  await edit("A1", "23");
  assert.equal(await grid("A2"), "23");
  assert.deepEqual(errors, []);
});

test("Explicit format clearing removes source-only font properties and undo restores them", async (t) => {
  const { open, p, save, prompts, errors } = await session(t);
  await open("clear.xlsx", await fixture("props0.xlsx"));
  await p.click('.sheet-cell[data-address="A1"]');
  await p.click('[data-ribbon-command="clear-menu"]');
  await p.click('[data-home-clear-action="formats"]');
  const cleared = await resolved(await save());
  assert.ok(!cleared.font("A1").querySelector("strike,outline,shadow"));
  assert.ok(cleared.font("B1").querySelector("vertAlign"));
  await p.keyboard.press("Control+Z");
  await assertOriginal(await save());
  assert.deepEqual([...errors, ...prompts], []);
});
test("Dates on the last day, escaped local qualifiers and lazy choices retain their distinct values", async (t) => {
  const { open, save, prompts, errors } = await session(t);
  for (const mac of [false, true]) {
    const book = new ExcelJS.Workbook();
    book.properties.date1904 = mac;
    const ws = book.addWorksheet("O'Brien"),
      peer = book.addWorksheet("OBrien");
    ws.addRows([
      [1, 4],
      [2, 5],
      [3, 6],
    ]);
    peer.addRows([
      [10, 40],
      [20, 50],
      [30, 60],
    ]);
    const max = mac ? 2957003 : 2958465;
    const cases = {
      D1: ["SUM('O''Brien'!A1:A3 A2:B3)", 5],
      D2: ["SUM('O''Brien'!A1:A3 OBrien!A2:B3)", "#NULL!"],
      D3: ["SUM('OBrien'!A1:A3 OBrien!A2:B3)", 50],
      D4: ["SUM('O''BRIEN'!A1:A3 A2:B3)", 5],
      D5: ["SUM(A1:A3 (A2:B3))", 5],
      D6: ["IFERROR(SUM(A1:A2 C1:C2),-4)", -4],
      D7: ["SUM(A:A 2:2)", 2],
      D8: ['"A1:A3 B1:B3"', "A1:A3 B1:B3"],
      E1: ["YEAR(" + (max + 0.5) + ")", 9999],
      E2: ["EOMONTH(" + max + ",1)", "#NUM!"],
      E3: ["EDATE(" + max + ",1)", "#NUM!"],
      E4: ["IFERROR(WEEKDAY(" + (max + 1) + "),-1)", -1],
      E5: ["WORKDAY(" + max + ",1)", "#NUM!"],
      E6: ["YEAR(0)", mac ? 1904 : 1900],
      E7: ["DAY(0)", mac ? 1 : 0],
      E8: ["IFERROR(YEAR(-1),-1)", -1],
      F1: ['_xlfn.SWITCH("001","1",1,"001",3,0)', 3],
      F2: ["_xlfn.SWITCH(2,1,NA(),2,80,1/0)", 80],
      F3: ["_xlfn.SWITCH(2,1,5,1/0,2,99)", "#DIV/0!"],
      F4: ["_xlfn.SWITCH(1,1,6,NA(),0,3)", 6],
      F5: ["_xlfn.SWITCH(TRUE,1,0,TRUE,5,2)", 5],
      F6: ["MROUND(5,-1)", "#NUM!"],
      F7: ["SUMPRODUCT(_xlfn.SWITCH(A1:A3,1,10,2,20,30))", 60],
      F8: ["_xlfn.SWITCH(NA(),1,10,20)", "#N/A"],
    };
    for (const [a, [formula]] of Object.entries(cases)) ws.getCell(a).value = { formula };
    await open("boundaries-" + mac + ".xlsx", await book.xlsx.writeBuffer(), ws.name);
    const file = await save(),
      sheet = await readSheet(file);
    const problems = [];
    for (const [a, [formula, want]] of Object.entries(cases)) {
      const cell = find(sheet, a),
        value = cell?.querySelector("v")?.textContent;
      if (value !== String(want) || cell?.querySelector("f")?.textContent !== formula)
        problems.push([mac, a, formula, want, value]);
    }
    assert.deepEqual(problems, []);
  }
  assert.deepEqual([...errors, ...prompts], []);
});

test("Native loss checks resolve shared style IDs and detect independent row, font and border changes", async () => {
  const z = await JSZip.loadAsync(await fixture("props0.xlsx"));
  const path = "xl/styles.xml";
  const parse = (text) => new JSDOM(text, { contentType: "text/xml" }).window.document.documentElement;
  const s = parse(await z.file(path).async("string"));
  const sheet = { name: "Sales", cells: {}, rows: [{}, {}, {}], columns: [{}, {}, {}] };
  nativePropertyReader(s, (a) => ({ row: Number(a.slice(1)), col: a.charCodeAt(0) - 64 }))(
    sheet,
    await z.file(sheetPath).async("string"),
  );
  for (const c of Object.values(sheet.cells)) {
    assert.equal(c.css, undefined);
    assert.equal(c.borders, undefined);
  }
  const plans = await restoreNativeProperties(z, { sheets: [sheet] }, s, (n) => String.fromCharCode(n + 64));
  const check = async () => {
    const lost = [];
    z.file(path, s.outerHTML);
    await verifyNativeProperties(z, plans, (type, location) => lost.push([type, location]), parse);
    return lost.sort();
  };
  const fonts = s.querySelector("fonts");
  const source = await xml(z, sheetPath);
  const xf = s.querySelector("cellXfs").children[+find(source, "A1").getAttribute("s")];
  const position = +xf.getAttribute("fontId");
  const copy = fonts.children[position].cloneNode(true);
  fonts.appendChild(copy);
  fonts.setAttribute("count", String(fonts.children.length));
  for (const xf of s.querySelectorAll('cellXfs xf[fontId="' + position + '"]'))
    xf.setAttribute("fontId", String(fonts.children.length - 1));
  assert.deepEqual(await check(), []);
  copy.querySelector("shadow").remove();
  s.querySelector('borders bottom[style="dashDotDot"]').setAttribute("style", "dashed");
  z.file(sheetPath, (await z.file(sheetPath).async("string")).replace('thickBot="1"', ""));
  assert.deepEqual(await check(), [
    ["loss", "Sales!A1 / shadow"],
    ["loss", "Sales!B3 / bottom"],
    ["loss", "Sales!row 3 / thickBot"],
  ]);
});

test("Blank input cells retain a native quote prefix without empty CSS and border records", async (t) => {
  const { open, save, prompts, errors } = await session(t);
  const zip = await JSZip.loadAsync(await fixture("props0.xlsx"));
  const styles = await xml(zip, "xl/styles.xml");
  const xfs = styles.querySelector("cellXfs");
  const next = xfs.children[0].cloneNode(true),
    id = xfs.children.length;
  next.setAttribute("quotePrefix", "1");
  xfs.appendChild(next);
  xfs.setAttribute("count", String(id + 1));
  zip.file("xl/styles.xml", styles.documentElement.outerHTML);
  const src = await xml(zip, sheetPath);
  for (const addr of ["D2", "E2"]) {
    const c = src.createElementNS(src.documentElement.namespaceURI, "c");
    c.setAttribute("r", addr);
    c.setAttribute("s", String(id));
    src.querySelector('row[r="2"]').appendChild(c);
  }
  src.querySelector("dimension").setAttribute("ref", "A1:E3");
  zip.file(sheetPath, src.documentElement.outerHTML);
  await open("blanks.xlsx", await zip.generateAsync({ type: "nodebuffer" }));
  for (const i of [1, 2]) {
    const file = await save(),
      { xf, sheet } = await resolved(file);
    for (const addr of ["D2", "E2"]) {
      assert.equal(xf(addr).getAttribute("quotePrefix"), "1");
      assert.equal(find(sheet, addr).querySelector("v"), null);
    }
    await open("blanks" + i + ".xlsx", file);
  }
  assert.deepEqual([...errors, ...prompts], []);
});
