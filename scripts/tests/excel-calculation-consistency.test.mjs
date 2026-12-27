import { test } from "node:test";
import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { join } from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import { session } from "./helpers/excel-session.mjs";
import { roundDecimal, roundDisplayed } from "../../src/modules/formula/display-precision.js";

const divZero = { error: "#DIV/0!" };
const reference = {
  C1: ["SUM(A1:A5)", 3],
  D1: ["C1", 3],
  E1: ["C1*2", 6],
  F1: ["SUM(A1:A5)+0", 3],
  C2: ["COUNT(A1:A5)", 2],
  D2: ["C2", 2],
  C3: ["AVERAGE(A1:A5)", 1.5],
  D3: ["D1/2", 1.5],
  C4: ["A1/A2", divZero],
  C5: ["SUM(A1,C4)", divZero],
  D5: ["IFERROR(C5,-1)", -1],
  E5: ["SUM(A1,C4)+0", divZero],
  C6: ['IF(A1>0,"","x")', ""],
  D6: ["ISBLANK(C6)", false],
  E6: ["COUNTA(C6)", 1],
  F6: ["COUNTBLANK(C6)", 1],
  C7: ['SUMIF(B1:B3,">0",B1)', 60],
  D7: ['SUMIF(B1:B3,">0",B2)', 90],
  E7: ['SUMIF(B1:B3,">0",B2:B4)', 90],
  C8: ['COUNTIF(A6:A8,"a~*")', 1],
  D8: ['COUNTIF(A6:A8,"a~?")', 1],
  E8: ['MATCH("a~*",A6:A8,0)', 1],
  C9: ['TEXT(0.285,"0.0%")', "28.5%"],
  D9: ['TEXT(1234.567,"$#,##0.00")', "$1,234.57"],
  E9: ['VALUE(TEXT(0.125,"0.0%"))', 0.125],
  C10: ["ROUND(1.005,2)", 1.01],
  D10: ["ROUND(-1.005,2)", -1.01],
  E10: ["ROUND(-1.475,2)", -1.48],
};

function createBook(rows, cases, stale = false) {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet("Sales");
  sheet.addRows(rows);
  for (const [address, [formula, result]] of Object.entries(cases)) {
    sheet.getCell(address).value = { formula, result: stale ? 999 : result };
  }
  for (let i = 1; i <= sheet.columnCount; i++) sheet.getColumn(i).width = 18;
  return book;
}

function expected(cases, edits = {}) {
  return Object.fromEntries(Object.entries(cases).map(([addr, [, value]]) => [addr, edits[addr] ?? value]));
}

async function checkGrid(p, values, phase) {
  const actual = await p.evaluate(
    (keys) =>
      Object.fromEntries(
        keys.map((addr) => {
          const cell = document.querySelector('.sheet-cell[data-address="' + addr + '"]');
          return [addr, cell?.textContent];
        }),
      ),
    Object.keys(values),
  );
  const display = Object.fromEntries(
    Object.entries(values).map(([addr, value]) => [
      addr,
      typeof value === "boolean" ? String(value).toUpperCase() : String(value?.error ?? value),
    ]),
  );
  assert.deepEqual(actual, display, phase);
}

// Inspect actual OOXML. A reader can silently normalize a missing <v>, an
// error stored as a string, or an empty formula result into the same text.
async function checkCache(file, cases, values, fixture) {
  const xml = await (await JSZip.loadAsync(file)).file("xl/worksheets/sheet1.xml").async("string");
  const doc = new JSDOM(xml, { contentType: "application/xml" }).window.document;
  for (const [addr, value] of Object.entries(values)) {
    const cell = doc.querySelector('c[r="' + addr + '"]');
    const type = value?.error
      ? "e"
      : typeof value === "boolean"
        ? "b"
        : typeof value === "string"
          ? "str"
          : "n";
    const text = typeof value === "boolean" ? String(Number(value)) : String(value?.error ?? value);
    assert.equal(
      cell?.querySelector("f")?.textContent?.replaceAll("_xlfn.", ""),
      cases[addr][0],
      addr + " source",
    );
    assert.equal(cell.getAttribute("t") || "n", type, addr + " type");
    assert.equal(cell.querySelector("v")?.textContent, text, addr + " cache");
  }
  if (fixture && process.env.CWS_NATIVE_FIXTURE_DIR)
    await writeFile(join(process.env.CWS_NATIVE_FIXTURE_DIR, fixture + ".xlsx"), file);
  return doc;
}

test("28 Excel results agree on screen, in references and in both saved caches", async (t) => {
  assert.equal(Object.keys(reference).length, 28);
  const book = createBook(
    [[3, 10], [0, 20], ["0012", 30], [false, 40], [null, 50], ["a*"], ["a?"], ["aa"]],
    reference,
  );
  const { open, p, save, edit, errors, prompts } = await session(t);
  await open("reference.xlsx", await book.xlsx.writeBuffer());
  for (const phase of ["untouched", "edited"]) {
    const edited = phase === "edited";
    if (edited) await edit("A1", "5");
    const values = expected(reference, edited ? { C1: 5, D1: 5, E1: 10, F1: 5, C3: 2.5, D3: 2.5 } : {});
    await checkGrid(p, values, phase);
    const file = await save();
    const doc = await checkCache(file, reference, values, "calculation-" + phase);
    assert.equal(doc.querySelector('c[r="A3"]').getAttribute("t"), "s");
    assert.equal(doc.querySelector('c[r="A4"]').getAttribute("t"), "b");
    await open(phase + ".xlsx", file);
    await checkGrid(p, values, phase + " reopened");
  }
  assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
});

test("conditional ranges use the full rectangular dependency, including named and cross-sheet anchors", async (t) => {
  const cases = {
    D1: ['SUMIF(A1:A3,">0",B2)', 90],
    D2: ['AVERAGEIF(A1:A3,">0",B2:B3)', 30],
    D3: ['SUMIF(A1:A2,">0",B2:B4)', 50],
    D4: ['SUMIFS(B2:B3,A1:A3,">0")', { error: "#VALUE!" }],
    D5: ['IFERROR(SUMIF($A$1:$A$3,IF(A1>0,">0","<0"),$B$2),0)', 90],
    D6: ['SUMIF(A1:B2,">0",B3)', 82],
    D7: ["SUMIF(A1:A3,\">0\",'Other, Sheet'!$B$2)", 15],
    D10: ['SUMIF(A1:A2,">0",B:B)', 30],
    D11: ['SUMIF(A:A,">0",B1)', 100],
    D8: ['SUMIF(Checks,">0",FirstAmount)', 90],
    D9: ['SUMIF(A1:A3,">0",B2)&" / SUMIF(A1:A2,1,B1)"', "90 / SUMIF(A1:A2,1,B1)"],
  };
  const book = createBook(
    [
      [1, 10],
      [2, 20],
      [3, 30, 5],
      [4, 40, 7],
    ],
    cases,
    true,
  );
  book.addWorksheet("Other, Sheet").addRows([[0], [0, 4], [0, 5], [0, 6]]);
  book.definedNames.add("Sales!$A$1:$A$3", "Checks");
  book.definedNames.add("Sales!$B$2", "FirstAmount");
  const { open, p, save, edit, errors, prompts } = await session(t);
  await open("anchors.xlsx", await book.xlsx.writeBuffer());
  await checkGrid(p, expected(cases), "anchors");
  await edit("B4", "70");
  const values = expected(cases, {
    D1: 120,
    D2: 40,
    D5: 120,
    D6: 112,
    D11: 130,
    D8: 120,
    D9: "120 / SUMIF(A1:A2,1,B1)",
  });
  await checkGrid(p, values, "implicit dependency");
  const file = await save();
  await checkCache(file, cases, values);
  await open("updated.xlsx", file);
  await checkGrid(p, values, "updated");
  assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
});

test("typed references, selected errors and escaped patterns survive stale source caches", async (t) => {
  const cases = {
    D1: ["SUM(A1:A5)", 4],
    D2: ["MAX(A1:A5)", 3],
    D3: ["MIN(A1:A5)", 1],
    D4: ["PRODUCT(A1:A5)", 3],
    D5: ["VAR.S(A1:A5)", 2],
    D12: ["VAR.S(A1,A2,A3,A4,A5)", 2],
    D13: ['STDEV.P(3,"1")', 1],
    D14: ["STDEV.P(A1,A2,A3,A4)", 1],
    D6: ["STDEV.P(A1:A5)", 1],
    D7: ['AVERAGEIF(B1:B5,"y",A1)', 2],
    D8: ['SUM(3,TRUE,"12")', 16],
    D9: ['SUMIFS(A1:A5,B1:B5,"y")', 4],
    D10: ["ISBLANK(A5)", true],
    D11: ["COUNTBLANK(A1:A5)", 1],
    E1: ['SUMIF(B6:B7,"y",A6)', divZero],
    E2: ['SUMIF(B6:B7,"n",A6)', 9],
    E3: ['AVERAGEIFS(A6:A7,B6:B7,"y")', divZero],
    E4: ["IFERROR(E1,42)", 42],
    E5: ["COUNTA(A6:A8)", 3],
    E6: ["COUNT(A6:A8)", 1],
    E7: ["SUM(A6:A8)", divZero],
    E8: ["ISERROR(A6)", true],
    E9: ["ISTEXT(A8)", true],
    E10: ['SUMIF(B6:B7,"z",A6)', 0],
    E12: ["A6", divZero],
    E13: ["IFERROR(E12,24)", 24],
    E14: ['COUNTIF(A1:A5,">0")', 2],
    E11: ['AVERAGEIF(B6:B7,"z",A6)', divZero],
    F1: ['COUNTIF(C1:C5,"a~~")', 1],
    F2: ['COUNTIF(C1:C5,"a~**")', 2],
    F3: ['MATCH("a~?",C1:C5,0)', 3],
    F4: ['MATCH("A*",C1:C5,0)', 1],
    F5: ['XMATCH("a~*",C1:C5,2)', 1],
    F6: ['IFNA(XMATCH("a~*",C1:C5,0),-1)', -1],
    F7: ['XLOOKUP("a~?",C1:C5,A1:A5,"?",2)', "0012"],
    F8: ["MATCH(2,A2:B2,1)", 1],
    F9: ['MATCH("a~~",C1:C5,0)', 4],
    F10: ['COUNTIF(C1:C5,"a?")', 4],
    F11: ['COUNTIF(C1:C5,"<>a~*")', 4],
  };
  const book = createBook(
    [
      [3, "y", "a*"],
      [1, "y", "a*x"],
      ["0012", "y", "a?"],
      [false, "y", "a~"],
      [null, "y", "ab"],
      [divZero, "y"],
      [9, "n"],
      ["#DIV/0!"],
    ],
    cases,
    true,
  );
  const { open, p, save, errors, prompts } = await session(t);
  await open("types.xlsx", await book.xlsx.writeBuffer());
  const values = expected(cases);
  await checkGrid(p, values, "typed references");
  const file = await save();
  const doc = await checkCache(file, cases, values);
  assert.equal(doc.querySelector('c[r="A6"]').getAttribute("t"), "e");
  assert.equal(doc.querySelector('c[r="A8"]').getAttribute("t"), "s");
  await open("types-saved.xlsx", file);
  await checkGrid(p, values, "types reopened");
  assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
});

test("decimal rounding is sign symmetric and shared with fixed precision display", () => {
  for (const [value, digits, result] of [
    [1.005, 2, 1.01],
    [10.075, 2, 10.08],
    [2.675, 2, 2.68],
    [125, -1, 130],
    [1.255e-7, 9, 1.26e-7],
    [0.4999999999, 0, 0],
  ]) {
    for (const sign of [1, -1])
      assert.equal(roundDecimal(sign * value, digits), result === 0 ? 0 : sign * result);
  }
  assert.equal(roundDecimal(0.07 * 100, 0, "ROUNDUP"), 7);
  assert.equal(roundDecimal(0.29 * 100, 0, "ROUNDDOWN"), 29);
  assert.equal(roundDisplayed(-10.075, "#,##0.00"), -10.08);
  assert.equal(roundDisplayed(0.01005, "0.00%"), 0.0101);
});

test("ROUND family, TEXT and cell formats share decimal boundaries without changing stored numbers", async (t) => {
  const cases = {
    C1: ["ROUNDUP(A1*100,0)", 7],
    C2: ["ROUNDDOWN(A2*100,0)", 29],
    C3: ["ROUND(A3,2)", 10.08],
    C4: ["ROUND(A4,-1)", -130],
    C5: ["ROUNDUP(-0.001,2)", -0.01],
    C6: ["ROUNDDOWN(-1.239,2)", -1.23],
    C7: ['TEXT(A3,"0.00")', "10.08"],
    C8: ['TEXT(0.01005,"0.00%")', "1.01%"],
    D1: ['TEXT(1.5,"[h]:mm")', "36:00"],
    D2: ['TEXT(1,"yyyy-mm-dd")', "1904-01-02"],
    D3: ['TEXT(-1234.5,"#,##0.00;(#,##0.00)")', "(1,234.50)"],
    D4: ['TEXT(42,"00000")', "00042"],
    D5: ['VALUE(TEXT(0.285,"0.0%"))', 0.285],
    D6: ['TEXT(0.5,"h:mm AM/PM")', "12:00 PM"],
    D7: ["ROUND(-A3,2)", -10.08],
    D8: ["ROUND(A3,2)*2", 20.16],
  };
  const book = createBook([[0.07], [0.29], [10.075], [-125]], cases, true);
  book.properties.date1904 = true;
  book.getWorksheet("Sales").getCell("A3").numFmt = "0.00";
  const { open, p, save, errors, prompts } = await session(t);
  await open("round.xlsx", await book.xlsx.writeBuffer());
  const values = expected(cases);
  await checkGrid(p, { ...values, A3: "10.08" }, "rounding");
  const file = await save();
  const doc = await checkCache(file, cases, values);
  assert.equal(doc.querySelector('c[r="A3"] v').textContent, "10.075");
  await open("round-saved.xlsx", file);
  await checkGrid(p, { ...values, A3: "10.08" }, "rounding reopened");
  assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
});
