import assert from "node:assert/strict";
import { test } from "node:test";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { session } from "./helpers/excel-session.mjs";
import {
  byteOperation,
  convertJapaneseWidth,
  phoneticReading,
} from "../../src/modules/formula/excel-text.js";
import { regexReady, regexValue, wildcardSearch } from "../../src/modules/formula/excel-regex.js";
import { groupedMatrix, trimMatrix } from "../../src/modules/formula/excel-arrays.js";
import { excelFunctionNames } from "../../src/modules/formula/excel-functions.js";

test("Japanese widths, split byte offsets and mixed phonetic text", async () => {
  await regexReady;
  const half = "ABC ｶﾞﾊﾟｳﾞ｡｢ｱ｣①漢";
  const full = "ＡＢＣ　ガパヴ。「ア」①漢";
  assert.equal(convertJapaneseWidth(half, true), full);
  assert.equal(convertJapaneseWidth(full, false), half);
  assert.equal(
    phoneticReading("東京の駅", [
      { start: 0, end: 2, text: "トウキョウ" },
      { start: 3, end: 4, text: "エキ" },
    ]),
    "トウキョウのエキ",
  );
  const ops = [
    ["LENB", ["Aa漢字ｱ"], 7],
    ["LEFTB", ["A漢字", 2], "A "],
    ["RIGHTB", ["A漢字", 3], " 字"],
    ["MIDB", ["A漢字B", 3, 4], " 字B"],
    ["REPLACEB", ["A漢字B", 2, 4, "b"], "AbB"],
    ["FINDB", ["X", "アxX", 1], 4],
    ["SEARCHB", ["x?", "アイX1", 1], 5],
    ["SEARCHB", ["~*", "日*", 1], 3],
    ["FINDB", ["Z", "Abc", 1], "invalid"],
    ["RIGHTB", ["A", -1], "invalid"],
  ];
  for (const [name, args, expected] of ops)
    assert.equal(byteOperation(name, args, "invalid", wildcardSearch), expected, name);
});
test("Excel PCRE2 expressions, occurrences, error values and formula literals", async () => {
  await regexReady;
  const re = (name, ...args) => regexValue(name, args, "#VALUE!", "#N/A");
  assert.equal(re("REGEXTEST", "abc", "(?<=a)B", 1), true);
  assert.deepEqual(re("REGEXEXTRACT", "A1日2", "\\d+", 1), [["1", "2"]]);
  assert.deepEqual(re("REGEXEXTRACT", "A1", "([A-Z])(\\d)", 2), [["A", "1"]]);
  assert.equal(re("REGEXEXTRACT", "A1", "z"), "#N/A");
  assert.equal(re("REGEXREPLACE", "a1b2c3", "(\\d)", "[$1]", -2), "a1b[2]c3");
  assert.equal(re("REGEXREPLACE", "Aaa", "a", "x", 0, 1), "xxx");
  assert.equal(re("REGEXTEST", "abc", "("), "#VALUE!");
  assert.equal(re("REGEXTEST", "a".repeat(2000) + "!", "^(a+)+$"), "#VALUE!");
  assert.equal(excelFunctionNames('=_xlfn.REGEXTEST("REGEXTEST(",A1)'), '=REGEXTEST("REGEXTEST(",A1)');
  assert.equal(
    excelFunctionNames('=IF(A1,REGEXTEST(A2,"abc"),"DBCS(1)")', true),
    '=IF(A1,_xlfn.REGEXTEST(A2,"abc"),"DBCS(1)")',
  );
});
test("Grouping, filtering, blank and zero handling", () => {
  assert.deepEqual(
    trimMatrix(
      [
        [null, null],
        [null, 0],
        [null, null],
      ],
      3,
      3,
      null,
    ),
    [[0]],
  );
  const data = {
    rows: [["A"], ["B"], ["A"]],
    values: [[10], [20], [30]],
    operation: "SUM",
    headers: 0,
    rowDepth: 0,
    relationship: 0,
  };
  assert.deepEqual(groupedMatrix({ ...data, rowSort: -2 }, null), [
    ["A", 40],
    ["B", 20],
  ]);
  assert.deepEqual(groupedMatrix({ ...data, filter: [[false], [true], [true]] }, null), [
    ["A", 30],
    ["B", 20],
  ]);
  assert.deepEqual(groupedMatrix({ ...data, columns: [["X"], ["Y"], ["Y"]], colDepth: 0 }, null), [
    ["", "X", "Y"],
    ["A", 10, 30],
    ["B", "", 20],
  ]);
});

async function example() {
  const w = new ExcelJS.Workbook();
  const s = w.addWorksheet("Sales");
  s.getColumn(1).width = 15.625;
  s.getColumn(2).width = 18.25;
  s.getRow(2).height = 14.21;
  s.getCell("A1").value = "ＡＢガ";
  s.getCell("A2").value = "東京駅";
  s.getCell("A2").font = { name: "ＭＳ Ｐゴシック", size: 11 };
  s.getCell("A2").alignment = { horizontal: "left", indent: 2, shrinkToFit: true };
  s.getCell("A3").value = "ABC-12";
  s.getCell("A4").value = "ﾊﾟｿｺﾝ";
  for (const [i, label] of ["Red", "Blue", "Red"].entries()) {
    s.getCell(6 + i, 1).value = label;
    s.getCell(6 + i, 4).value = 6 + i;
    s.getCell(6 + i, 5).value = i === 0 ? "X" : "Y";
  }
  const calls = {
    G1: "C13",
    G2: "C13*2",
    G3: "SUM(C12:C13)",
    B1: "ASC(A1)",
    B2: "PHONETIC(A2:A3)",
    B3: '_xlfn.REGEXEXTRACT(A3,"([A-Z]+)-(\\d+)",2)',
    B4: "JIS(A4)",
    B5: '_xlfn.REGEXREPLACE(A3,"(\\d+)","($1)")',
    B6: "_xlfn.RANDARRAY(2,2,1,10,TRUE)",
    B8: 'LENB(JIS("Ab"))',
    B9: "_xlfn.TRIMRANGE(A5:A9)",
    B12: "_xlfn.GROUPBY(A6:A8,D6:D8,SUM,0,0)",
    B14: "_xlfn.PIVOTBY(A6:A8,E6:E8,D6:D8,SUM,0,0,1,0)",
  };
  for (const [key, formula] of Object.entries(calls)) s.getCell(key).value = { formula, result: "stale" };
  const zip = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  const xml = await zip.file("xl/sharedStrings.xml").async("text");
  assert.match(xml, /東京駅/);
  zip.file(
    "xl/sharedStrings.xml",
    xml.replace("東京駅</t>", '東京駅</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh>'),
  );
  return zip.generateAsync({ type: "nodebuffer" });
}
test("Excel to HTML to Excel retains live Japanese text, PCRE2 spills, grouping, fonts and fractional dimensions", async (t) => {
  const { open, edit, save, grid, prompts, errors } = await session(t);
  await open("jp.xlsx", await example());
  const check = async (expected) => {
    for (const [a, v] of Object.entries(expected)) assert.equal(await grid(a), v, a);
  };
  await check({ G1: "14", G2: "28", G3: "21" });
  await check({
    B1: "ABｶﾞ",
    B2: "トウキョウ駅",
    B3: "ABC",
    C3: "12",
    B4: "パソコン",
    B5: "ABC-(12)",
    B8: "4",
    B9: "Red",
    B10: "Blue",
    B11: "Red",
    B12: "Blue",
    C12: "7",
    B13: "Red",
    C13: "14",
    C14: "X",
    D14: "Y",
    B15: "Blue",
    D15: "7",
    C16: "6",
    D16: "8",
  });
  await edit("A3", "NEW-77");
  await edit("D6", "20");
  await check({ G1: "28", G2: "56", G3: "35" });
  await edit("B10", "blocked");
  await check({ B9: "Red", B10: "Blue", B11: "Red" });
  // A genuine obstruction must predate the spill. Keep testing both
  // creation and removal of a blocked TRIMRANGE, after a rejected edit.
  await edit("B9", "");
  await edit("B10", "blocked");
  await edit("B9", "=TRIMRANGE(A5:A9)");
  await check({ B9: "#SPILL!", B10: "blocked" });
  await edit("B10", "");
  await check({ B9: "Red", B10: "Blue", B11: "Red" });
  await edit("E3", '=REGEXEXTRACT(A3,"(\\w+)-(\\d+)",2)');
  await check({ B3: "NEW", C3: "77", B5: "NEW-(77)", C13: "28", C16: "20", F3: "77" });
  await open("changed.html", await save("html"));
  await check({ B2: "トウキョウ駅", C3: "77", C13: "28", C16: "20" });
  const rnd = Number(await grid("C7"));
  assert.ok(Number.isInteger(rnd) && rnd >= 1 && rnd <= 10);
  const bytes = await save();
  const out = new ExcelJS.Workbook();
  await out.xlsx.load(bytes);
  const sheet = out.getWorksheet("Sales");
  assert.equal(sheet.getCell("B2").value.result, "トウキョウ駅");
  assert.equal(sheet.getColumn(1).width, 15.625);
  assert.equal(sheet.getRow(2).height, 14.21);
  assert.equal(sheet.getCell("A2").font.name, "ＭＳ Ｐゴシック");
  assert.equal(sheet.getCell("A2").alignment.indent, 2);
  assert.equal(sheet.getCell("A2").alignment.shrinkToFit, true);
  assert.equal(sheet.getCell("B3").value.ref, "B3:C3");
  assert.equal(sheet.getCell("C3").value, "77");
  assert.equal(sheet.getCell("C7").value, rnd);
  assert.equal(sheet.getCell("C13").value, 28);
  assert.equal(sheet.getCell("G1").value.result, 28);
  assert.equal(sheet.getCell("G2").value.result, 56);
  const parts = await JSZip.loadAsync(bytes);
  assert.match(await parts.file("xl/metadata.xml").async("text"), /XLDAPR/);
  assert.match(await parts.file("xl/worksheets/sheet1.xml").async("text"), /<c r="B3"[^>]*cm="1"/);
  await open("again.xlsx", bytes);
  await edit("A3", "XX-33");
  await check({ B3: "XX", C3: "33", F3: "33", C13: "28", C16: "20" });
  assert.deepEqual(prompts, []);
  assert.deepEqual(errors, []);
});
