import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const worksheet = "xl/worksheets/sheet1.xml";
const workbook = "xl/workbook.xml";
const label = (v) => (typeof v === "boolean" ? String(v).toUpperCase() : v);
const imported = [
  true,
  false,
  "true",
  "False",
  "TRUE",
  "FALSE",
  true,
  false,
  true,
  false,
  true,
  false,
  true,
  false,
];
const entered = [
  true,
  false,
  "true",
  "FALSE",
  true,
  false,
  true,
  false,
  "true",
  "FALSE",
  "TrUe",
  "FaLsE",
  true,
  false,
];

async function logicalFixture() {
  const book = new Excel.Workbook();
  const sheet = book.addWorksheet("Sales");
  const formulas = [
    "A?",
    "TYPE(A?)",
    "ISLOGICAL(A?)",
    "ISTEXT(A?)",
    'A?&"!"',
    "COUNT(A?)",
    "COUNTA(A?)",
    "A?=TRUE",
    "IF(A?,12,34)",
  ];
  imported.forEach((item, i) => {
    const row = i + 1;
    const cell = sheet.getCell("A" + row);
    cell.value = item;
    if (row === 7 || row === 8) cell.numFmt = "yyyy/m/d";
    if (row === 9 || row === 10) cell.numFmt = "@";
    formulas.forEach((f, j) => {
      sheet.getCell(row, j + 2).value = { formula: f.replaceAll("?", String(row)), result: 181 };
    });
  });
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const literals = ["true", "false", " 1 ", " 0 "];
  const xml = await zip.file(worksheet).async("text");
  zip.file(
    worksheet,
    xml.replace(/(<c r="A(1[1-4])"[^>]*><v>)[10]/g, (_, prefix, row) => prefix + literals[row - 11]),
  );
  return zip.generateAsync({ type: "nodebuffer" });
}

async function checkLogical(e, items) {
  const grid = {};
  const independent = {};
  for (const [i, v] of items.entries()) {
    const row = i + 1;
    const b = typeof v === "boolean";
    const values = [v, v, b ? 4 : 2, b, !b, label(v) + "!", 0, 1, v === true, /^true$/i.test(v) ? 12 : 34];
    values.forEach((x, j) => {
      grid["ABCDEFGHIJ"[j] + row] = x;
    });
    // Calc represents logical references as numbers in some formats.
    // Check the common subset independently and all typed cells in CWS.
    for (const col of b ? "EHIJ" : "BCDEFGHIJ") independent[col + row] = grid[col + row];
    await e.sel("A" + row);
    assert.equal(await e.p.inputValue("#formulaInput"), label(v));
  }
  await e.selectRange("A1", "A14");
  await press(e, "Control+c");
  await e.p.waitForFunction(async () => (await navigator.clipboard.readText()).includes("\n"));
  const plain = await e.p.evaluate(() => navigator.clipboard.readText());
  assert.deepEqual(plain.trimEnd().split(/\r?\n/), items.map(label));
  await press(e, "Escape");
  await e.cycle(grid, async (cells, { zip }) => {
    for (const [a, x] of Object.entries(grid)) saved(cells, a, x, !a.startsWith("A"));
    await recalculate([{ zip, values: independent }]);
  });
}

test("Logical values / import, editing, clipboard, expressions and typed Excel round trip", async (t) => {
  const e = await openEditor(t, logicalFixture, "logical");
  await checkLogical(e, imported);
  for (const [i, v] of ["TrUe", "FaLsE", "'true", "'FALSE"].entries()) await e.edit("A" + (i + 1), v);
  await e.external("A5", "true\nFALSE\ntrue\nFALSE\ntrue\nFALSE\n'TrUe\n'FaLsE\nTRUE\nFALSE");
  await checkLogical(e, entered);
});

test("Logical values / confirm without changing type and copy typed values internally", async (t) => {
  const e = await openEditor(t, logicalFixture, "logical-copy");
  for (const row of [1, 2, 3, 4, 7, 8, 9, 10]) {
    await e.sel("A" + row);
    await press(e, "F2");
    const value = await e.p.evaluate(() => document.activeElement.textContent);
    assert.equal(value, label(imported[row - 1]), "editor A" + row);
    await press(e, "Enter");
  }
  await e.paste("A1", "H1", "ordinary", undefined, "A14");
  const grid = {};
  for (const [i, v] of imported.entries()) grid["A" + (i + 1)] = grid["H" + (i + 1)] = v;
  await e.cycle(grid, (cells) => {
    for (const [a, v] of Object.entries(grid)) saved(cells, a, v, false);
  });
});

const fraction = 0.1250000000123;
async function manualFixture(mac) {
  const book = new Excel.Workbook();
  book.properties.date1904 = mac;
  const sheet = book.addWorksheet("Sales");
  const literals = ["0", "1", "false", "true", " 0 ", " 1 ", " false ", " true "];
  for (let row = 1; row <= 8; row++) {
    const bit = row % 2 === 0;
    sheet.getCell("A" + row).value = bit;
    const formulas = [
      "A?",
      "NOT(A?)",
      "A?=TRUE",
      "A?=FALSE",
      '"false"',
      '"TRUE"',
      "NA()",
      '""',
      String(fraction),
    ];
    const results = [bit, !bit, bit, !bit, "false", "TRUE", { error: "#N/A" }, "placeholder", fraction];
    formulas.forEach((f, j) => {
      sheet.getCell(row, j + 2).value = { formula: f.replaceAll("?", String(row)), result: results[j] };
    });
    for (const col of row >= 5 ? "ABCFGHIJ" : "HIJ") sheet.getCell(col + row).numFmt = "yyyy/mm/dd";
  }
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const xml = await zip.file(worksheet).async("text");
  zip.file(
    worksheet,
    xml
      .replaceAll("<v>placeholder</v>", "<v/>")
      .replace(
        /(<c r="[ABCDE](\d)"[^>]*\bt="b">(?:<f>[^<]+<\/f>)?<v>)([01])</g,
        (_, prefix, row, bit) => prefix + literals[2 * Math.floor((row - 1) / 2) + Number(bit)] + "<",
      ),
  );
  zip.file(
    workbook,
    (await zip.file(workbook).async("text")).replace("<calcPr ", '<calcPr calcMode="manual" calcOnSave="0" '),
  );
  return zip.generateAsync({ type: "nodebuffer" });
}

for (const mac of [false, true]) {
  test(
    "Manual typed caches / date mask, deferred and explicit calculation in " + (mac ? 1904 : 1900),
    async (t) => {
      const e = await openEditor(t, () => manualFixture(mac), "logical-manual");
      for (const state of ["initial", "edited", "calculated"]) {
        if (state === "edited") await e.edit("A2", "FALSE");
        if (state === "calculated") {
          await e.p.click('[data-ribbon-tab="formula"]');
          await e.p.click('[data-ribbon-command="formula-calculate-now"]');
        }
        const grid = {},
          expected = {},
          independent = {};
        for (let row = 1; row <= 8; row++) {
          const original = row % 2 === 0;
          const input = original && !(row === 2 && state !== "initial");
          const bit = state === "calculated" ? input : original;
          const values = [input, bit, !bit, bit, !bit, "false", "TRUE", "#N/A", "", fraction];
          values.forEach((x, j) => {
            const a = "ABCDEFGHIJ"[j] + row;
            expected[a] = x;
            grid[a] = j === 9 ? (mac ? "1904/01/01" : "1900/01/00") : x;
            if (j >= 3 || (row < 5 && j > 0)) independent[a] = x;
          });
        }
        await e.cycle(grid, async (cells, { zip, xml }) => {
          for (const [a, v] of Object.entries(expected)) {
            saved(cells, a, v, !a.startsWith("A"));
            if (a.startsWith("J")) assert.equal(+cells[a].v, fraction);
          }
          const props = (await xml("workbook")).querySelector("calcPr");
          assert.equal(props.getAttribute("calcMode"), "manual");
          assert.equal(props.getAttribute("calcOnSave"), "0");
          if (state === "calculated") await recalculate([{ zip, values: independent }]);
        });
      }
    },
  );
}

test("Manual typed caches / losing a logical result must require confirmation", async (t) => {
  const e = await openEditor(t, () => manualFixture(false), "manual-type-loss");
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.undoFault = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      doc.querySelector('c[r="B1"] f')?.parentElement.setAttribute("t", "n");
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /Sales!B1.*formula cache/);
  await e.p.evaluate(() => window.undoFault());
  await e.cycle({ B1: false }, (cells) => saved(cells, "B1", false));
});
