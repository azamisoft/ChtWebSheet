import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

test("TEXTJOIN / row-major cycles over rectangles, ranges, disjoint inputs and skipped cells", async (t) => {
  const book = new Excel.Workbook();
  const sheet = book.addWorksheet("Sales");
  const table = [
    ["文具", "青", null],
    ["工具", null, "箱"],
    [null, "橙", "袋"],
    ["筆", "白", null],
  ];
  const delimiters = [
    [" / ", ":"],
    ["、", " · "],
  ];
  const inputs = [
    ["A1:C4", table.flat()],
    ["A2:B4", table.slice(1).flatMap((row) => row.slice(0, 2))],
    ["C1:C4,A1:A4", table.map((row) => row[2]).concat(table.map((row) => row[0]))],
    ["A2:C4,A1:C1", table.slice(1).flat().concat(table[0])],
  ];
  const cycles = [
    ["A6:B7", () => delimiters.flat()],
    ["A6:B6", () => delimiters[0]],
    ["A6:A7", () => delimiters.map((row) => row[0])],
    ['{"-","/","+"}', () => ["-", "/", "+"]],
  ];
  function populate(matrix, base) {
    matrix.forEach((row, i) =>
      row.forEach((value, j) => {
        sheet.getCell(i + base, j + 1).value = value;
      }),
    );
  }
  populate(table, 1);
  populate(delimiters, 6);
  const expected = new Map();
  for (const [source, data] of inputs) {
    for (const [delim, values] of cycles) {
      for (const skip of [true, false]) {
        const i = expected.size;
        const address = "DEFG"[i % 4] + (1 + Math.floor(i / 4));
        const formula = "TEXTJOIN(" + delim + "," + (skip ? "TRUE" : "FALSE") + "," + source + ")";
        sheet.getCell(address).value = { formula };
        expected.set(address, () => {
          const parts = (skip ? data.filter((v) => v != null) : data).map((v) => v ?? "");
          const separators = values();
          return parts.map((part, j) => (j ? separators[(j - 1) % separators.length] : "") + part).join("");
        });
      }
    }
  }
  assert.equal(expected.size, 32);
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "cycles");
  const independent = [];
  for (const edited of [false, true]) {
    if (edited) {
      await e.edit("A7", "|");
      delimiters[1][0] = "|";
    }
    const grid = Object.fromEntries([...expected].map(([address, getText]) => [address, getText()]));
    await e.cycle(grid, (cells, { zip }) => {
      for (const [address, value] of Object.entries(grid)) saved(cells, address, value);
      independent.push({ zip, values: grid });
    });
  }
  await recalculate(independent);
});
