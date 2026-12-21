import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, saved } from "./excel-editor.mjs";
import { recalculate } from "./excel-recalculate.mjs";

function fixture() {
  const book = new Excel.Workbook();
  for (const name of ["Sales", "Q 1"]) {
    const sheet = book.addWorksheet(name);
    sheet.addRows([
      ["ID", "Val", "Qty"],
      [1, 10, 100], [2, 20, 200], [3, { formula: "B3+10" }, 300],
      [4, 40, 400], [5, 50, 500], [2, 60, 600], [7, null, 700],
      [8, { formula: "1/0" }, 800], [9, "11", 900], [10, true, 1000],
      [11, 0, 1100], [12, { formula: '""' }, 1200], [13, { formula: "NA()" }, 1300],
    ]);
    sheet.getCell("A16").value = 2;
    sheet.getCell("A17").value = 4;
  }
  book.definedNames.add("Sales!$B$2:$B$14", "Prices");
  return book;
}

// Each case supplies Excel expectations, independent of the two engines.
// Check the visible grid, the XML and the reopened grid before the next edit.
export async function scenario(t, name, formulas, rounds, differences = []) {
  const book = fixture();
  const sheet = book.worksheets[0];
  const keys = formulas.map((formula, i) => {
    const key = String.fromCharCode(68 + Math.floor(i / 14)) + (i % 14 + 1);
    sheet.getCell(key).value = { formula };
    return key;
  });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), name);
  const controls = [];
  for (const [edits, expected, exceptions = differences] of rounds) {
    assert.equal(expected.length, keys.length);
    for (const edit of edits) await e.edit(...edit);
    if (edits.length) await e.jump("A1");
    const want = Object.fromEntries(keys.map((k, i) => [k, expected[i]]));
    await e.cycle(want, (data, { zip }) => {
      const values = {};
      for (const [i, k] of keys.entries()) {
        saved(data, k, want[k]);
        assert.equal(data[k].f.replace(/_xlfn\.(?:_xlws\.)?/g, ""), formulas[i], k);
        if (!exceptions.includes(k)) values[k] = want[k];
      }
      controls.push({ zip, values });
    });
  }
  await recalculate(controls);
}
