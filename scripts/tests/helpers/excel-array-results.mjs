import assert from "node:assert/strict";
import { saved } from "./excel-editor.mjs";
import { recalculate } from "./excel-recalculate.mjs";

export function sample(formulas, results) {
  const want = {},
    refs = [];
  for (const [address, value] of Object.entries(results)) {
    assert.ok(formulas[address], address);
    if (!Array.isArray(value)) {
      want[address] = value;
      continue;
    }
    const grid = Array.isArray(value[0]) ? value : value.map((v) => [v]);
    const pos = (i, j) => String.fromCharCode(address.charCodeAt(0) + j) + (Number(address.slice(1)) + i);
    refs.push(address + ":" + pos(grid.length - 1, grid[0].length - 1));
    grid.forEach((row, i) =>
      row.forEach((v, j) => {
        assert.ok(!(pos(i, j) in want));
        want[pos(i, j)] = v;
      }),
    );
  }
  for (const key in formulas) assert.ok(key in want, key);
  return { forms: formulas, want, refs };
}
export function verify(cells, { forms, want, refs }) {
  for (const [key, v] of Object.entries(want)) {
    const formula = Object.hasOwn(forms, key);
    saved(cells, key, v, formula);
    if (formula) {
      assert.doesNotMatch(cells[key].f, /CWSMATRIX|CWSSPILL|CWSINDEX/);
      const source = cells[key].f
        .replaceAll("_xlfn.", "")
        .replaceAll("_xlws.", "")
        .replace(/ANCHORARRAY\(([A-Z]\d+)\)/g, "$1#");
      assert.equal(source, forms[key], key);
    }
  }
  assert.deepEqual(
    Object.values(cells)
      .map((c) => c.ref)
      .filter(Boolean)
      .sort(),
    [...refs].sort(),
  );
}

// Recompute on a disposable copy. The shared recalculate helper removes
// the formula caches. Also delete every follower, including typed errors.
export async function verifyRecalculation({ zip, xml }, { forms, want }) {
  const sheet = await xml("worksheets/sheet1");
  const values = {},
    followers = {};
  for (const [a, value] of Object.entries(want)) {
    if (a in forms) values[a] = value;
    else {
      followers[a] = value;
      sheet.querySelector('c[r="' + a + '"]').remove();
    }
  }
  zip.file("xl/worksheets/sheet1.xml", sheet.documentElement.outerHTML);
  await recalculate([
    {
      zip,
      values,
      verify(recomputed) {
        for (const [a, value] of Object.entries(followers)) saved(recomputed, a, value, false);
      },
    },
  ]);
}
