import assert from "node:assert/strict";
import test from "node:test";
import { readFile } from "node:fs/promises";
import Excel from "exceljs";
import { openEditor, inspect, saved, press } from "./helpers/excel-editor.mjs";
import { session } from "./helpers/excel-session.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const dir = new URL("./fixtures/excel-4f88758/", import.meta.url);
const fixture = (n) => readFile(new URL(n, dir));
// Frozen control values are from the independent engine on cache-free files.
// Do not use it as an Excel oracle for Boolean cells or criteria semantics.
const controls = JSON.parse(await fixture("controls.json"));
const div = "#DIV/0!",
  bad = "#VALUE!",
  many = "#NUM!";
const edits = {
  lookups: "A3",
  ranges: "B6",
  references: "B3",
  "summary-error": "B3",
  "summary-numeric": "B3",
};

// Explicit records selected by the fixture, independent of the range matcher.
// Text, empty strings and booleans count for DCOUNTA but are not numeric fields.
function stats(nums, countA = nums.length, records = countA) {
  const n = nums.length,
    sum = nums.reduce((a, b) => a + b, 0);
  const mean = n ? sum / n : div;
  const ss = nums.reduce((s, x) => s + (x - mean) ** 2, 0);
  return {
    n,
    countA,
    records,
    sum,
    mean,
    min: n ? Math.min(...nums) : 0,
    max: n ? Math.max(...nums) : 0,
    product: n ? nums.reduce((a, b) => a * b) : 0,
    sample: n > 1 ? ss / (n - 1) : div,
    pop: n ? ss / n : div,
    sd: n > 1 ? Math.sqrt(ss / (n - 1)) : div,
    sdP: n ? Math.sqrt(ss / n) : div,
    get: records > 1 ? many : records === 1 ? nums[0] : bad,
  };
}
function batch(...groups) {
  return groups.flatMap(({ n, countA, records, sum, mean, min, max, product, sample, pop, sd, sdP, get }) => [
    sum,
    n,
    countA,
    mean,
    min,
    max,
    product,
    get,
    sample,
    pop,
    sd,
    sdP,
    records,
    records,
  ]);
}
function isolated(v, ...direct) {
  return [v.n, v.countA, v.sum, v.mean, v.min, v.max, v.product, v.sample, v.pop, v.sd, v.sdP, ...direct];
}
function expectations(phase) {
  const b = phase ? 80 : 20,
    total = 130 + b;
  const mixed = stats([10, b], 5, 6);
  const base = stats([10, b, 30, 40, 50]);
  const above = stats(phase ? [b, 30, 40, 50] : [30, 40, 50]);
  const east = stats([10, b, 30]);
  const direct = [total, 5, 5];
  return {
    "db-numbers": batch(stats([b]), stats([]), stats([30, 40, 50])),
    "db-text": batch(east, east, east),
    "db-types": batch(mixed, stats([10, b], 3, 3), stats([10, b], 4, 4), stats([10, b], 4, 5)),
    "db-rules": batch(above, stats([b, 30]), stats([10, 50]), stats([30])),
    "summary-mixed": [
      mixed.mean,
      2,
      5,
      b,
      10,
      10 * b,
      mixed.sd,
      mixed.sdP,
      mixed.sum,
      mixed.sample,
      mixed.pop,
    ].flatMap((value) => Array(7).fill(value)),
    ...Object.fromEntries(Object.entries(controls).map(([name, cols]) => [name, cols[phase]])),
    "one-text-number": isolated(stats([10, b], 5), 10 + b, 2, 5),
    "one-omit-field": [1, 0, above.n, 1].flatMap((n) => [n, n, n]),
    "one-relative": isolated(above, ...direct),
    "one-prefix": isolated(east, ...direct),
    "one-wildcard": isolated(east, ...direct),
    "one-get": [b, b, bad, -99, many, -99, 40, 40],
    "one-zero": isolated(stats([10, b]), 10 + b, 2, 2),
    "one-labels": isolated(base, ...direct),
    "one-matches": isolated(stats([10, b], 4), 10 + b, 2, 4),
    "one-errors": [3, 5, ...Array(10).fill(div), 3, 5],
    "one-numeric-field": isolated(base, ...direct),
    "one-or": isolated(stats([10, 40, 50]), ...direct),
    invoice: [
      total,
      15,
      total,
      10 + b,
      10 + b,
      2,
      2,
      5,
      5,
      above.sum,
      above.sum,
      east.sum,
      east.sum,
      above.n,
    ],
  };
}
const rounds = [expectations(0), expectations(1)];
const address = (i) => "EFGHIJK"[Math.floor(i / 14)] + ((i % 14) + 1);
const mapping = (values) => Object.fromEntries(values.map((v, i) => [address(i), v]));
test("4f88758 / all 1,522 formula checks are bound to original cells", async () => {
  const count = [0, 0, 0];
  for (const [name, first] of Object.entries(rounds[0])) {
    const { cells } = await inspect(await fixture(name + ".xlsx"));
    assert.equal(first.length, rounds[1][name].length);
    const actual = Object.keys(cells).filter((a) => /^[E-K]/.test(a) && cells[a].f);
    assert.deepEqual(actual.sort(), Object.keys(mapping(first)).sort(), name);
    count[name === "invoice" ? 2 : name.startsWith("one-") ? 1 : 0] += 2 * first.length;
  }
  assert.deepEqual(count, [1174, 320, 28]);
});

for (const name of Object.keys(rounds[0])) {
  test("4f88758 / typed fields and formula controls / " + name, async (t) => {
    const e = await openEditor(t, fixture, name);
    const original = await inspect(e.original);
    const runs = [];
    for (const phase of [0, 1]) {
      if (phase) {
        await e.edit(edits[name] || "C3", name === "ranges" ? "90" : name === "lookups" ? "6" : "80");
        if (name === "invoice") await e.edit("D3", "80");
      }
      const expected = mapping(rounds[phase][name]);
      await e.cycle(expected, async (cells, { zip }) => {
        for (const [key, value] of Object.entries(expected)) {
          saved(cells, key, value);
          assert.equal(cells[key].f, original.cells[key].f, key + " expression");
        }
        // Calc treats prefix and relative criteria differently, and may treat
        // Boolean values as numbers. Only use its agreed cases for this pass.
        if (name === "invoice")
          runs.push({
            zip,
            values: Object.fromEntries(
              [1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 13].map((i) => ["E" + i, expected["E" + i]]),
            ),
          });
        else if (
          ["one-text-number", "one-numeric-field", "one-omit-field", "one-wildcard", "one-or"].includes(name)
        )
          runs.push({ zip, values: expected });
      });
    }
    if (runs.length) await recalculate(runs);
  });
}

function criterionBook(expression) {
  const wb = new Excel.Workbook();
  const s = wb.addWorksheet("Sales");
  s.addRows([
    ["ID", "Amount", "Tax"],
    [1, 10, 1],
    [2, 20, 2],
    [3, 30, 3],
  ]);
  s.getCell("A6").value = "Check";
  s.getCell("A7").value = { formula: expression };
  s.getCell("B6").value = 15;
  s.getCell("D1").value = { formula: 'DSUM(A1:B4,"Amount",A6:A7)' };
  s.getCell("D2").value = { formula: "IFERROR(D1,555)" };
  s.getCell("D3").value = { formula: "SUM(B2:B4)" };
  return wb.xlsx.writeBuffer();
}
test("Calculated criteria / relative reads outside the table and absolute thresholds follow edits", async (t) => {
  const e = await openEditor(t, () => criterionBook("AND($B2>$B$6,C2>=2)"), "relative");
  await e.display({ D1: 50, D2: 50, D3: 60 });
  await e.edit("C4", "1");
  await e.display({ D1: 20, D2: 20, D3: 60 });
  await e.edit("B6", "25");
  await e.display({ D1: 0, D2: 0 });
  await press(e, "Control+z");
  await e.cycle({ D1: 20, D2: 20, D3: 60 }, async (cells) => {
    saved(cells, "D1", 20);
    assert.equal(cells.A7.f, "AND($B2>$B$6,C2>=2)");
  });
});
test("Unverified calculated criteria taint IFERROR but not independent caches, then recover", async (t) => {
  const e = await session(t);
  // Dynamic addresses are now supported. Keep the negative path with
  // an array-valued expression whose translated reads are not verified.
  await e.open("uncertain.xlsx", await criterionBook('INDIRECT("B"&ROW(B2))>SUM({10,5})'));
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts[0], /D1/);
  assert.match(e.prompts[0], /D2/);
  const { cells } = await inspect(await e.save());
  for (const k of ["D1", "D2"]) {
    assert.ok(cells[k].f);
    assert.equal(cells[k].v, undefined);
  }
  saved(cells, "D3", 60);
  await e.edit("A7", "=B2>15");
  const after = await inspect(await e.save());
  assert.equal(e.prompts.length, 2, e.prompts.slice(2).join(" "));
  for (const k of ["D1", "D2"]) saved(after.cells, k, 50);
  await e.edit("A7", "=B2>25");
  const changed = await inspect(await e.save());
  for (const k of ["D1", "D2"]) saved(changed.cells, k, 30);
  assert.equal(e.prompts.length, 2);
  assert.deepEqual(e.errors, []);
});

for (const expression of [
  'INDIRECT("B"&ROW(B2))>15',
  'INDIRECT("R[-5]C["&$C$2&"]",FALSE)>15',
  "OFFSET($B$2,A2-1,0)>15",
  "INDEX($B$2:$B$4,A2)>15",
  "SUM(B2:INDEX($B$2:$B$4,A2))>15",
]) {
  test("Calculated criteria / row-specific targets and round trip / " + expression, async (t) => {
    const e = await openEditor(t, () => criterionBook(expression), "computed");
    await e.cycle({ D1: 50, D2: 50, D3: 60 }, (cells) => {
      assert.equal(cells.A7.f, expression);
      for (const a of ["D1", "D2"]) saved(cells, a, 50);
    });
    await e.edit("B4", "12");
    await e.display({ D1: 20, D2: 20, D3: 42 });
    await press(e, "Control+z");
    await e.display({ D1: 50, D2: 50, D3: 60 });
    await press(e, "Control+y");
    await e.cycle({ D1: 20, D2: 20, D3: 42 }, (cells) => {
      for (const a of ["D1", "D2"]) saved(cells, a, 20);
    });
  });
}

test("Calculated criteria / redirects, external columns, two consumers and a stale first Boolean", async (t) => {
  const book = new Excel.Workbook();
  const s = book.addWorksheet("Sales");
  s.addRows([
    ["ID", "Amount", "Target"],
    [1, 10, "E2"],
    [2, 20, "E3"],
    [3, 30, "E4"],
  ]);
  for (const [a, v] of Object.entries({ A6: "Check", B6: 15, E2: 10, E3: 20, E4: 30, E5: 2, F4: 25 }))
    s.getCell(a).value = v;
  const formulas = {
    A7: "INDIRECT($C2)>$B$6",
    D1: 'DSUM(A1:B4,"Amount",A6:A7)',
    D2: "IFERROR(D1,555)",
    D3: 'DCOUNT(A1:B4,"Amount",A6:A7)',
    D4: "SUM(B2:B4)",
  };
  for (const [a, formula] of Object.entries(formulas)) s.getCell(a).value = { formula };
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "redirect");
  const totals = (amount, count) => ({ A7: false, D1: amount, D2: amount, D3: count, D4: 60 });
  await e.display(totals(50, 2));
  await e.edit("E4", "2");
  await e.display(totals(20, 1));
  await e.edit("C4", "F4");
  await e.display(totals(50, 2));
  await e.edit("F4", "1");
  await e.cycle(totals(20, 1), (cells) => {
    for (const [addr, formula] of Object.entries(formulas)) assert.equal(cells[addr].f, formula);
    for (const [addr, value] of Object.entries(totals(20, 1))) saved(cells, addr, value);
  });
  await e.edit("A7", "=SUM(INDIRECT($C2):INDIRECT($C2))>$B$6");
  await e.display(totals(20, 1));
  await e.edit("F4", "35");
  await e.display(totals(50, 2));
  await e.edit("A7", "=INDIRECT($C2)>30");
  await e.cycle(totals(30, 1), (cells) => {
    assert.equal(cells.A7.f, "INDIRECT($C2)>30");
    for (const [addr, value] of Object.entries(totals(30, 1))) saved(cells, addr, value);
  });
});
