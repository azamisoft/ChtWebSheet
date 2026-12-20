import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

function fixture() {
  const wb = new Excel.Workbook();
  const s = wb.addWorksheet("Sales");
  const want = {};
  function formula(addr, expression, expected) {
    s.getCell(addr).value = { formula: expression };
    want[addr] = expected;
  }
  return { s, formula, want, bytes: () => wb.xlsx.writeBuffer() };
}
function check(cells, values) {
  for (const [addr, value] of Object.entries(values)) saved(cells, addr, value);
}

test("Percentile ranks / exact hundredths, interpolated ranks, old spelling and error propagation", async (t) => {
  const { s, formula, want, bytes } = fixture();
  for (let i = 0; i <= 100; i++) s.getCell("A" + (i + 1)).value = i;
  s.getCell("B1").value = 0;
  s.getCell("B2").value = 100;
  const portable = {};
  for (let i = 0; i <= 100; i++) {
    const row = i + 1;
    formula("C" + row, "PERCENTRANK(A1:A101," + i + ",2)", i / 100);
    formula("D" + row, "PERCENTRANK.INC(A1:A101," + i + ",2)", i / 100);
    formula("E" + row, "PERCENTRANK.EXC(A1:A99," + i + ",2)", i < 99 ? (i + 1) / 100 : "#N/A");
    formula("F" + row, "PERCENTRANK.INC(B1:B2," + i + ",2)", i / 100);
    if (i < 99) for (const col of "CDEF") portable[col + row] = want[col + row];
  }
  for (const [i, [expr, expected]] of [
    ["PERCENTRANK.INC(B1:B2,28.99999,2)", 0.28],
    ["PERCENTRANK.INC(B1:B2,29.00001,2)", 0.29],
    ["PERCENTRANK.EXC(A1:A99,-1)", "#N/A"],
    ["PERCENTRANK(A1:A101,1,0)", "#NUM!"],
    ["IFNA(G3,42)", 42],
    ["IFERROR(G4,43)", 43],
    ["PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},8)", 0.666],
    ["PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},5.43)", 0.381],
    ["PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},5.43,1)", 0.3],
    ["PERCENTRANK(B1:B2,29,2)", 0.29],
    ["PERCENTRANK.INC({-1E308,1E308},0)", 0.5],
  ].entries())
    formula("G" + (i + 1), expr, expected);
  const e = await openEditor(t, bytes, "rank");
  const grid = Object.fromEntries(Object.entries(want).filter(([a]) => +a.slice(1) <= 16));
  const controls = [];
  await e.cycle(grid, (cells, { zip }) => {
    check(cells, want);
    assert.equal(cells.C30.f, "PERCENTRANK(A1:A101,29,2)");
    assert.equal(cells.D30.f, "_xlfn.PERCENTRANK.INC(A1:A101,29,2)");
    controls.push({ zip, values: portable });
  });
  await e.edit("B2", "50");
  await e.display({ G10: 0.58, F16: 0.3 });
  await press(e, "Control+z");
  await e.display({ G10: 0.29, F16: 0.15 });
  await press(e, "Control+y");
  await e.cycle({ G10: 0.58, F16: 0.3 }, (cells) =>
    check(cells, { G10: 0.58, F30: 0.58, C30: 0.29, D30: 0.29 }),
  );
  await recalculate(controls);
});

const funcs = [
  "SUM",
  "COUNT",
  "AVERAGE",
  "MIN",
  "MAX",
  "MEDIAN",
  "PRODUCT",
  "SUMSQ",
  "GEOMEAN",
  "HARMEAN",
  "VAR.S",
  "STDEV.S",
  "DEVSQ",
  "AVEDEV",
  "AVERAGEA",
  "MINA",
  "MAXA",
  "VARA",
  "STDEVA",
];
// Direct inputs are converted. Standard statistics ignore logical and text
// cells in references; A-functions count them with their own conversion.
function stats(direct, reference) {
  const v = direct === undefined ? [10, 90] : [10, 90, direct];
  const a = v.concat(reference);
  const sum = (xs) => xs.reduce((s, x) => s + x, 0);
  const mean = (xs) => sum(xs) / xs.length;
  const dev = (xs) => sum(xs.map((x) => (x - mean(xs)) ** 2));
  const variance = (xs) => dev(xs) / (xs.length - 1);
  const product = v.reduce((p, x) => p * x);
  return [
    sum(v),
    v.length,
    mean(v),
    Math.min(...v),
    Math.max(...v),
    v.length === 2 ? 50 : [...v].sort((x, y) => x - y)[1],
    product,
    sum(v.map((x) => x * x)),
    product ? product ** (1 / v.length) : "#NUM!",
    product ? v.length / sum(v.map((x) => 1 / x)) : "#NUM!",
    variance(v),
    Math.sqrt(variance(v)),
    dev(v),
    mean(v.map((x) => Math.abs(x - mean(v)))),
    mean(a),
    Math.min(...a),
    Math.max(...a),
    variance(a),
    Math.sqrt(variance(a)),
  ];
}

for (const [title, inputs] of [
  ["logical", ["A4", "(A4)", "A4:A4", 'INDIRECT("A4")', "INDEX(A4:A5,1)", "TRUE", '"400"', '"bad"']],
  ["text", ["A5", "(A5)", "A5:A5", 'INDIRECT("A5")', "INDEX(A4:A5,2)", '"TRUE"', "FALSE", '{TRUE,"400"}']],
  [
    "constants",
    [
      "{TRUE}",
      "{FALSE}",
      '{"400"}',
      '{TRUE,FALSE,"400"}',
      '{TRUE;"400"}',
      "{true}",
      "{ false }",
      '{ "TRUE" }',
    ],
  ],
])
  test("Statistics / typed arguments / " + title, async (t) => {
    const { s, formula, want, bytes } = fixture();
    s.getCell("A1").value = 10;
    s.getCell("A2").value = 90;
    s.getCell("A4").value = true;
    s.getCell("A5").value = "400";
    for (const [j, x] of inputs.entries()) {
      let results;
      if (x === '"bad"' || x === '"TRUE"') results = funcs.map((f) => (f === "COUNT" ? 2 : "#VALUE!"));
      else if (x === "TRUE" || x === "FALSE" || x === '"400"')
        results = stats(x === '"400"' ? 400 : Number(x === "TRUE"), []);
      else if (x.startsWith("{"))
        results = stats(
          undefined,
          x
            .slice(1, -1)
            .split(/[,;]/)
            .map((y) => Number(y.trim().toUpperCase() === "TRUE")),
        );
      else results = stats(undefined, [Number(title === "logical")]);
      funcs.forEach((fn, i) =>
        formula(String.fromCharCode(66 + j) + (i + 1), fn + "(A1:A2," + x + ")", results[i]),
      );
    }
    formula("J1", 'IFERROR(MEDIAN(A1:A2,"bad"),-1)', -1);
    formula("J2", 'SUM(A1:A2,{"TRUE","FALSE"})', 100);
    formula("J3", "SUM(A1:A2,{1,TRUE;2,FALSE})", 103);
    const e = await openEditor(t, bytes, "coerce-" + title);
    await e.cycle(want, (cells) => {
      check(cells, want);
      assert.equal(cells.J3.f, "SUM(A1:A2,{1,TRUE;2,FALSE})");
    });
    if (title !== "constants") {
      await e.edit(title === "logical" ? "A4" : "A5", "42");
      await e.cycle({ B1: 142, C1: 142, D1: 142, E1: 142, F1: 142, B2: 3, B6: 42, J1: -1 }, (cells) =>
        saved(cells, "B6", 42),
      );
    }
  });

// Independent forward instalment schedule and direct discount sum. Neither
// uses the production closed-form balance or its cumulative interest code.
function schedule(rate, n, pv, fv, type) {
  // The fixture rates have at most 15 places. Carry 40 fractional digits
  // through all 360 steps, independently of JS floating-point arithmetic.
  const unit = 10n ** 40n,
    r = BigInt(Math.round(rate * 1e15)) * 10n ** 25n;
  const value = (x) => Number(x) / 1e40;
  let annuity = 0n,
    discount = unit;
  for (let i = 0; i < n; i++) {
    if (type) annuity += discount;
    discount = (discount * unit) / (unit + r);
    if (!type) annuity += discount;
  }
  let balance = BigInt(pv) * unit;
  const p = (-(balance + BigInt(fv) * discount) * unit) / annuity;
  const interest = [],
    principal = [];
  for (let i = 1; i <= n; i++) {
    const charge = type && i === 1 ? 0n : (-balance * r) / unit;
    interest.push(value(charge));
    principal.push(value(p - charge));
    balance += p - charge;
  }
  return { interest, principal, p: value(p) };
}
for (const type of [0, 1])
  test("Finance / instalments and small rates / timing " + type, async (t) => {
    const { s, formula, want, bytes } = fixture();
    const amounts = [1e-15, 1e-12, 1e-9, 0.01, -1e-10, 0, 0.0075];
    const total = (arr, n) => arr.slice(0, n).reduce((a, x) => a + x, 0);
    for (const [index, r] of amounts.entries()) {
      const col = String.fromCharCode(66 + index),
        n = 360,
        pv = 120000;
      s.getCell(col + "1").value = r;
      const { p, interest, principal } = schedule(r, n, pv, 0, type);
      const args = col + "1," + n + "," + pv,
        end = ",0," + type + ")";
      const entries = [
        ["PMT(" + args + end, p],
        ["IPMT(" + col + "1,2,360,120000" + end, interest[1]],
        ["PPMT(" + col + "1,2,360,120000" + end, principal[1]],
        ["IPMT(" + col + "1,360,360,120000" + end, interest.at(-1)],
        ["PPMT(" + col + "1,360,360,120000" + end, principal.at(-1)],
        ["NPER(" + col + "1," + col + "2,120000" + end, 360],
        ["FV(" + col + "1,360," + col + "2,120000," + type + ")", 0],
        ["RATE(360," + col + "2,120000" + end, r],
        ["PV(" + col + "1,360," + col + "2" + end, pv],
        ...[12, 360].flatMap((count) => [
          ["CUMIPMT(" + args + ",1," + count + "," + type + ")", r > 0 ? total(interest, count) : "#NUM!"],
          ["CUMPRINC(" + args + ",1," + count + "," + type + ")", r > 0 ? total(principal, count) : "#NUM!"],
        ]),
        [
          "CUMIPMT(" + args + ",13,24," + type + ")",
          r > 0 ? total(interest, 24) - total(interest, 12) : "#NUM!",
        ],
        [
          "CUMPRINC(" + args + ",13,24," + type + ")",
          r > 0 ? total(principal, 24) - total(principal, 12) : "#NUM!",
        ],
      ];
      entries.forEach(([expr, v], i) => formula(col + (i + 2), expr, v));
    }
    const e = await openEditor(t, bytes, "small-rates-" + type);
    await e.cycle(want, (cells) => {
      check(cells, want);
      for (const col of "BCD") {
        const r = amounts[col.charCodeAt(0) - 66];
        for (const row of [3, 5, 11, 13, 15]) {
          const k = col + row;
          assert.ok(+cells[k].v < 0 && Math.abs(+cells[k].v / want[k] - 1) < 1e-9, k + " incorrect interest");
        }
        assert.ok(Math.abs(+cells[col + "9"].v - r) < 1e-17);
      }
      assert.equal(+cells.G9.v, 0);
    });
    await e.edit("C1", "0");
    await e.display({ C3: 0, C9: 0, C11: "#NUM!", C12: "#NUM!" });
    await e.edit("C1", "0.01");
    await e.cycle({ C2: want.E2, C11: want.E11, C12: want.E12 }, (cells) => saved(cells, "C13", want.E13));
  });

test("Payments / published Excel examples and safe limits of large powers", async (t) => {
  const { s, formula, want, bytes } = fixture();
  for (const [i, [expr, n]] of [
    ["ROUND(PMT(0.08/12,10,10000),2)", -1037.03],
    ["ROUND(PMT(0.08/12,10,10000,,1),2)", -1030.16],
    ["ROUND(FV(0.06/12,10,-200,-500,1),2)", 2581.4],
    ["ROUND(NPER(0.12/12,-100,-1000,10000,1),7)", 59.6738657],
    ["ROUND(RATE(48,-200,8000)*1200,2)", 9.24],
    ["ROUND(CUMIPMT(0.09/12,360,125000,13,24,0),5)", -11135.23213],
    ["ROUND(CUMPRINC(0.09/12,360,125000,13,24,0),7)", -934.1071234],
    ["CUMIPMT(0.09/12,360,125000,1,1,0)", -937.5],
  ].entries())
    formula("A" + (i + 1), expr, n);
  const portable = { ...want };
  for (const timing of [0, 1]) {
    const col = timing ? "C" : "B";
    // 1.5 ** 2000 overflows, while the payment and remaining principal
    // are representable. Check their individual values at both ends.
    const factor = 1 + timing / 2;
    const cases = [
      ["PMT(0.5,2000,120000,0," + timing + ")", -60000 / factor],
      ["PV(0.5,2000,-300,0," + timing + ")", 600 * factor],
      ["IPMT(0.5,2000,2000,120000,0," + timing + ")", -20000 / factor],
      ["PPMT(0.5,2000,2000,120000,0," + timing + ")", -40000 / factor],
      ["CUMPRINC(0.5,2000,120000,1,2000," + timing + ")", -120000],
      ["CUMIPMT(0.5,2000,120000,1,2000," + timing + ")", 120000 - 120000000 / factor],
      ["FV(0.5,2000,-300,120000," + timing + ")", "#NUM!"],
      ["RATE(2000," + col + "1,120000,0," + timing + ")", 0.5],
    ];
    cases.forEach(([x, n], i) => formula(col + (i + 1), x, n));
  }
  const e = await openEditor(t, bytes, "loan-controls");
  await e.cycle(want, async (cells, { zip }) => {
    check(cells, want);
    await recalculate([{ zip, values: portable }]);
  });
});

test("Fixed decimals / grid, TEXT and grouped results never append digits to an exponent", async (t) => {
  const { s, formula, want, bytes } = fixture();
  const fmt = "0.000000000000";
  for (const col of ["A", "B", "C"]) s.getColumn(col).width = 40;
  s.getCell("A1").value = 1e-12;
  s.getCell("A1").numFmt = fmt;
  const displays = [
    ["A1", fmt, "0.000000000001"],
    ["-A1", fmt, "-0.000000000001"],
    ["-A1", fmt + ";[Red](" + fmt + ")", "(0.000000000001)"],
    ["A1", fmt + "%", "0.000000000100%"],
    ["A1", "0.00E+00", "1.00E-12"],
    ["A1", "0.00", "0.00"],
    ["A1*100000", "0.00##########", "0.0000001"],
    ["1E21", "#,##0.00", "1,000,000,000,000,000,000,000.00"],
    ["A1", '"Rate;"' + fmt, "Rate;0.000000000001"],
  ];
  const expected = { A1: displays[0][2] };
  for (const [i, [expr, mask, text]] of displays.entries()) {
    const row = i + 1;
    s.getCell("B" + row).value = { formula: expr };
    s.getCell("B" + row).numFmt = mask;
    expected["B" + row] = text;
    formula("C" + row, 'TEXT(B' + row + ',"' + mask.replaceAll('"', '""') + '")', text);
  }
  formula("C10", "FIXED(A1,12)", "0.000000000001");
  formula("C11", "FIXED(12345.67891,5)", "12,345.67891");
  formula("C12", "DOLLAR(-A1,12)", "($0.000000000001)");
  const e = await openEditor(t, bytes, "small-decimals");
  await e.cycle({ ...expected, ...want }, (cells) => {
    check(cells, want);
    for (const k of ["A1", "B1", "B2", "B4"]) {
      assert.equal(cells[k].t, "n");
      assert.equal(+cells[k].v, k === "B2" ? -1e-12 : 1e-12);
    }
  });
});
