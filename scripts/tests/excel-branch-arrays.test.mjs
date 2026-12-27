import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { doc, openEditor, saved, press, inspect } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { functionSpelling, invalidFunctionSpelling } from "../../src/modules/formula/function-spelling.js";

async function make(forms, blocker = false) {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales"),
    t = w.addWorksheet("Rates");
  for (const sheet of [s, t]) {
    for (const [c, data] of Object.entries({
      A: [1, 2, 3, 4],
      B: [1, "=NA()", 3, "=1/0"],
      C: [10, 20, 30, 40],
      D: [1, 0, 3, 0],
    }))
      data.forEach(
        (v, i) => (sheet.getCell(c + (i + 2)).value = typeof v === "number" ? v : { formula: v.slice(1) }),
      );
    sheet.getCell("A1").value = "B2:B5";
  }
  if (blocker) s.getCell("E3").value = 777;
  for (const [k, formula] of Object.entries(forms)) s.getCell(k).value = { formula };
  return w.xlsx.writeBuffer();
}
function verify(cells, forms, want) {
  for (const [k, v] of Object.entries(want)) {
    saved(cells, k, v, !!forms[k]);
    if (!forms[k]) continue;
    const f = cells[k].f;
    assert.doesNotMatch(f, /\bCWS[A-Z]+\(/, k);
    assert.equal(invalidFunctionSpelling(f), undefined, k + " " + f);
    const native = forms[k].replace(/([A-Z]+\d+)#/g, "_xlfn.ANCHORARRAY($1)");
    assert.equal(f, functionSpelling(native, "xlsx"), k);
  }
}

const motion = {
  E1: "IFERROR(OFFSET(C2,0,0,A5,1),-1)",
  F1: "IFNA(INDIRECT(A1),0)",
  G1: "IF(D2,OFFSET(C2,0,0,A5,1),99)",
  H1: "1+CHOOSE(D2+1,99,OFFSET(C2,0,0,A5,1))",
  I1: "IFERROR(SUM(OFFSET(C2,0,0,A5,1)),0)",
  J1: "IFERROR(1,OFFSET(C2,0,0,A5,1))",
  K1: "IF(FALSE,INDIRECT(A1),123)",
  L1: "IFNA(2,INDIRECT(A1))",
  M1: "IFERROR(1/0,OFFSET(C2,0,0,A5,1))",
  N1: "IFERROR(10,INDIRECT(A1))",
};
for (const c of "EFGHIJKLMN") {
  motion[c + "7"] = "IFERROR(ROWS(" + c + "1#),-1)";
  motion[c + "8"] = "SUM(IFERROR(" + c + "1#,0))";
}
function changes(height, enabled = true) {
  const want = {},
    stale = {},
    nums = [10, 20, 30, 40].slice(0, height),
    sum = nums.reduce((a, b) => a + b);
  const outputs = {
    E: nums,
    F: [1, 0, 3, "#DIV/0!"],
    G: enabled ? nums : 99,
    H: enabled ? nums.map((x) => x + 1) : 100,
    I: sum,
    J: 1,
    K: 123,
    L: 2,
    M: nums,
    N: 10,
  };
  for (const [c, v] of Object.entries(outputs)) {
    const spill = Array.isArray(v),
      data = spill ? v : [v];
    data.forEach((value, i) => (want[c + (i + 1)] = value));
    for (let i = data.length + 1; i <= 4; i++) stale[c + i] = undefined;
    want[c + "7"] = spill ? data.length : -1;
    want[c + "8"] = spill ? data.reduce((a, b) => a + (typeof b === "number" ? b : 0), 0) : 0;
  }
  return { want, stale };
}
test("Rebinding selected ranges through singleton, inactive and restored branches", async (t) => {
  const e = await openEditor(t, () => make(motion), "change-branch-size");
  const round = (height, enabled = true) => {
    const { want, stale } = changes(height, enabled);
    return e.cycle({ ...want, ...stale }, (cells) => {
      verify(cells, motion, want);
      for (const k of Object.keys(stale)) assert.equal(cells[k]?.v, undefined, k);
    });
  };
  await round(4);
  await e.edit("A5", "2");
  await round(2);
  await e.edit("A5", "1");
  await round(1);
  await e.edit("D2", "0");
  await round(1, false);
  await e.edit("A5", "4");
  await round(4, false);
  await e.edit("D2", "1");
  await e.display(changes(4).want);
  await press(e, "Control+z");
  await e.display(changes(4, false).want);
  await press(e, "Control+y");
  await round(4);
});
test("Blocked computed branch keeps occupied cells, reports failure and regrows after clearing", async (t) => {
  const forms = { E1: "IFERROR(INDIRECT(A1),0)", G1: "IFERROR(ROWS(E1#),-1)", G2: "SUM(E1:E4)" };
  const e = await openEditor(t, () => make(forms, true), "blocked-branch");
  await e.display({ E1: "#SPILL!", E3: 777, G1: -1 });
  const raw = await e.save();
  const warning = e.prompts.shift();
  assert.match(warning, /Sales!E1/);
  const { cells } = await inspect(raw);
  saved(cells, "E3", 777, false);
  assert.equal(cells.E1.v, undefined);
  await e.sel("E3");
  await press(e, "Delete");
  const want = { E1: 1, E2: 0, E3: 3, E4: 0, G1: 4, G2: 4 };
  await e.cycle(want, (c) => verify(c, forms, want));
  await e.edit("A1", "C2:C5");
  await e.display({ E1: 10, E2: 20, E3: 30, E4: 40, G1: 4, G2: 100 });
  await e.edit("A1", "Rates!B2:B5");
  await e.cycle(want, (c) => verify(c, forms, want));
});
test("Nested INDEX distinguishes a computed array from an invalid location", async (t) => {
  const forms = {
    E1: "SUM(INDEX(INDEX({10;20;30},0),0))",
    E2: "INDEX(INDEX({10;20;30},0),2)",
    E3: "ISREF(INDEX({10;20;30},2))",
    E4: "SUM(INDEX(INDEX({10;20;30},4),1))",
    E5: 'INDEX(INDEX(INDIRECT("NoSuchRef"),0),1)',
    E6: "INDEX(INDEX(B2:B5,0),2)",
    E7: "ROW(INDEX(INDEX(B2:B5,0),2))",
    E8: "SUM(INDEX(INDEX(IFERROR(INDIRECT(A1),0),0),0))",
    E9: "IFERROR(INDEX(INDEX(IFERROR(INDIRECT(A1),0),0),7),-1)",
    E10: "1+IFERROR(SUM(B2:B5),0)",
    E11: "IFERROR(ROWS(E10#),-1)",
    E12: '"IFERROR(INDIRECT(A1),0)"',
    E13: "IFERROR(ROWS(E12#),-1)",
  };
  const want = {
    E1: 60,
    E2: 20,
    E3: false,
    E4: "#REF!",
    E5: "#REF!",
    E6: "#N/A",
    E7: 3,
    E8: 4,
    E9: -1,
    E10: 1,
    E11: -1,
    E12: "IFERROR(INDIRECT(A1),0)",
    E13: -1,
  };
  const e = await openEditor(t, () => make(forms), "nested-value-index");
  await e.cycle(want, (c) => verify(c, forms, want));
});
const unavailable = "#N/A",
  div = "#DIV/0!";
const raw = [1, unavailable, 3, div],
  both = [1, 20, 3, 40],
  only = [1, 20, 3, div],
  zeroed = [1, 0, 3, 0],
  plus = [2, 1, 4, 1];
const referenceSources = [
  "B2:B5",
  "(B2:B5)",
  "Rates!B2:B5",
  "OFFSET(B2,0,0,4)",
  "INDEX(B2:B5,0)",
  "INDIRECT(A1)",
  "IF(TRUE,B2:B5,0)",
  "CHOOSE(1,B2:B5,0)",
  "LET(z,B2:B5,z)",
  "VSTACK(B2:B3,B4:B5)",
];
const computedSources = [
  "B2:B5",
  "INDIRECT(A1)",
  "OFFSET(B2,0,0,4,1)",
  "OFFSET(B2,0,0,A5,1)",
  "INDEX(INDIRECT(A1),0)",
  'INDIRECT("B2:B5")',
  'INDIRECT("Rates!"&A1)',
  "IF(TRUE,INDIRECT(A1),99)",
  "CHOOSE(1,INDIRECT(A1),99)",
  "LET(z,INDIRECT(A1),z)",
];
const reductions = {
  base: ["@", raw],
  handled: ["IFERROR(@,C2:C5)", both],
  onlyna: ["IFNA(@,C2:C5)", only],
  double: ["IFERROR(IFNA(@,C2:C5),-1)", [1, 20, 3, -1]],
  nested: ["IFNA(IFERROR(@,C2:C5),-1)", both],
  math: ["IFERROR(@*2,C2:C5)", [2, 20, 6, 40]],
  zero: ["IFERROR(@,0)", zeroed],
  na: ["IFNA(@,0)", [1, 0, 3, div]],
};
const outputs = {
  result: ["IFERROR(@,C2:C5)", both],
  partial: ["IFNA(@,C2:C5)", only],
  constant: ["IFERROR(@,0)", zeroed],
};
const computed = {
  catchall: ["IFERROR(@,0)", zeroed],
  catchna: ["IFNA(@,0)", [1, 0, 3, div]],
  select: ["IF(TRUE,@,0)", raw],
  choose: ["CHOOSE(2,0,@)", raw],
  fallback: ["IFERROR(1/0,@)", raw],
  ifnaFallback: ["IFNA(NA(),@)", raw],
  numbers: ["IFERROR(@+C2,0)", [11, 0, 13, 0]],
  matched: ["IFERROR(@,OFFSET(C2,0,0,4))", both],
  branchMath: ["IFERROR(@,0)+1", plus],
  mathBranch: ["1+IFERROR(@,0)", plus],
  operator: ["@+0", raw],
  coords: ["IF(ISERROR(@),0,@)", zeroed],
  calculated: ["IFERROR(@,IF(A2=1,10,20))", [1, 10, 3, 10]],
  indexAll: ["INDEX(IFERROR(@,0),0)", zeroed],
};
const readers = [
  "SUM(@)",
  "SUM(IFERROR(@,0))",
  "SUM(IFNA(@,0))",
  "COUNT(@)",
  "COUNTA(@)",
  "ROWS(@)",
  "COLUMNS(@)",
  "SUMPRODUCT(@)",
  "SUMPRODUCT(--ISNA(@))",
  "SUMPRODUCT(--ISERROR(@))",
  "SUMPRODUCT(--ISNUMBER(@))",
  "SUM(IFERROR(@+1,0))",
  "SUM(INDEX(@,2,1))",
  "SUM(INDEX(@,4,1))",
  "SUM(INDEX(@,0,1))",
  "SUMPRODUCT(IFERROR(@,0),{1;2;3;4})",
];

function columnChecks(values) {
  const numbers = values.filter((v) => typeof v === "number"),
    firstError = values.find((v) => typeof v === "string");
  const sum = numbers.reduce((a, b) => a + b),
    total = firstError ?? sum;
  const weighted = values.reduce((a, b, i) => a + (typeof b === "number" ? (i + 1) * b : 0), 0);
  return [
    total,
    sum,
    values.includes(div) ? div : sum,
    numbers.length,
    4,
    4,
    1,
    total,
    values.includes(unavailable) ? 1 : 0,
    4 - numbers.length,
    numbers.length,
    sum + numbers.length,
    values[1],
    values[3],
    total,
    weighted,
  ];
}
// Keep the native formulas for all scalar readers. For spill readers only,
// compare to the anchor's checked range in a disposable Calc copy. Clear
// every follower so a saved value cannot hide a failed array calculation.
async function checkRecalculation(zip, forms, cells, want, roots) {
  if (roots.length) {
    const path = "xl/worksheets/sheet1.xml";
    const xml = doc(await zip.file(path).async("text"));
    for (const c of roots) {
      for (let i = 2; i <= 4; i++) xml.querySelector('c[r="' + c + i + '"]').remove();
    }
    let count = 0;
    for (const f of xml.querySelectorAll("sheetData c f")) {
      if (!f.textContent.includes("ANCHORARRAY(")) continue;
      f.textContent = f.textContent.replace(/_xlfn\.ANCHORARRAY\(([A-Z]+\d+)\)/g, (_, ref) => {
        assert.ok(cells[ref]?.ref, ref);
        count++;
        return cells[ref].ref;
      });
    }
    assert.equal(count, roots.length * 5);
    zip.file(path, xml.documentElement.outerHTML);
  }

  // For a SUM over both source errors, Calc can choose either error.
  // Check the individual error paths strictly by replacing one input
  // at a time in two more workbooks. Keep singleton selectors exact.
  const values = {},
    mixed = [];
  for (const a of Object.keys(forms)) {
    const row = Number(a.slice(1));
    const whole = roots.length ? row === 14 : row === 1 || row === 15;
    if (whole && want[a] === unavailable) mixed.push(a);
    else values[a] = want[a];
  }
  const cases = [
    {
      zip,
      values,
      verify(result) {
        for (const a of mixed) {
          assert.equal(result[a].t, "e", a);
          assert.ok([div, unavailable].includes(result[a].v), a + " " + result[a].v);
        }
        for (const c of roots) {
          for (let i = 2; i <= 4; i++) saved(result, c + i, want[c + i], false);
        }
      },
    },
  ];
  if (mixed.length) {
    const source = await zip.generateAsync({ type: "nodebuffer" });
    for (const [position, error] of [
      ["B3", div],
      ["B5", unavailable],
    ]) {
      const copy = await JSZip.loadAsync(source);
      for (const part of copy.file(/^xl\/worksheets\/sheet\d+\.xml$/)) {
        const xml = doc(await part.async("text"));
        const c = xml.querySelector('c[r="' + position + '"]');
        c.removeAttribute("t");
        c.querySelector("f").remove();
        c.querySelector("v").textContent = "5";
        copy.file(part.name, xml.documentElement.outerHTML);
      }
      cases.push({ zip: copy, values: Object.fromEntries(mixed.map((a) => [a, error])) });
    }
  }
  await recalculate(cases);
}

for (const [name, [template, values]] of Object.entries({ ...reductions, ...outputs, ...computed })) {
  test("Conditional array / " + name, async (t) => {
    const forms = {},
      want = {},
      roots = [];
    const sources = name in computed ? computedSources : referenceSources;
    const results = columnChecks(values);
    sources.forEach((source, index) => {
      const c = String.fromCharCode(69 + index);
      const expression = template.replaceAll("@", source);
      function add(row, formula, value) {
        forms[c + row] = formula;
        want[c + row] = value;
      }
      if (name in reductions) {
        readers.forEach((op, j) => add(j + 1, op.replace("@", expression), results[j]));
        return;
      }
      roots.push(c);
      forms[c + "1"] = expression;
      values.forEach((value, i) => (want[c + (1 + i)] = value));
      [5, 6, 1, 3, 0].forEach((j, i) => add(i + 8, readers[j].replace("@", c + "1#"), results[j]));
      if (name in computed) {
        add(13, readers[1].replace("@", expression), results[1]);
        add(14, readers[14].replace("@", expression), results[14]);
        add(15, "SUM(INDEX(" + expression + ",3,1))", values[2]);
        add(16, "SUM(IFERROR(INDEX(" + expression + ",0,1),0))", results[1]);
      }
    });
    const e = await openEditor(t, () => make(forms), "conditional-" + name);
    await e.cycle(want, async (cells, { zip }) => {
      verify(cells, forms, want);
      for (const c of roots) assert.equal(cells[c + 1].ref, c + "1:" + c + "4", c);
      await checkRecalculation(zip, forms, cells, want, roots);
    });
  });
}
