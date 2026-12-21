import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, press } from "./helpers/excel-editor.mjs";
import { sample, verify, verifyRecalculation } from "./helpers/excel-array-results.mjs";
import { scalarArrayFormula } from "../../src/modules/formula/array-context.js";
const rows = [
  [11, 210, 3],
  [12, 50, 7],
  [13, 130, 4],
  [14, 380, 1],
  [15, 160, 6],
];
const cases = {
  cond: {
    D1: "SUMIF(A1:A5,{15;11;14},B1:B5)",
    E1: "COUNTIF(A1:A5,{15,11,14,19})",
    E3: 'SUMIFS(B1:B5,A1:A5,{15;11;14},C1:C5,{">0",">2",">5"})',
    H3: "AVERAGEIF(A1:A5,{15;11;14},B1:B5)",
    D8: "SUMIF(A1:A5,A8:A10,B1:B5)",
    E8: 'COUNTIFS(A1:A5,A8:A10,C1:C5,{">0",">2",">5"})',
    H8: "SUMIFS(B1:B5,A1:A5,A8:A10)",
    D12: "SUM(D1#)",
    E12: "SUM(E3#)",
    F12: "SUM(SUMIF(A1:A5,{15;11;14},B1:B5))",
    G12: "SUM(D8#)",
    H12: "SUM(H8#)",
  },
  switcher: {
    D1: "IF(A1:A5>12,B1:B5,C1:C5)",
    E1: "IFS(A1:A5>13,B1:B5,A1:A5>11,C1:C5,TRUE,0)",
    F1: "SWITCH(A1:A5,11,1,12,2,13,3,0)",
    G1: "IFERROR(60/(C1:C5-1),0)",
    H1: "IFNA(XMATCH(A8:A10,A1:A5),0)",
    D7: "IF({1,0},B1:B5,C1:C5)",
    F7: "IFERROR({1,2;3,4}/0,{5,6;7,8})",
    D13: "SUM(D1#)",
    E13: "SUM(E1#)",
    F13: "SUM(F1#)",
    G13: "SUM(G1#)",
    H13: "SUM(H1#)",
  },
  limits: {
    D1: 'MAXIFS(B1:B5,C1:C5,{">2";">4";">9"})',
    E1: 'MINIFS(B1:B5,C1:C5,{">2";">4";">9"})',
    F1: 'AVERAGEIFS(B1:B5,C1:C5,{">2";">4";">9"})',
    G1: 'COUNTIFS(C1:C5,{">2";">4";">9"})',
    H1: 'SUMIFS(B1:B5,C1:C5,{">2";">4";">9"})',
    D6: "COUNTIF(A1:A5,A8:A10)",
    E6: "AVERAGEIF(A1:A5,A8:A10,B1:B5)",
    F6: "AVERAGEIFS(B1:B5,A1:A5,A8:A10)",
    G6: "MINIFS(B1:B5,A1:A5,A8:A10)",
    H6: "MAXIFS(B1:B5,A1:A5,A8:A10)",
    D12: "SUM(D1#)",
    E12: "SUM(E1#)",
    F12: "SUM(IFERROR(F1#,0))",
    G12: "SUM(G1#)",
    H12: "SUM(H1#)",
  },
  branches: {
    D1: "IFS(A1:A5=12,1000,A1:A5<14,B1:B5)",
    E1: "SWITCH(A1:A5,11,B1:B5,13,C1:C5,15,99)",
    F1: "IFS({TRUE,FALSE},B1:B5,TRUE,C1:C5)",
    D7: "SWITCH({1,2},1,B1:B5,2,C1:C5)",
    F7: "IFS(A1:A5>13,{10,20},TRUE,{30,40})",
    D13: "SUM(IFNA(D1#,0))",
    E13: "SUM(IFNA(E1#,0))",
    F13: "SUM(F1#)",
    G13: "SUM(D7#)",
    H13: "SUM(F7#)",
  },
  matrix: {
    D1: 'SUMIFS(B1:B5,C1:C5,{">0";">1";">4"},A1:A5,{"<12","<14","<16"})',
    D6: 'COUNTIFS(C1:C5,{">0";">1";">4"},A1:A5,{"<12","<14","<16"})',
    G1: "SUMIFS(B1:B5,A1:A5,{11;12;13},C1:C5,{3;7})",
    H1: "COUNTIFS(A1:A5,{11;12;13},C1:C5,{3;7})",
    G6: 'COUNTIF(C1:C5,">"&{0;2;5})',
    H6: 'SUMIF(C1:C5,">"&{0;2;5},B1:B5)',
    D11: "SUM(D1#)",
    D12: "SUM(D6#)",
    F11: "SUM(G6#)",
    G11: "SUM(H6#)",
  },
  dynamic: {
    D1: "SUMIF(A1:A5,SEQUENCE(5,1,11),B1:B5)",
    E1: "SUMIF(A1:A5,FILTER(A1:A5,C1:C5>3),B1:B5)",
    F1: "SUMIF(A1:A5,{15;11;14},INDEX(B1:B5,A9-10))",
    G1: "COUNTIF(A1:A5,{11,19;15,14})",
    D7: "SUMIF(A1:A5,{11,19;15,14},B1:B5)",
    F7: "SUMIFS(B1:B5,A1:A5,TAKE(A8:A10,2))",
    G7: "SUMIF(A1:A5,11,B1:B5)",
    H7: 'SUMIFS(B1:B5,C1:C5,">4")',
    D13: "SUM(D1#)",
    E13: "SUM(E1#)",
    F13: "SUM(F1#)",
    G13: "SUM(G1#)",
    H13: "SUM(D7#)",
  },
  controls: {
    D1: "SUM(SUMIF(A1:A5,{15;11;14},B1:B5))",
    D2: "SUM(COUNTIFS(A1:A5,A8:A10))",
    D3: "SUM(SUMIFS(B1:B5,A1:A5,A8:A10))",
    D4: "SUM(AVERAGEIF(A1:A5,A8:A10,B1:B5))",
    D5: "SUM(INDEX(B1:B5,XMATCH({15;11;14},A1:A5)))",
    D6: "SUM(INDEX(B1:B5,{3;1;5}))",
    D7: "SUM(INDEX(A1:C5,2,{2,3}))",
    D8: "SUM(IFS(A1:A5>13,B1:B5,TRUE,0))",
    D9: "SUM(SWITCH(A1:A5,11,2,12,4,13,6,0))",
    E1: "SUMIF(A1:A5,A8,B1:B5)",
    E2: "COUNTIFS(A1:A5,11)",
    E3: "SUMIFS(B1:B5,A1:A5,A9)",
    E4: "AVERAGEIF(A1:A5,12,B1:B5)",
    E5: "SUM(INDEX(B1:B5,MATCH(12,A1:A5,0)))",
    E6: "SUM(INDEX(B1:B5,3))",
    E7: "SUM(INDEX(A1:C5,2,0))",
    E8: "IFS(A1=11,7,TRUE,1/0)",
    E9: "SWITCH(A1,11,7,12,1/0,2)",
  },
};
async function make(forms, extra = {}) {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (const row of rows) s.addRow(row);
  extra = { A8: 15, A9: 11, A10: 14, ...extra };
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = {
      formula: f
        .replace(/\b(SORT|FILTER)\(/g, "_xlfn._xlws.$1(")
        .replace(/\b(MAXIFS|MINIFS|SWITCH|IFS|XMATCH|IFNA|SEQUENCE|TAKE)\(/g, "_xlfn.$1(")
        .replace(/([A-H]\d+)#/g, "_xlfn.ANCHORARRAY($1)"),
    };
  return book.xlsx.writeBuffer();
}
const NA = "#N/A",
  DIV = "#DIV/0!";
const byOrder = [160, 210, 380];
const expected = {
  cond: {
    D1: byOrder,
    E1: [[1, 1, 1, 0]],
    E3: [
      [160, 160, 160],
      [210, 210, 0],
      [380, 0, 0],
    ],
    H3: byOrder,
    D8: byOrder,
    E8: [
      [1, 1, 1],
      [1, 1, 0],
      [1, 0, 0],
    ],
    H8: byOrder,
    D12: 750,
    E12: 1280,
    F12: [750],
    G12: 750,
    H12: 750,
  },
  switcher: {
    D1: [3, 7, 130, 380, 160],
    E1: [0, 7, 4, 380, 160],
    F1: [1, 2, 3, 0, 0],
    G1: [30, 10, 20, 0, 12],
    H1: [5, 1, 4],
    D7: [
      [210, 3],
      [50, 7],
      [130, 4],
      [380, 1],
      [160, 6],
    ],
    F7: [
      [5, 6],
      [7, 8],
    ],
    D13: 680,
    E13: 551,
    F13: 6,
    G13: 72,
    H13: 10,
  },
  limits: {
    D1: [210, 160, 0],
    E1: [50, 50, 0],
    F1: [137.5, 105, DIV],
    G1: [4, 2, 0],
    H1: [550, 210, 0],
    D6: [1, 1, 1],
    E6: byOrder,
    F6: byOrder,
    G6: byOrder,
    H6: byOrder,
    D12: 370,
    E12: 100,
    F12: [242.5],
    G12: 6,
    H12: 760,
  },
  branches: {
    D1: [210, 1000, 130, NA, NA],
    E1: [210, NA, 4, NA, 99],
    F1: [
      [210, 3],
      [50, 7],
      [130, 4],
      [380, 1],
      [160, 6],
    ],
    D7: [
      [210, 3],
      [50, 7],
      [130, 4],
      [380, 1],
      [160, 6],
    ],
    F7: [
      [30, 40],
      [30, 40],
      [30, 40],
      [10, 20],
      [10, 20],
    ],
    D13: [1340],
    E13: [313],
    F13: 951,
    G13: 951,
    H13: 270,
  },
  matrix: {
    D1: [
      [210, 390, 930],
      [210, 390, 550],
      [0, 50, 210],
    ],
    D6: [
      [1, 3, 5],
      [1, 3, 4],
      [0, 1, 2],
    ],
    G1: [210, 50, NA],
    H1: [1, 1, NA],
    G6: [5, 4, 2],
    H6: [930, 550, 210],
    D11: 2940,
    D12: 20,
    F11: 11,
    G11: 1690,
  },
  dynamic: {
    D1: [210, 50, 130, 380, 160],
    E1: [50, 130, 160],
    F1: byOrder,
    G1: [
      [1, 0],
      [1, 1],
    ],
    D7: [
      [210, 0],
      [160, 380],
    ],
    F7: [160, 210],
    G7: 210,
    H7: 210,
    D13: 930,
    E13: 340,
    F13: 750,
    G13: 3,
    H13: 750,
  },
  controls: {
    D1: [750],
    D2: [3],
    D3: [750],
    D4: [750],
    D5: [750],
    D6: [500],
    D7: [57],
    D8: [540],
    D9: [12],
    E1: 160,
    E2: 1,
    E3: 210,
    E4: 50,
    E5: 50,
    E6: 130,
    E7: 69,
    E8: 7,
    E9: 7,
  },
};
const forms = {
  D1: "SUMIFS(B1:B5,A1:A5,TAKE(A8:A10,H1),C1:C5,TAKE(B8:C8,1,H2))",
  D6: "SUM(D1#)",
  F1: "IFERROR(ROWS(D1#),-1)",
  F2: "IFERROR(COLUMNS(D1#),-1)",
  F3: "SUM(SUMIF(A1:A5,TAKE(A8:A10,H1),B1:B5))",
};
const setup = { H1: 3, H2: 2, B8: ">0", C8: ">2" };
const steps = [
  [
    null,
    null,
    [
      [160, 160],
      [210, 210],
      [380, 0],
    ],
    1120,
    750,
  ],
  [
    "A8",
    "12",
    [
      [50, 50],
      [210, 210],
      [380, 0],
    ],
    900,
    640,
  ],
  [
    "B2",
    "70",
    [
      [70, 70],
      [210, 210],
      [380, 0],
    ],
    940,
    660,
  ],
  [
    "C8",
    ">5",
    [
      [70, 70],
      [210, 0],
      [380, 0],
    ],
    730,
    660,
  ],
  [
    "A9",
    "99",
    [
      [70, 70],
      [0, 0],
      [380, 0],
    ],
    520,
    450,
  ],
  [
    "A9",
    "15",
    [
      [70, 70],
      [160, 160],
      [380, 0],
    ],
    840,
    610,
  ],
  ["H2", "1", [[70], [160], [380]], 610, 610],
  ["H1", "2", [[70], [160]], 230, 230],
  ["H1", "1", [[70]], 70, 70],
  ["H2", "2", [[70, 70]], 140, 70],
  [
    "H1",
    "3",
    [
      [70, 70],
      [160, 160],
      [380, 0],
    ],
    840,
    610,
  ],
  [
    "A8",
    "15",
    [
      [160, 160],
      [160, 160],
      [380, 0],
    ],
    1020,
    700,
  ],
  [
    "C5",
    "4",
    [
      [160, 0],
      [160, 0],
      [380, 0],
    ],
    700,
    700,
  ],
];
function motion(values, sum, total) {
  return sample(forms, { D1: values, D6: sum, F1: values.length, F2: values[0].length, F3: [total] });
}
for (const [name, formulas] of Object.entries(cases)) {
  test("Excel conditional arrays / " + name, async (t) => {
    const e = await openEditor(t, () => make(formulas), "criteria-" + name);
    const data = sample(formulas, expected[name]);
    await e.cycle(data.want, async (cells, archive) => {
      verify(cells, data);
      if (name === "controls") await verifyRecalculation(archive, data);
    });
  });
}

test("A later match can widen prior rows without evaluating unselected errors", async (t) => {
  const formulas = {
    D1: "IFS(A1:A5=11,2,TRUE,{3,4},TRUE,1/0)",
    F1: "SWITCH(A1:A5,11,2,19,1/0,{3,4})",
    D7: "SUMIF(A1:A5,TAKE(A8:A10,1),B1:B5)",
    D8: "ROWS(D7#)",
    F7: "SUMIF(A1:A5,A8,B1:B5)",
    F8: "IFERROR(ROWS(F7#),-1)",
  };
  const grid = [[2, 2], [3, 4], [3, 4], [3, 4], [3, 4]];
  const data = sample(formulas, { D1: grid, F1: grid, D7: [160], D8: 1, F7: 160, F8: -1 });
  const e = await openEditor(t, () => make(formulas), "criteria-expand-late");
  await e.cycle(data.want, (cells) => verify(cells, data));
});

test("Independent recalculation fills conditional results after every spill value is removed", async (t) => {
  const values = {
    D1: expected.cond.D1,
    E1: expected.cond.E1,
    E3: expected.cond.E3,
    H3: expected.cond.H3,
    D8: expected.cond.D8,
    E8: expected.cond.E8,
    H8: expected.cond.H8,
    F12: expected.cond.F12,
  };
  const selected = Object.fromEntries(Object.keys(values).map((a) => [a, cases.cond[a]]));
  const data = sample(selected, values);
  const e = await openEditor(t, () => make(selected), "criteria-recalculate");
  await e.cycle(data.want, async (cells, archive) => {
    verify(cells, data);
    await verifyRecalculation(archive, data);
  });
});

test("SUMIFS reshapes on either axis and preserves the one-cell reference across edits", async (t) => {
  const e = await openEditor(t, () => make(forms, setup), "criteria-motion");
  for (const [key, value, grid, sum, total] of steps) {
    if (key) await e.edit(key, value);
    const data = motion(grid, sum, total);
    const stale = ["D2", "D3", "E1", "E2", "E3"].filter((a) => !(a in data.want));
    await e.cycle({ ...data.want, ...Object.fromEntries(stale.map((a) => [a, undefined])) }, (cells) => {
      verify(cells, data);
      for (const a of stale) assert.equal(cells[a]?.v, undefined, a);
    });
  }
  await e.edit("B5", "150");
  await e.display({ D1: 150, D2: 150, D6: 680, F3: 680 });
  await press(e, "Control+z");
  await e.display({ D1: 160, D2: 160, D6: 700, F3: 700 });
  await press(e, "Control+y");
  await e.display({ D1: 150, D2: 150, D6: 680, F3: 680 });
});

test("SUMIFS protects occupied cells when the requested criteria expand", async (t) => {
  const e = await openEditor(t, () => make(forms, { ...setup, H2: 1, E3: "keep" }), "criteria-blocked");
  await e.display({ D1: 160, D6: 750, F1: 3, F2: 1, E3: "keep" });
  await e.edit("H2", "2");
  await e.display({ D1: "#SPILL!", F1: -1, F2: -1, E3: "keep" });
  await e.sel("E3");
  await press(e, "Delete");
  const data = motion(...steps[0].slice(2));
  await e.cycle(data.want, (cells) => verify(cells, data));
});

test("Reject oversized criteria and selected branch products before allocation", async (t) => {
  const e = await openEditor(
    t,
    () =>
      make({
        D1: "SUMIFS(B1:B5,A1:A5,SEQUENCE(1025),C1:C5,SEQUENCE(1,1024))",
        E1: "IFS(SEQUENCE(1025)>0,SEQUENCE(1,1024))",
        F1: "SWITCH(SEQUENCE(1025),1,SEQUENCE(1,1024),0)",
        G1: "IFERROR(ROWS(D1#),-1)",
      }),
    "criteria-size",
  );
  await e.display({ D1: "#SPILL!", E1: "#SPILL!", F1: "#SPILL!", G1: -1 });
});

test("Only criterion and selector arguments drive array evaluation inside a scalar reduction", () => {
  for (const f of [
    "SUM(COUNTIF(A1:A5,{1,2,3}))",
    "SUM(COUNTIFS(A1:A5,1,B1:B5,D1:D5))",
    'SUM(SUMIFS(A1:A5,B1:B5,"A,B",C1:C5,">"&D1:D3))',
    "SUM(AVERAGEIF(A1:A5,C1#,B1:B5))",
    "MAX(MINIFS(A1:A5,B1:B5,SEQUENCE(3)))",
    "SUM(INDEX(A1:C5,2,{2,3}))",
    "SUM(INDEX(B1:B5,XMATCH(D1:D3,A1:A5)))",
  ])
    assert.equal(scalarArrayFormula("=" + f), true, f);
  for (const f of [
    'SUM(SUMIF(A:A,"a,b:*",C:C))',
    "SUM(COUNTIFS(A1:A5,B1,C1:C5,D1))",
    "SUM(AVERAGEIF(A1:A5,@C1:C5,B1:B5))",
    "SUM(SUMIFS(B1:B5,A1:A5,INDEX(A1:A5,1)))",
    "SUM(INDEX(B1:B5,MATCH(1,A1:A5,0)))",
    "SUM(INDEX(A1:C5,2,0))",
    "SUM(MATCH(2,{1,2,3},0))",
    "SUM(MAXIFS(B1:B5,A1:A5,11))",
  ])
    assert.equal(scalarArrayFormula("=" + f), false, f);
});
test("Changed SUMIFS criteria and an incorrect follower value both stop export", async (t) => {
  const data = sample({ E3: cases.cond.E3 }, { E3: expected.cond.E3 });
  const e = await openEditor(t, () => make(data.forms), "criteria-damage");
  await e.cycle(data.want, (cells) => verify(cells, data));
  const before = e.downloads.length;
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.resetParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const fn = doc.querySelector('c[r="E3"] f[ref="E3:G5"]');
      if (fn) fn.textContent = fn.textContent.replace("{15;11;14}", "{11;15;14}");
      const v = doc.querySelector('c[r="F4"] v');
      if (v) v.textContent = "999";
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, before);
  const warning = e.prompts.shift();
  for (const part of ["formula source", "array value"]) assert.ok(warning?.includes(part), warning);
  await e.p.evaluate(() => window.resetParser());
  await e.cycle(data.want, (cells) => verify(cells, data));
});
