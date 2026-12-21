import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
const rows = [
  [11, 210, 3],
  [12, 50, 7],
  [13, 130, 4],
  [14, 380, 1],
  [15, 160, 6],
];
const cases = {
  single: {
    D1: "INDEX(B1:B5,{3;1;5})",
    E1: "INDEX(B1:B5,{3,1,5})",
    E3: "INDEX(A1:C5,2,{3,1,2})",
    D6: "INDEX(A1:C5,{4;2;5},2)",
    E6: "INDEX(A1:C5,{4;2;5},{3;1;2})",
    F6: "INDEX(A1:C5,{4;2;5},{3,1,2})",
    D12: "SUM(D1#)",
    E12: "SUM(E1#)",
    F12: "SUM(E3#)",
    G12: "SUM(F6#)",
  },
  inline: {
    D1: "INDEX({11,12,13;21,22,23;31,32,33},{3;1;2},{2,1})",
    G1: "INDEX({4;2;6},{1;3;1})",
    D6: "INDEX({11,12,13;21,22,23;31,32,33},2,{3,2,1})",
    D9: "INDEX({10,20,30,40},{4,1,2})",
    D12: "INDEX({10,20,30,40},{1;4;3})",
    F12: "INDEX(B1:B5,{3,1;4,5})",
  },
  keys: {
    D1: "INDEX(B1:B5,XMATCH({15;11;14},A1:A5))",
    E1: "INDEX(B1:C5,XMATCH({15;11;14},A1:A5),{2,1})",
    G1: "INDEX(A1:C5,MATCH({15;11;14},A1:A5,0),{2,3})",
    D6: 'INDEX(A1:C5,3,XMATCH({"stock","id","price"},{"id","price","stock"}))',
    D9: 'INDEX(A1:C5,XMATCH({12;14;13},A1:A5),XMATCH({"price","stock"},{"id","price","stock"}))',
    G9: "SUM(D9#)",
    H9: "SUM(E1#)",
    D14: "SUM(INDEX(B1:B5,XMATCH({15;11;14},A1:A5)))",
  },
  faults: {
    D1: "INDEX(A1:C5,{1;8;3;9},2)",
    E1: "INDEX(B1:B5,XMATCH({11;99;14;15},A1:A5))",
    F1: "INDEX(A1:C5,{1;3;8;5},{3,4,1})",
    D7: "IFERROR(INDEX(B1:B5,{1;8;3;9}),-1)",
    E7: "IFNA(INDEX(B1:B5,XMATCH({11;99;14;15},A1:A5)),0)",
    F7: "INDEX(A1:C5,{1;2;3},{1;2})",
    G7: 'INDEX(B1:B5,{1;"bad";3})',
    D13: "IFERROR(ROWS(D1#),-1)",
    E13: "IFERROR(ROWS(E1#),-1)",
    F13: "IFERROR(COLUMNS(F1#),-1)",
  },
  zero: {
    D1: "INDEX(A1:C5,{3;5},0)",
    D5: "INDEX(A1:C5,0,{3,2})",
    D11: "INDEX(A1:C5,{3;1})",
    H1: "INDEX(B1:B5,0)",
    H8: "INDEX(B1:C5,0,1)",
  },
  generated: {
    D1: "INDEX(SORT(A1:C5,2,-1),{1;2;3},{1,2})",
    G1: "INDEX(FILTER(B1:C5,C1:C5>3),{2;1},{1,2})",
    D7: "INDEX(B1:C5,SEQUENCE(3,1,2),{2,1})",
    G7: "INDEX(B1:B5,FILTER(SEQUENCE(5),C1:C5>3))",
    D12: "INDEX(A1:C5,SEQUENCE(3,1,5,-2),SEQUENCE(1,3))",
    H12: "SUM(D12#)",
  },
  named: {
    D1: "INDEX(A1:C5,A8:A10,B8:D8)",
    G1: "INDEX(B1:B5,A8:A10)",
    D4: "SUM(D1#)",
    G4: "SUM(G1#)",
    D10: "INDEX(A1:C5,A8:A10,3)",
    E10: "INDEX(A1:C5,3,B8:D8)",
    E12: "SUM(E10#)",
    F12: "SUM(D10#)",
  },
  other: {
    D1: "VLOOKUP({13;11;15},A1:C5,{2,3},FALSE)",
    G1: "XLOOKUP({13;11;15},A1:A5,B1:B5)",
    H1: "XMATCH({13;11;15},A1:A5)",
    D6: "VLOOKUP(13,A1:C5,{3,2},FALSE)",
    D9: "HLOOKUP({13,11,15},TRANSPOSE(A1:C5),{2;3},FALSE)",
    D13: "XLOOKUP(13,A1:A5,B1:C5)",
    G13: "SUM(D1#)",
    H13: "SUM(D9#)",
  },
  control: {
    D1: "INDEX(B1:B5,MATCH(15,A1:A5,0))",
    D2: "INDEX(B1:B5,MATCH(11,A1:A5,0))",
    D3: "INDEX(B1:B5,MATCH(14,A1:A5,0))",
    D5: "SUM(D1:D3)",
    E1: "INDEX(A1:C5,4,3)",
    E2: "INDEX(A1:C5,2,1)",
    E3: "INDEX(A1:C5,5,2)",
    E5: "SUM(INDEX(B1:B5,3),INDEX(B1:B5,1),INDEX(B1:B5,5))",
    G1: "INDEX(A1:C5,A8,2)",
    G2: "SUM(INDEX(A1:C5,A8,0))",
    G3: "SUM(INDEX(A1:C5,0,A9))",
    G4: "INDEX(A1:C5,A10,3)",
    G5: "SUM(B1:INDEX(B1:B5,A10))",
  },
  edges: {
    D1: "INDEX(INDEX(A1:C5,{2;4;3},{2,3}),{2;1;2},1)",
    E1: "INDEX(OFFSET(A1,0,0,5,3),{1;5},{2,3})",
    G1: "INDEX((A1:A5,B1:B5),{3;1;2},1,A9)",
    D6: "INDEX(B:B,{2;1;4})",
    E6: 'INDEX(B1:B5,{"4";"2";3.8})',
    F6: "INDEX(A1:C5,{3;1;5},NA())",
    G6: "INDEX(A1:C5,NA(),{1,3})",
    D11: "INDEX(A1:C5,SEQUENCE(3)+1,{1,2})",
    F11: "INDEX(A1:C5,{2;4;2},3)",
    G11: "INDEX(B1:B5,{3;1;5})+1",
    H11: "SUM(INDEX(A1:C5,SEQUENCE(3)+1,{1,2}))",
  },
};
async function make(forms, extra = {}, name = "") {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (const row of rows) s.addRow(row);
  if (name === "named" || name === "control" || name === "edges")
    extra = { A8: 4, A9: 2, A10: 3, B8: 3, C8: 1, D8: name === "edges" ? null : 2, ...extra };
  for (const [k, v] of Object.entries(extra)) s.getCell(k).value = v;
  for (const [k, f] of Object.entries(forms))
    s.getCell(k).value = {
      formula: f
        .replace(/\b(SORT|FILTER)\(/g, "_xlfn._xlws.$1(")
        .replace(/\b(XLOOKUP|XMATCH|IFNA|SEQUENCE|TAKE|HSTACK|VSTACK|LET)\(/g, "_xlfn.$1(")
        .replace(/([A-H]\d+)#/g, "_xlfn.ANCHORARRAY($1)"),
    };
  return book.xlsx.writeBuffer();
}
const REF = "#REF!",
  NA = "#N/A",
  VAL = "#VALUE!";
const expected = {
  single: {
    D1: [130, 210, 160],
    E1: [[130, 210, 160]],
    E3: [[7, 12, 50]],
    D6: [380, 50, 160],
    E6: [1, 12, 160],
    F6: [
      [1, 14, 380],
      [7, 12, 50],
      [6, 15, 160],
    ],
    D12: 500,
    E12: 500,
    F12: 69,
    G12: 645,
  },
  inline: {
    D1: [
      [32, 31],
      [12, 11],
      [22, 21],
    ],
    G1: [4, 6, 4],
    D6: [[23, 22, 21]],
    D9: [[40, 10, 20]],
    D12: [10, 40, 30],
    F12: [
      [130, 210],
      [380, 160],
    ],
  },
  keys: {
    D1: [160, 210, 380],
    E1: [
      [6, 160],
      [3, 210],
      [1, 380],
    ],
    G1: [
      [160, 6],
      [210, 3],
      [380, 1],
    ],
    D6: [[4, 13, 130]],
    D9: [
      [50, 7],
      [380, 1],
      [130, 4],
    ],
    G9: 572,
    H9: 760,
    D14: 750,
  },
  faults: {
    D1: [210, REF, 130, REF],
    E1: [210, NA, 380, 160],
    F1: [
      [3, REF, 11],
      [4, REF, 13],
      [REF, REF, REF],
      [6, REF, 15],
    ],
    D7: [210, -1, 130, -1],
    E7: [210, 0, 380, 160],
    F7: [11, 50, NA],
    G7: [210, VAL, 130],
    D13: 4,
    E13: 4,
    F13: 3,
  },
  zero: {
    D1: [13, 15],
    D5: [[3, 210]],
    D11: [13, 11],
    H1: [210, 50, 130, 380, 160],
    H8: [210, 50, 130, 380, 160],
  },
  generated: {
    D1: [
      [14, 380],
      [11, 210],
      [15, 160],
    ],
    G1: [
      [130, 4],
      [50, 7],
    ],
    D7: [
      [7, 50],
      [4, 130],
      [1, 380],
    ],
    G7: [50, 130, 160],
    D12: [
      [15, 160, 6],
      [13, 130, 4],
      [11, 210, 3],
    ],
    H12: 552,
  },
  named: {
    D1: [
      [1, 14, 380],
      [7, 12, 50],
      [4, 13, 130],
    ],
    G1: [380, 50, 130],
    D4: 611,
    G4: 560,
    D10: [1, 7, 4],
    E10: [[4, 13, 130]],
    E12: 147,
    F12: 12,
  },
  other: {
    D1: [
      [130, 4],
      [210, 3],
      [160, 6],
    ],
    G1: [130, 210, 160],
    H1: [3, 1, 5],
    D6: [[4, 130]],
    D9: [
      [130, 210, 160],
      [4, 3, 6],
    ],
    D13: [[130, 4]],
    G13: 513,
    H13: 513,
  },
  control: {
    D1: 160,
    D2: 210,
    D3: 380,
    D5: 750,
    E1: 1,
    E2: 12,
    E3: 160,
    E5: 500,
    G1: 380,
    G2: 395,
    G3: 930,
    G4: 4,
    G5: 390,
  },
  edges: {
    D1: [380, 50, 380],
    E1: [
      [210, 3],
      [160, 6],
    ],
    G1: [130, 210, 50],
    D6: [50, 210, 380],
    E6: [380, 50, 130],
    F6: [NA, NA, NA],
    G6: [[NA, NA]],
    D11: [
      [12, 50],
      [13, 130],
      [14, 380],
    ],
    F11: [7, 1, 7],
    G11: [131, 211, 161],
    H11: 599,
  },
};
const forms = {
  D1: "INDEX(A1:C5,XMATCH(TAKE(A8:A10,H1),A1:A5),TAKE(B8:C8,1,H2))",
  D6: "SUM(D1#)",
  F1: "IFERROR(ROWS(D1#),-1)",
  F2: "IFERROR(COLUMNS(D1#),-1)",
  F3: "IFERROR(INDEX(D1#,1,1),-1)",
};
const setup = { H1: 3, H2: 2, A8: 14, A9: 12, A10: 13, B8: 2, C8: 3 };
const steps = [
  [
    null,
    null,
    [
      [380, 1],
      [50, 7],
      [130, 4],
    ],
    572,
  ],
  [
    "A8",
    "15",
    [
      [160, 6],
      [50, 7],
      [130, 4],
    ],
    357,
  ],
  [
    "B5",
    "170",
    [
      [170, 6],
      [50, 7],
      [130, 4],
    ],
    367,
  ],
  [
    "A9",
    "99",
    [
      [170, 6],
      [NA, NA],
      [130, 4],
    ],
    NA,
  ],
  [
    "A9",
    "11",
    [
      [170, 6],
      [210, 3],
      [130, 4],
    ],
    523,
  ],
  ["H2", "1", [[170], [210], [130]], 510],
  ["H1", "2", [[170], [210]], 380],
  [
    "H2",
    "2",
    [
      [170, 6],
      [210, 3],
    ],
    389,
  ],
  [
    "B8",
    "1",
    [
      [15, 6],
      [11, 3],
    ],
    35,
  ],
  [
    "A8",
    "11",
    [
      [11, 3],
      [11, 3],
    ],
    28,
  ],
  [
    "B5",
    "165",
    [
      [11, 3],
      [11, 3],
    ],
    28,
  ],
  [
    "C1",
    "8",
    [
      [11, 8],
      [11, 8],
    ],
    38,
  ],
];
function motion(values, sum) {
  return sample(forms, { D1: values, D6: sum, F1: values.length, F2: values[0].length, F3: values[0][0] });
}
function sample(formulas, results) {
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
function verify(cells, { forms, want, refs }) {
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
for (const [name, formulas] of Object.entries(cases)) {
  test("Excel INDEX selectors / " + name, async (t) => {
    const e = await openEditor(t, () => make(formulas, {}, name), "index-" + name);
    const data = sample(formulas, expected[name]);
    await e.cycle(data.want, async (cells, { zip, xml }) => {
      verify(cells, data);
      // A clean Calc run must not inherit even one non-formula spill value.
      // Use cases without ANCHORARRAY, which Calc does not recalculate reliably.
      if (!["control", "inline", "zero", "edges"].includes(name)) return;
      const sheet = await xml("worksheets/sheet1");
      const values = {},
        followers = {};
      for (const [a, value] of Object.entries(data.want)) {
        if (a in formulas) values[a] = value;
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
    });
  });
}

test("INDEX checks the product of both selectors before allocating a spill", async (t) => {
  const e = await openEditor(
    t,
    () =>
      make({
        D1: "INDEX(A1:C5,SEQUENCE(1025),SEQUENCE(1,1024))",
        E1: "IFERROR(ROWS(D1#),-1)",
      }),
    "index-size",
  );
  await e.display({ D1: "#SPILL!", E1: -1 });
});

test("INDEX updates a live selection through edits, recovery, resizing and reopen", async (t) => {
  const e = await openEditor(t, () => make(forms, setup), "index-motion");
  for (const [key, text, values, total] of steps) {
    if (key) await e.edit(key, text);
    const data = motion(values, total);
    const stale = ["D2", "D3", "E1", "E2", "E3"].filter((a) => !(a in data.want));
    await e.cycle({ ...data.want, ...Object.fromEntries(stale.map((a) => [a, undefined])) }, (cells) => {
      verify(cells, data);
      for (const a of stale) assert.equal(cells[a]?.v, undefined, a);
    });
  }
  await e.edit("C1", "19");
  await e.display({ E1: 19, E2: 19, D6: 60 });
  await press(e, "Control+z");
  await e.display({ E1: 8, E2: 8, D6: 38 });
  await press(e, "Control+y");
  await e.display({ E1: 19, E2: 19, D6: 60 });
});

test("An occupied INDEX destination blocks expansion and clearing it recovers the full projection", async (t) => {
  const e = await openEditor(t, () => make(forms, { ...setup, H2: 1, E3: "keep" }), "index-occupied");
  await e.display({ D1: 380, D6: 560, E3: "keep" });
  await e.edit("H2", "2");
  await e.display({ D1: "#SPILL!", E3: "keep", F1: -1, F2: -1 });
  await e.sel("E3");
  await press(e, "Delete");
  const data = motion(steps[0][2], 572);
  await e.cycle(data.want, (cells) => verify(cells, data));
});
test("Changed INDEX selectors and an incorrect follower value both stop export", async (t) => {
  const data = sample({ F6: cases.single.F6 }, { F6: expected.single.F6 });
  const e = await openEditor(t, () => make(data.forms), "index-damage");
  await e.cycle(data.want, (cells) => verify(cells, data));
  const before = e.downloads.length;
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.resetParser = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      const fn = doc.querySelector('c[r="F6"] f[ref="F6:H8"]');
      if (fn) fn.textContent = fn.textContent.replace("{3,1,2}", "{1,3,2}");
      const v = doc.querySelector('c[r="G7"] v');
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
