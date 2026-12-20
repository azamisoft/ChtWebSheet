import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { column, openEditor, press, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const na = "#N/A";
const bad = "#VALUE!";
const ref = "#REF!";
const table = (keys) => ({
  ...column("A", keys),
  ...column(
    "B",
    keys.map((_, i) => 101 + i),
  ),
});

// Capture addresses separately from expected results. Edits and subsequent
// saves must change values without replacing formulas with cached constants.
async function scenario(t, name, cells, cases) {
  const book = new Excel.Workbook();
  const sheet = book.addWorksheet("Sales");
  for (const [k, v] of Object.entries(cells)) sheet.getCell(k).value = v;
  const formulas = {},
    want = {},
    portable = [];
  for (const [i, [formula, expected, independent]] of cases.entries()) {
    const k = String.fromCharCode(68 + Math.floor(i / 14)) + (1 + (i % 14));
    sheet.getCell(k).value = { formula };
    formulas[k] = formula;
    want[k] = expected;
    if (independent) portable.push(k);
  }
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), name);
  const controls = [];
  async function cycle(changes = {}) {
    Object.assign(want, changes);
    await e.cycle(want, (data, { zip }) => {
      for (const [k, expected] of Object.entries(want)) {
        saved(data, k, expected);
        assert.equal(data[k].f.replace(/_xlfn\.(?:_xlws\.)?/g, ""), formulas[k], k);
      }
      if (portable.length) {
        const values = Object.fromEntries(portable.map((k) => [k, want[k]]));
        controls.push({ zip, values });
      }
    });
  }
  await cycle();
  return { e, cycle, verify: () => controls.length && recalculate(controls) };
}

test("Lookup / distinguish 2D ranges, text keys and wildcard modes across save and reopen", async (t) => {
  const cells = {
    ...column("A", [1, 2, 3]),
    ...column("B", [11, 12, 13]),
    ...column("C", ["aa", "ab", "ac"]),
  };
  const cases = [];
  for (const fn of ["MATCH", "XMATCH"]) {
    const classic = fn === "MATCH";
    for (const args of ["2,A1:B3,0", '"a*",B1:C3,0', "2,A1:B3,1", "2,A1:B3,-1"]) {
      cases.push([fn + "(" + args + ")", classic ? na : bad, !classic]);
    }
    cases.push(
      [fn + '("2",A1:A3,0)', na],
      [fn + '("a*",C1:C3,0)', classic ? 1 : na, classic],
      [fn + "(2,A1:A3,0)", 2, true],
      [fn + '("ab",C1:C3,0)', 2, true],
      [fn + "(2,INDEX(A1:B3,0,1),0)", 2, true],
      [fn + '("a*",B1:C3,2)', bad, true],
    );
  }
  cases.push(
    ['XMATCH("a*",C1:C3,2)', 1],
    ['XMATCH("a*",C1:C3,2,-1)', 3],
    ["IFNA(MATCH(2,A1:B3,0),99)", 99],
    ["IFNA(XMATCH(2,A1:B3,0),99)", bad],
  );
  const { e, cycle, verify } = await scenario(t, "lookup-axis", cells, cases);
  await e.edit("C3", "a*");
  await cycle({ E2: 3 });
  await verify();
});

for (const [label, keys, queries] of [
  [
    "typed",
    [1, 2, 10, "001", "1", "10", "2", false, true],
    [
      ["1", 1],
      ["2", 2],
      ["3", 2, false],
      ['"001"', 4],
      ['"1"', 5],
      ['"10"', 6],
      ['"11"', 6, false],
      ['"2"', 7],
      ['"21"', 7, false],
      ["FALSE", 8],
      ["TRUE", 9],
    ],
  ],
  [
    "codes",
    ["A1", "A10", "A2", "A20", "A3", "A30", "A4"],
    [
      ['"A10"', 2],
      ['"A11"', 2, false],
      ['"A19"', 2, false],
      ['"A21"', 4, false],
      ['"A30"', 6],
      ['"A4"', 7],
      ['"A9"', 7, false],
    ],
  ],
]) {
  test("Lookup / sorted " + label + " preserve key types, order and row identity", async (t) => {
    const n = keys.length;
    const cases = [];
    for (const [key, pos, hit = true] of queries) {
      const vector = key + ",A1:A" + n;
      const lookup = vector + ",B1:B" + n;
      const args = key + ",A1:B" + n + ",2";
      const check = label === "codes";
      cases.push(
        ["LOOKUP(" + lookup + ")", 100 + pos, check],
        ["MATCH(" + vector + ",0)", hit ? pos : na, check],
        ["MATCH(" + vector + ",1)", pos, check],
        ["VLOOKUP(" + args + ",FALSE)", hit ? 100 + pos : na, check],
        ["VLOOKUP(" + args + ",TRUE)", 100 + pos, check],
        ["XMATCH(" + vector + ",0)", hit ? pos : na, check],
        ["XLOOKUP(" + lookup + ",-99)", hit ? 100 + pos : -99, check],
      );
    }
    const { e, cycle, verify } = await scenario(t, "lookup-" + label, table(keys), cases);
    if (label === "typed") {
      await e.edit("B2", "222");
      const updates = { D8: 222, D11: 222, D12: 222, D14: 222, E1: 222, E5: 222 };
      await e.display(updates);
      await press(e, "Control+z");
      await e.display({ D8: 102, D11: 102, E1: 102 });
      await press(e, "Control+y");
      await cycle(updates);
    }
    await verify();
  });
}

test("Lookup / exact wildcard width, tilde escaping and only text candidates", async (t) => {
  const cells = table([123, "12", "ABC", "ABC*", "ABC?", "ABC~", "ABC~~", "ABCD", "AB\nD", "東京"]);
  const cases = [];
  for (const [pattern, pos] of [
    ["*", 2],
    ["12?", 0],
    ["1*", 2],
    ["ABC~*", 4],
    ["ABC~?", 5],
    ["ABC~~", 6],
    ["ABC~~~~", 7],
    ["ABC~", 6],
    ["abc?", 4],
    ["AB?D", 8],
    ["a*d", 8],
    ["??", 2],
    ["東?", 10],
    ["東??", 0],
  ]) {
    const arg = '"' + pattern + '",';
    cases.push(
      ["MATCH(" + arg + "A1:A10,0)", pos || na],
      ["VLOOKUP(" + arg + "A1:B10,2,FALSE)", pos ? 100 + pos : na],
      ["XMATCH(" + arg + "A1:A10,2)", pos || na],
      ["XLOOKUP(" + arg + "A1:A10,B1:B10,-99,2)", pos ? 100 + pos : -99],
    );
  }
  cases.push(
    ['XLOOKUP("AB?D",A1:A10,B1:B10,-99,2,-1)', 109],
    ['MATCH("1?",A1:A10,0)', 2],
    ['XMATCH("abc?",A1:A10,0)', 5],
    ['VLOOKUP("A~B*",A1:B10,2,FALSE)', 103, true],
    ['VLOOKUP("A~~B*",A1:B10,2,FALSE)', na],
    ['VLOOKUP("A~BC~?",A1:B10,2,FALSE)', 105],
    ['VLOOKUP("ABC~~?",A1:B10,2,FALSE)', 107],
  );
  const { verify } = await scenario(t, "lookup-wildcards", cells, cases);
  await verify();
});

test("Lookup / horizontal keys and descending bounds use the same comparison", async (t) => {
  const cells = {
    B1: "abcd",
    C1: "abcdef",
    B2: 2,
    C2: 3,
    ...column("A", ["abc", 1, "A4", "A30", "A3", "A20", "A2", "A10", "A1"]),
  };
  const { verify } = await scenario(t, "lookup-horizontal", cells, [
    ['HLOOKUP("abc?",A1:C2,2,FALSE)', 2, true],
    ['MATCH("abc?",A1:C1,0)', 2, true],
    ['HLOOKUP("abc??",A1:C2,2,FALSE)', na, true],
    ['HLOOKUP("abc*",A1:C2,2,FALSE)', 1, true],
    ['HLOOKUP("a??",A1:C2,2,FALSE)', 1, true],
    ['HLOOKUP("a??",A1:C2,3,FALSE)', ref],
    ['MATCH("A11",A3:A9,-1)', 5],
    ['MATCH("A30",A3:A9,-1)', 2],
    ['MATCH("A9",A3:A9,-1)', na],
    ['HLOOKUP("abcde",A1:C2,2)', 2],
    ['HLOOKUP("a~bc?",A1:C2,2,FALSE)', 2],
  ]);
  await verify();
});

test("Lookup / inline arrays, filtered tables and transposed results follow edits", async (t) => {
  const { e, cycle, verify } = await scenario(
    t,
    "lookup-arrays",
    {
      ...table([1, 2, 3, 4, 5]),
      ...column("C", [1, 0, 1, 0, 1]),
    },
    [
      ["VLOOKUP(2,{1,10;2,20;3,30},2,FALSE)", 20, true],
      ["VLOOKUP(2.5,{1,10;2,20;3,30},2)", 20, true],
      ["HLOOKUP(2,{1,2,3;10,20,30},2,FALSE)", 20, true],
      ["HLOOKUP(2.5,{1,2,3;10,20,30},2)", 20, true],
      ["VLOOKUP(3,FILTER(A1:B5,C1:C5),2,FALSE)", 103, true],
      ["VLOOKUP(2,FILTER(A1:B5,C1:C5),2,FALSE)", na, true],
      ["VLOOKUP(2,TRANSPOSE({1,2,3;10,20,30}),2,FALSE)", 20, true],
      ['VLOOKUP("x?",{"x",1;"xa",2},2,FALSE)', 2],
      ["VLOOKUP(3,A1:B5,2.5,FALSE)", 103, true],
      ["VLOOKUP(3,A1:B5,1.9,FALSE)", 3, true],
      ["HLOOKUP(1,A1:B5,1.9,FALSE)", 1, true],
      ['MATCH("A2",{"A1";"A10";"A2"},1)', 3, true],
      ['LOOKUP(1,{1;2;3;"1";"2";"3"},{11;12;13;21;22;23})', 11, true],
      ['LOOKUP("1",{1;2;3;"1";"2";"3"},{11;12;13;21;22;23})', 21, true],
      ["LOOKUP(1,{1,2,3;11,12,13})", 11, true],
      ["LOOKUP(1,{1,11;2,12;3,13})", 11, true],
      ["LOOKUP(2,{1;2;3},{4,5,6})", 5, true],
      ["HLOOKUP(3,TRANSPOSE(A1:B5),2,FALSE)", 103, true],
      ["VLOOKUP(3,A1:B5,2,FALSE)", 103, true],
      ["VLOOKUP(3,A1:B5,2,TRUE)", 103, true],
      ["VLOOKUP(3,A1:B5,2,0)", 103, true],
      ["VLOOKUP(3,A1:B5,0,FALSE)", bad, true],
      ["HLOOKUP(1,A1:B5,-1,FALSE)", bad, true],
      ["VLOOKUP(3,FILTER(A1:B5,C1:C5),3,FALSE)", ref],
    ],
  );
  await e.edit("B3", "205");
  await cycle({ D5: 205, D9: 205, E4: 205, E5: 205, E6: 205, E7: 205 });
  await verify();
});

test("Lookup / empty results, invalid combinations and sorted searches", async (t) => {
  const keys = [1, 3, 6, 7, 8, 9, 12];
  const cases = [
    ["LOOKUP(2,1/(A1:A7>0),B1:B7)", 107, true],
    ["LOOKUP(2,1/(A1:A7<7),B1:B7)", 103, true],
    ["LOOKUP(2,1/(A1:A7<0),B1:B7)", na, true],
    ["LOOKUP(12,A1:A7,B1:B2)", na],
    ["IFERROR(XLOOKUP(7,A1:A7,B1:B3,77),-4)", -4, true],
    ["XLOOKUP(7,A1:A7,B1:B7,,0,0)", bad, true],
    ["XMATCH(7,A1:A7,,0)", bad, true],
    ["LOOKUP(3,{1;3;3;4},{7;8;9;10})", 9],
    ["MATCH(3,{1;3;3;4},1)", 3],
    ["VLOOKUP(3,{1,7;3,8;3,9;4,10},2,TRUE)", 9],
  ];
  for (const direction of [2, -2]) {
    cases.push(
      ["XLOOKUP(3,A1:A7,B1:B7,77,2," + direction + ")", bad, true],
      ["XMATCH(3,A1:A7,2," + direction + ")", bad, true],
    );
  }
  for (const key of [1, 2, 6, 8, 11, 12, 14, 0]) {
    for (const mode of [0, -1, 1]) {
      const index =
        mode < 0
          ? keys.findLastIndex((x) => x <= key)
          : keys.findIndex((x) => (mode === 0 ? x === key : x >= key));
      for (const direction of [1, 2, -1]) {
        cases.push([
          "XLOOKUP(" + key + ",A1:A7,B1:B7,-99," + mode + "," + direction + ")",
          index < 0 ? -99 : 101 + index,
          true,
        ]);
      }
    }
  }
  const { verify } = await scenario(t, "lookup-modes", table(keys), cases);
  await verify();
});

test("Lookup / blocked spill warns, cancellation keeps cells and clearing blockers restores results", async (t) => {
  const book = new Excel.Workbook();
  const s = book.addWorksheet("Sales");
  for (const [k, v] of Object.entries({ ...table([1, 2, 3, 4, 5]), ...column("C", [3, 1, 2]) })) {
    s.getCell(k).value = v;
  }
  s.getCell("D1").value = { formula: "MATCH(C1:C3,A1:A5,0)" };
  s.getCell("E1").value = { formula: "XMATCH(C1:C3,A1:A5)" };
  s.getCell("F1").value = { formula: "D2+E3" };
  s.getCell("F2").value = { formula: "SUM(D1#)" };
  s.getCell("F3").value = { formula: "SUM(E1#)" };
  s.getCell("D2").value = 88;
  s.getCell("E2").value = 99;
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "lookup-spill");
  const blocked = { D1: "#SPILL!", D2: 88, E1: "#SPILL!", E2: 99 };
  await e.display(blocked);
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.equal(e.prompts.length, 1);
  const message = e.prompts.shift();
  for (const part of ["未計算", "Sales!D1", "Sales!E1"]) assert.ok(message.includes(part), message);
  await e.display(blocked);
  await e.selectRange("D2", "E2");
  await press(e, "Delete");
  const expected = { ...column("D", [3, 1, 2]), ...column("E", [3, 1, 2]), F1: 3, F2: 6, F3: 6 };
  await e.display(expected);
  await press(e, "Control+z");
  await e.display(blocked);
  await press(e, "Control+y");
  await e.cycle(expected, (cells) => {
    for (const [k, v] of Object.entries(expected)) saved(cells, k, v, k.endsWith("1") || k.startsWith("F"));
    assert.equal(cells.D1.ref, "D1:D3");
    assert.equal(cells.E1.ref, "E1:E3");
  });
  assert.equal(e.downloads.length, 1);
  await e.edit("C3", "1");
  await e.cycle({ ...expected, E3: 1, D3: 1, F1: 2, F2: 5, F3: 5 }, (cells) => {
    saved(cells, "D3", 1, false);
    saved(cells, "E3", 1, false);
    saved(cells, "F1", 2);
  });
});

test("Lookup / multiple keys spill vertically and horizontally without overwriting their formulas", async (t) => {
  const book = new Excel.Workbook();
  const s = book.addWorksheet("Sales");
  for (const [k, v] of Object.entries({ ...table([1, 2, 3, 4, 5]), ...column("C", [3, 1, 2]) })) {
    s.getCell(k).value = v;
  }
  book.definedNames.add("Sales!$C$1:$C$3", "SelectedIDs");
  s.getCell("D1").value = { formula: "VLOOKUP(SelectedIDs,A1:B5,2,FALSE)" };
  s.getCell("E1").value = { formula: "LOOKUP(C1:C3,A1:A5,B1:B5)" };
  s.getCell("F1").value = { formula: "HLOOKUP(TRANSPOSE(C1:C3),TRANSPOSE(A1:B5),2,FALSE)" };
  s.getCell("F3").value = { formula: "SUM(D1#)+SUM(E1#)+SUM(F1#)" };
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "lookup-keys");
  for (const last of [102, 105]) {
    if (last === 105) await e.edit("C3", "5");
    const row = [103, 101, last];
    const expected = {
      ...column("D", row),
      ...column("E", row),
      F1: 103,
      G1: 101,
      H1: last,
      F3: 3 * (204 + last),
    };
    await e.cycle(expected, (cells) => {
      for (const [k, v] of Object.entries(expected)) saved(cells, k, v, ["D1", "E1", "F1", "F3"].includes(k));
      assert.equal(cells.D1.ref, "D1:D3");
      assert.equal(cells.E1.ref, "E1:E3");
      assert.equal(cells.F1.ref, "F1:H1");
    });
  }
});
