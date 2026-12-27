import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import Excel from "exceljs";
import { openEditor, saved, press, inspect } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { functionSpelling, invalidFunctionSpelling } from "../../src/modules/formula/function-spelling.js";
const defs = { Keep: "_xlfn.LAMBDA(_xlpm.item,_xlpm.item)" };
async function make(forms) {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales"),
    b = w.addWorksheet("Rates");
  for (const [sheet, f] of [
    [s, 1],
    [b, 10],
  ]) {
    for (let i = 1; i <= 3; i++) {
      sheet.getCell("B" + (i + 1)).value = i * f;
      sheet.getCell("C" + (i + 1)).value = i * 10 * f;
    }
    sheet.getCell("B3").value = { formula: "B2*2" };
  }
  s.getCell("A1").value = "B3";
  s.getCell("A2").value = 2;
  s.getCell("A3").value = "123";
  s.getCell("A4").value = true;
  s.getCell("A5").value = { formula: "1/0" };
  for (const [k, formula] of Object.entries(forms)) s.getCell(k).value = { formula };

  const z = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  const p = "xl/workbook.xml",
    x = await z.file(p).async("string");
  z.file(
    p,
    x.replace(
      "<calcPr",
      "<definedNames>" +
        Object.entries(defs)
          .map(([name, f]) => '<definedName name="' + name + '">' + f + "</definedName>")
          .join("") +
        "</definedNames><calcPr",
    ),
  );
  return z.generateAsync({ type: "nodebuffer" });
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

const ops = [
  "ISREF(@)",
  "SUM(ROW(@))",
  "SUM(COLUMN(@))",
  "ROWS(@)",
  "COLUMNS(@)",
  'CELL("address",@)',
  "ISFORMULA(@)",
  "FORMULATEXT(@)",
  "SUM(OFFSET(@,0,1))",
  "SUM(INDEX(@,1,1))",
  "SUM(@)",
  "COUNT(@)",
  'COUNTIF(@,">1")',
  'SUMIF(@,">1")',
  "AVERAGE(@)",
  "SUM(@+1)",
];

const routes = [
  "@",
  "CHOOSE(1,@,C2)",
  "CHOOSE(A2,C4,@)",
  "CHOOSE(2.9,C2,@,A3)",
  "CHOOSE(1,@,1/0)",
  "Keep(CHOOSE(A2,B4,@))",
  "CHOOSE(A2,NA(),Keep(@))",
  "LET(v,CHOOSE(A2,D1,@),v)",
  "LAMBDA(x,CHOOSE(A2,B4,x))(@)",
  "CHOOSE(A2,1/0,CHOOSE(1,@,A3))",
];
const other = [
  "@",
  "IF(TRUE,@,C2)",
  "IF(FALSE,C2,@)",
  "IFS(TRUE,@,TRUE,C2)",
  "SWITCH(1,1,@,C2)",
  "IFERROR(@,C2)",
  "IFNA(@,C2)",
  "IFERROR(1/0,@)",
  "IFNA(NA(),@)",
  "XLOOKUP(999,B2:B4,C2:C4,@)",
];
function layout(source, paths = routes) {
  return Object.fromEntries(
    paths.flatMap((p, i) =>
      ops.map((op, j) => [String.fromCharCode(69 + i) + (j + 1), op.replace("@", p.replaceAll("@", source))]),
    ),
  );
}
const suites = {
  cell: layout("B3"),
  area: layout("B2:C4"),
  text: layout("A3"),
  conditional: layout("B3", other),
  ranges: layout("B2:C4", other),
  lookup: layout("XLOOKUP(A2,B2:B4,C2:C4)"),
  remote: layout("Rates!B3"),
  computed: layout("INDEX(B2:B4,A2)"),
  blank: layout("A6"),
  logical: layout("A4"),
  error: layout("A5"),
  literal: layout("123"),
  value: layout("B3+0"),
  dynamic: layout("INDIRECT(A1)"),
};
// A literal or an arithmetic expression has no address. A selected
// reference keeps its worksheet, origin, dimensions and cell types.
const cell = [true, 3, 2, 1, 1, "$B$3", true, "=B2*2", 20, 2, 2, 1, 1, 2, 2, 3];
const expectedRows = {
  cell: cell,
  area: [true, 9, 5, 3, 2, "$B$2", false, "#N/A", 60, 1, 66, 6, 5, 65, 11, 72],
  text: [true, 3, 1, 1, 1, "$A$3", false, "#N/A", 2, 0, 0, 0, 0, 0, "#DIV/0!", 124],
  conditional: cell,
  ranges: [true, 9, 5, 3, 2, "$B$2", false, "#N/A", 60, 1, 66, 6, 5, 65, 11, 72],
  lookup: [true, 3, 3, 1, 1, "$C$3", false, "#N/A", 0, 20, 20, 1, 1, 20, 20, 21],
  remote: [true, 3, 2, 1, 1, "$B$3", true, "=B2*2", 200, 20, 20, 1, 1, 20, 20, 21],
  computed: cell,
  blank: [true, 6, 1, 1, 1, "$A$6", false, "#N/A", 0, 0, 0, 0, 0, 0, "#DIV/0!", 1],
  logical: [true, 4, 1, 1, 1, "$A$4", false, "#N/A", 3, 0, 0, 0, 0, 0, "#DIV/0!", 2],
  error: [true, 5, 1, 1, 1, "$A$5", true, "=1/0", 0, "#DIV/0!", "#DIV/0!", 0, 0, 0, "#DIV/0!", "#DIV/0!"],
  literal: [
    false,
    "#VALUE!",
    "#VALUE!",
    1,
    1,
    "#REF!",
    false,
    "#N/A",
    "#VALUE!",
    123,
    123,
    1,
    1,
    123,
    123,
    124,
  ],
  value: [false, "#VALUE!", "#VALUE!", 1, 1, "#REF!", false, "#N/A", "#VALUE!", 2, 2, 1, 1, 2, 2, 3],
  dynamic: cell,
};
const gridValues = [false, 1, 1, 3, 2, "#REF!", false, "#N/A", "#VALUE!", 1, 66, 6, 5, 65, 11, 72];
for (const [name, forms] of Object.entries(suites)) {
  test("Branch results / " + name + " across ten paths and sixteen consumers", async (t) => {
    const fallback = name === "conditional" || name === "ranges";
    const want = {};
    for (const k of Object.keys(forms)) {
      const row = +k.slice(1) - 1;
      // IFERROR and IFNA return values. Compare them to the same
      // computed values, separately from the address-preserving paths.
      const valueOnly = fallback && /^[J-M]/.test(k);
      want[k] = (valueOnly ? (name === "conditional" ? expectedRows.value : gridValues) : expectedRows[name])[
        row
      ];
    }
    const e = await openEditor(t, () => make(forms), "select-" + name);
    await e.cycle(want, async (cells, { zip }) => {
      verify(cells, forms, want);
      if (["cell", "area", "conditional", "ranges"].includes(name)) {
        // Calc's FORMULATEXT over a multi-cell range and its array
        // treatment of SWITCH and IFS differ from the direct control.
        const values = Object.fromEntries(
          Object.entries(want).filter(
            ([k]) => (fallback ? /^[E-G]/ : /^[E-IN]/).test(k) && ![6, 7, 8].includes(+k.slice(1)),
          ),
        );
        await recalculate([{ zip, values }]);
      }
    });
  });
}
const edges = {
  E1: "CHOOSE(1.9,10,20)",
  E2: "CHOOSE(2.9,10,20)",
  E3: "CHOOSE(0,10,20)",
  E4: "CHOOSE(-1,10,20)",
  E5: "CHOOSE(3,10,20)",
  E6: 'CHOOSE("2",10,20)',
  E7: "CHOOSE(,10,20)",
  E8: "CHOOSE(1,,20)",
  E9: "CHOOSE(2,10,)",
  E10: "CHOOSE(NA(),10,20)",
  E11: "CHOOSE(2,1/0,17)",
  E12: "CHOOSE(1,17,NA())",
  E13: "CHOOSE(2,17,1/0)",
  E14: "CHOOSE(TRUE,10,20)",
  E15: "CHOOSE(FALSE,10,20)",
  E16: "CHOOSE(2,10,A6)",
  F1: "IF(FALSE,F1,5)",
  F2: "IF(TRUE,6,F2)",
  F3: "CHOOSE(2,F3,7)",
  F4: "CHOOSE(1,8,F4)",
  F5: "IF(A2>0,9,F5)",
  F6: "CHOOSE(A2,F6,10)",
  F7: "IF(TRUE,11,F8)",
  F8: "F7+1",
  F9: "IF(FALSE,F10,12)",
  F10: "F9+1",
  F11: "IFERROR(1,F11)",
  F12: "IFNA(2,F12)",
  F13: "IFNA(1/0,F13)",
  F14: "IF(FALSE,SUM(F12:F14),14)",
  F15: 'IF(TRUE,"F15,(""C3"")",F15)',
  F16: "IF(TRUE,Rates!B3,$F$16)",
  G1: "SUM(B2:CHOOSE(A2,B3,B4))",
  G2: "SUM(CHOOSE(2,B3,B2):B4)",
  G3: "SUM(B2:IF(A2=2,B4,B3))",
  G4: "SUM(IF(TRUE,B2,B3):B4)",
  G5: "SUM(CHOOSE(A2,B2:B4,C2:C4))",
  G6: 'SUMIF(B2:B4,">1",CHOOSE(A2,B2,C2))',
  G7: 'SUMIF(B2:B4,">1",IF(TRUE,C2,B2))',
  G8: "SUM(OFFSET(CHOOSE(A2,B2,C2),0,-1,3,1))",
  G9: "SUM(OFFSET(IF(A2=2,C2,B2),0,-1,3,1))",
  G10: "ROW(XLOOKUP(A2,B2:B4,IF(TRUE,C2:C4,B2:B4)))",
  H1: "SUM(CHOOSE({1,2},B2:B4,C2:C4))",
  H2: "CHOOSE(1,99,B2:B4)",
  H6: "SUM(H2#)",
  H7: "IF(TRUE,99,B2:B4)",
  H11: "SUM(H7#)",
  H12: 'CHOOSE(1,10,INDIRECT("Bad"))',
  H13: "ISREF(CHOOSE(1,42,B2))",
  H14: "ISREF(IF(TRUE,42,B2))",
  H15: "ISREF(CHOOSE({1,2},B2:B4,C2:C4))",
  H16: "ISREF(IF({TRUE,FALSE},B2:B4,C2:C4))",
  I1: "CHOOSE({1,2},B2:B4,C2:C4)",
  I5: "SUM(I1#)",
  I6: "ROWS(I1#)",
  I7: "COLUMNS(I1#)",
  I9: "IF({TRUE,FALSE},B2:B4,C2:C4)",
  I13: "SUM(I9#)",
  I14: "ROWS(I9#)",
  I15: "COLUMNS(I9#)",
};

const expected = {
  E1: 10,
  E2: 20,
  E3: "#VALUE!",
  E4: "#VALUE!",
  E5: "#VALUE!",
  E6: 20,
  E7: "#VALUE!",
  E8: 0,
  E9: 0,
  E10: "#N/A",
  E11: 17,
  E12: 17,
  E13: "#DIV/0!",
  E14: 10,
  E15: "#VALUE!",
  E16: 0,
  F1: 5,
  F2: 6,
  F3: 7,
  F4: 8,
  F5: 9,
  F6: 10,
  F7: 11,
  F8: 12,
  F9: 12,
  F10: 13,
  G1: 6,
  G2: 6,
  G3: 6,
  G4: 6,
  G5: 60,
  G6: 50,
  G7: 50,
  G8: 6,
  G9: 6,
  G10: 3,
  H1: 66,
  H2: 99,
  H6: "#REF!",
  H7: 99,
  H11: "#REF!",
  H12: 10,
  H13: false,
  H14: false,
  H15: false,
  H16: false,
  I1: 1,
  J1: 10,
  I2: 2,
  J2: 20,
  I3: 3,
  J3: 30,
  I5: 66,
  I6: 3,
  I7: 2,
  I9: 1,
  J9: 10,
  I10: 2,
  J10: 20,
  I11: 3,
  J11: 30,
  I13: 66,
  I14: 3,
  I15: 2,
  F11: 1,
  F12: 2,
  F13: "#DIV/0!",
  F14: 14,
  F15: 'F15,("C3")',
  F16: 20,
};
test("CHOOSE truncation, errors, range endpoints, array selections and dormant back edges", async (t) => {
  const e = await openEditor(t, () => make(edges), "branch-cycles");
  const round = () => e.cycle(expected, (cells) => verify(cells, edges, expected));
  await round();
  await e.edit("A2", "1");
  const bytes = await e.save();
  const warning = e.prompts.shift();
  assert.match(warning, /Sales!F6/);
  assert.doesNotMatch(warning, /Sales!F[1-5]\b/);
  const { cells } = await inspect(bytes);
  assert.equal(cells.F6.f, edges.F6);
  assert.equal(cells.F6.v, undefined);
  saved(cells, "F5", 9);
  await e.edit("A2", "2");
  await round();
});

const live = {
  E1: 'CELL("address",CHOOSE(A2,B3,Rates!C4))',
  E2: "CHOOSE(A2,B3,Rates!C4)",
  E3: "ISFORMULA(IF(A2=1,B3,Rates!C4))",
  E4: "FORMULATEXT(IF(A2=1,B3,Rates!C4))",
  E5: "ROW(IF(A2=1,B3,Rates!C4))",
  E6: "SUM(OFFSET(CHOOSE(A2,B3,Rates!C4),0,-1))",
  F1: "SUM(CHOOSE(A2,B2:B4,Rates!C2:C4))",
  F2: 'SUMIF(B2:B4,">1",IF(A2=1,C2,Rates!C2))',
  F3: "ROW(XLOOKUP(2,B2:B4,CHOOSE(A2,B2:B4,Rates!C2:C4)))",
  G1: "CHOOSE(A2,B2:B4,Rates!C2:C3)",
  H1: "SUM(G1#)",
  H2: "ROWS(G1#)",
  I1: "IFERROR({1;2;3}/{1;0;1},B2:B4)",
  J1: "IFNA(IF({TRUE;FALSE;TRUE},B2:B4,NA()),C2:C4)",
};
const fixed = { I1: 1, I2: 2, I3: 3, J1: 1, J2: 20, J3: 3 };
const remote = {
  E1: "$C$4",
  E2: 300,
  E3: false,
  E4: "#N/A",
  E5: 4,
  E6: 30,
  F1: 600,
  F2: 500,
  F3: 3,
  G1: 100,
  G2: 200,
  H1: 300,
  H2: 2,
  ...fixed,
};
// OFFSET from B3 lands on A3, which contains numeric text and is ignored by SUM.
const local = {
  E1: "$B$3",
  E2: 2,
  E3: true,
  E4: "=B2*2",
  E5: 3,
  E6: 0,
  F1: 6,
  F2: 50,
  F3: 3,
  G1: 1,
  G2: 2,
  G3: 3,
  H1: 6,
  H2: 3,
  ...fixed,
};
test("Selecting a different sheet, changing a formula to an equal constant and shrinking a spill", async (t) => {
  const e = await openEditor(t, () => make(live), "live-branches");
  const round = (want) =>
    e.cycle(want, (cells) => {
      verify(cells, live, want);
      if (want === remote) assert.equal(cells.G3?.v, undefined);
    });
  await round(remote);
  await e.edit("A2", "1");
  await e.display(local);
  const constant = { ...local, E3: false, E4: "#N/A" };
  await e.edit("B3", "2");
  await e.display(constant);
  await press(e, "Control+z");
  await e.display(local);
  await press(e, "Control+y");
  await round(constant);
  await e.edit("A2", "2");
  await round(remote);
  await e.edit("A2", "1");
  await round(constant);
});
test("Discard only inactive formula reads when recalculating nested or spilling branches", async (t) => {
  const forms = {
    E1: "SUM(IF(A2=2,IF(ISFORMULA(B3),1,0),0))",
    E2: "SUM(CHOOSE(A2,0,IF(ISFORMULA(B3),1,0)))",
    E3: 'LEN(IF(A2=2,FORMULATEXT(B3),""))',
    E4: 'IF(A2=2,FORMULATEXT(B3),"off")',
    F1: "IF(A2=2,IF(ISFORMULA(B3),C2:C4,B2:B4),C2:C4)",
    G1: "SUM(F1#)",
    G2: "SUM(IF(A2=2,IF(ISFORMULA(B3),1,0),0))+IF(ISFORMULA(B3),2,0)",
  };
  const e = await openEditor(t, () => make(forms), "branch-identities");
  const common = { F1: 10, F2: 20, F3: 30, G1: 60 };
  const inactive = { E1: 0, E2: 0, E3: 0, E4: "off", G2: 0, ...common };
  await e.display({ E1: 1, E2: 1, E3: 5, E4: "=B2*2", G2: 3, ...common });
  await e.edit("A2", "1");
  await e.display({ ...inactive, G2: 2 });
  await e.edit("B3", "2");
  await e.cycle(inactive, (cells) => verify(cells, forms, inactive));
  await e.edit("A2", "2");
  const active = { E1: 0, E2: 0, E3: "#N/A", E4: "#N/A", G2: 0, F1: 1, F2: 2, F3: 3, G1: 6 };
  await e.cycle(active, (cells) => verify(cells, forms, active));
});
