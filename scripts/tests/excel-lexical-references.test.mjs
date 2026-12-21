import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, saved, press, inspect } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { functionSpelling, invalidFunctionSpelling } from "../../src/modules/formula/function-spelling.js";

const defs = {
  Keep: "_xlfn.LAMBDA(_xlpm.item,_xlpm.item)",
  Spot: "_xlfn.LAMBDA(_xlpm.arg,ROW(_xlpm.arg)*100+COLUMN(_xlpm.arg))",
  Area: "Sales!$B$2:$C$4",
};
async function make(forms, arrays = {}) {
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
  for (const [k, formula] of Object.entries(forms))
    s.getCell(k).value = arrays[k] ? { formula, shareType: "array", ref: k + ":" + arrays[k] } : { formula };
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

// One column per binding route. Exercise both the consumer inside the
// function and the consumer of a reference returned by the function.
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
const styles = [
  "@",
  "LAMBDA(x,~)(@)",
  "LET(x,@,~)",
  "LET(fn,LAMBDA(x,~),fn(@))",
  "LAMBDA(x,x)(@)",
  "Keep(@)",
  "LET(x,@,x)",
  "LET(fn,LAMBDA(x,x),fn(@))",
  "LET(x,@,LAMBDA(y,~)(x))",
  "LAMBDA(x,LET(y,x,~))(@)",
];
function layout(source) {
  const forms = {};
  for (const [i, style] of styles.entries())
    for (const [j, op] of ops.entries()) {
      const k = String.fromCharCode(69 + i) + (j + 1);
      forms[k] = (
        style.includes("~")
          ? style.replace("~", op.replaceAll("@", i >= 8 ? "y" : "x"))
          : op.replace("@", style)
      ).replaceAll("@", source);
    }
  return forms;
}
const div = "#DIV/0!",
  na = "#N/A",
  bad = "#VALUE!",
  ref = "#REF!";
const local = [true, 3, 2, 1, 1, "$B$3", true, "=B2*2", 20, 2, 2, 1, 1, 2, 2, 3];
const region = [true, 9, 5, 3, 2, "$B$2", false, na, 60, 1, 66, 6, 5, 65, 11, 72];
const scalar = (n) => [false, bad, bad, 1, 1, ref, false, na, bad, n, n, 1, 1, n, n, n + 1];
const checks = [
  ["cell", "B3", local],
  ["one", "B3:B3", local],
  ["dynamic", "INDIRECT(A1)", local],
  ["nested", "OFFSET(B2,A2-1,0)", local],
  ["index", "INDEX(B2:C4,A2,1)", local],
  ["fixed", "INDEX(B2:C4,2,1)", local],
  ["area", "B2:C4", region],
  ["named", "Area", region],
  ["remote", "Rates!B3", [true, 3, 2, 1, 1, "$B$3", true, "=B2*2", 200, 20, 20, 1, 1, 20, 20, 21]],
  ["lookup", "XLOOKUP(A2,B2:B4,C2:C4)", [true, 3, 3, 1, 1, "$C$3", false, na, 0, 20, 20, 1, 1, 20, 20, 21]],
  ["text", "A3", [true, 3, 1, 1, 1, "$A$3", false, na, 2, 0, 0, 0, 0, 0, div, 124]],
  ["bool", "A4", [true, 4, 1, 1, 1, "$A$4", false, na, 3, 0, 0, 0, 0, 0, div, 2]],
  ["blank", "A6", [true, 6, 1, 1, 1, "$A$6", false, na, 0, 0, 0, 0, 0, 0, div, 1]],
  ["error", "A5", [true, 5, 1, 1, 1, "$A$5", true, "=1/0", 0, div, div, 0, 0, 0, div, div]],
  ["scalar", "123", scalar(123)],
  ["value", "B3+0", scalar(2)],
];
const matchError = [1, 1, 0, 1, 0, 1, 1, 0, 1, 0, div, 1, 0, 1, div, 0];
const initial = {
  E1: 3,
  E2: 2,
  E3: true,
  E4: "=B2*2",
  E5: "$B$3",
  E6: 2,
  E7: 302,
  E8: 20,
  E9: 5,
  E10: 6,
  F1: 3,
  F2: true,
  F3: "=B2*2",
  F4: 20,
  F5: 3,
  F6: 3,
  F7: 6,
  F8: 3,
  F9: 50,
  F10: 5,
  G1: false,
  G2: false,
  G3: false,
  G4: ref,
  G5: ref,
  G6: ref,
  G7: bad,
  G8: false,
  G9: 1,
  G10: 123,
  H1: true,
  H2: true,
  H3: true,
  H4: 9,
  H5: 2,
  H6: 0,
  H7: div,
  H8: div,
  H9: div,
  H10: 0,
  I1: 2,
  I2: 3,
  I3: 4,
  J1: 9,
  K1: 2,
  L1: 3,
  M1: 5,
  I6: 2,
  I7: 3,
  I8: 4,
  J6: 9,
  K6: 2,
  L6: 3,
  M6: 5,
  I11: 60,
  I12: 66,
  I13: 9,
  I14: 0,
  I15: 0,
  I16: 1,
};
function matrix(values) {
  return Object.fromEntries(
    styles.flatMap((_, i) => values.map((v, j) => [String.fromCharCode(69 + i) + (j + 1), v])),
  );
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
for (const [name, source, values] of checks) {
  test("Scoped references / " + name + " across 10 routes and 16 consumers", async (t) => {
    const forms = layout(source),
      want = matrix(values);
    const e = await openEditor(t, () => make(forms), "lexical-" + name);
    await e.cycle(want, (cells) => verify(cells, forms, want));
  });
}

const ops2 = [
  "ROWS(@)",
  "COLUMNS(@)",
  'COUNTIF(@,">1")',
  'COUNTIF(@,"#DIV/0!")',
  'SUMIF(@,">1")',
  'SUMIF(@,"#DIV/0!",B2)',
  'COUNTIFS(@,"#DIV/0!")',
  'COUNTIFS(@,">1")',
  'SUMIFS(B2,@,"#DIV/0!")',
  'SUMIFS(B2,@,">1")',
  'AVERAGEIF(@,">1")',
  'AVERAGEIF(@,"#DIV/0!",B2)',
  'MAXIFS(B2,@,">1")',
  'MINIFS(B2,@,"#DIV/0!")',
  "COUNTIF(B2,@)",
  'COUNTIF(B2,">1")',
];
const sources = [
  "A5",
  "A5:A5",
  'INDIRECT("A5")',
  "INDEX(A4:A6,2)",
  "OFFSET(A4,1,0)",
  "LAMBDA(x,x)(A5)",
  "Keep(A5)",
  "LET(x,A5,x)",
  "LET(fn,LAMBDA(x,x),fn(A5))",
  "LAMBDA(x,LET(y,x,y))(A5)",
];
const errorForms = Object.fromEntries(
  sources.flatMap((s, i) =>
    ops2.map((o, j) => [String.fromCharCode(69 + i) + (j + 1), o.replaceAll("@", s)]),
  ),
);
test("A single error cell is a range operand, but a scalar criterion still propagates its error", async (t) => {
  const want = matrix(matchError);
  const e = await openEditor(t, () => make(errorForms), "lexical-errors");
  await e.cycle(want, async (cells, { zip }) => {
    verify(cells, errorForms, want);
    // Recalculate the direct and computed controls without cached results.
    // Calc does not support all LAMBDA forms in this workbook.
    const values = Object.fromEntries(
      Object.entries(want).filter(([k]) => /^[E-I]/.test(k) && ![13, 14].includes(+k.slice(1))),
    );
    await recalculate([{ zip, values }]);
  });
});

const live = {
  E1: "ROW(Keep(INDIRECT(A1)))",
  E2: "COLUMN(Keep(INDIRECT(A1)))",
  E3: "ISFORMULA(Keep(INDIRECT(A1)))",
  E4: "FORMULATEXT(Keep(INDIRECT(A1)))",
  E5: 'CELL("address",Keep(INDIRECT(A1)))',
  E6: "SUM(Keep(INDIRECT(A1)))",
  E7: "Spot(INDIRECT(A1))",
  E8: "LET(src,INDIRECT(A1),SUM(OFFSET(src,0,1)))",
  E9: 'LET(src,INDIRECT(A1),SUMIF(B2:B4,">0",src))',
  E10: "SUM(B2:Keep(B4))",
  F1: "LET(fn,LAMBDA(x,x),ROW(fn(INDEX(B2:B4,A2))))",
  F2: "LET(x,INDEX(B2:C4,A2,1),ISFORMULA(x))",
  F3: "LET(x,INDEX(B2:C4,A2,1),FORMULATEXT(x))",
  F4: "LET(x,INDEX(B2:C4,A2,1),SUM(OFFSET(x,0,1)))",
  F5: "LAMBDA(x,ROW(INDEX(x,A2,1)))(B2:C4)",
  F6: "LET(x,B2:C4,COLUMN(INDEX(x,A2,2)))",
  F7: "LET(x,B2:B4,SUM(x))",
  F8: "ROW(LET(x,B2:C4,INDEX(x,A2,1)))",
  F9: 'SUMIF(B2:B4,">1",Keep(C2))',
  F10: "LET(x,B2,fn,LAMBDA(y,ROW(x)+COLUMN(y)),fn(C3))",
  G1: "ISREF(Keep(B3+0))",
  G2: 'ISREF(Keep(INDIRECT("NotARef")))',
  G3: "ISREF(Keep({1,2}))",
  G4: 'COUNTIF(Keep(INDIRECT("NotARef")),">0")',
  G5: 'ROWS(Keep(INDIRECT("NotARef")))',
  G6: "SUM(OFFSET(Keep(B2),-2,0))",
  G7: "SUM(OFFSET(Keep(7),1,0))",
  G8: "ISREF(Keep(XLOOKUP(999,B2:B4,C2:C4,42)))",
  G9: 'COUNT(Keep("123"))',
  G10: 'SUM(Keep("123"))',
  H1: "LAMBDA(x,ISREF(x))(A5)",
  H2: "LET(x,A5,ISERROR(x))",
  H3: "LET(x,A6,ISBLANK(x))",
  H4: "LET(x,A5,IFERROR(x,9))",
  H5: 'SUMIF(A5,"#DIV/0!",Keep(B3))',
  H6: 'SUMIF(A5,">1",Keep(A5))',
  H7: 'SUMIF(B3,">0",Keep(A5))',
  H8: "COUNTIF(B3,Keep(A5))",
  H9: "SUM(Keep(A5))",
  H10: "SUM(Keep(A4))",
  I1: "LAMBDA(x,ROW(x))(B2:B4)",
  J1: "SUM(I1#)",
  K1: "COLUMN(Keep(B2:C4))",
  M1: "SUM(K1#)",
  I6: "ROW(Keep(B2:C4))",
  J6: "SUM(I6#)",
  K6: "LAMBDA(x,COLUMN(x))(B2:C4)",
  M6: "SUM(K6#)",
  I11: "SUM(Keep(INDEX(B2:C4,0,A2)))",
  I12: "SUM(Keep(Area))",
  I13: "SUM(LAMBDA(x,ROW(x))(B2:B4))",
  I14: "SUM(Keep(A6))",
  I15: "SUM(Keep(A3))",
  I16: "SUM(Keep(TRUE))",
};
const arrays = { K1: "L1", I6: "I8" };
test("Scoped references / retarget, replace a formula with its value, undo, redo and reopen", async (t) => {
  const e = await openEditor(t, () => make(live, arrays), "lexical-edits");
  const check = (want) =>
    e.cycle(want, (cells) => {
      verify(cells, live, want);
      for (const [a, b] of Object.entries({ ...arrays, I1: "I3", K6: "L6" }))
        assert.equal(cells[a].ref, a + ":" + b);
    });
  await check(initial);
  const constant = { ...initial, E3: false, E4: na, F2: false, F3: na };
  await e.edit("B3", "2");
  await e.display(constant);
  await press(e, "Control+z");
  await e.display(initial);
  await press(e, "Control+y");
  await e.display(constant);
  await e.edit("A1", "Rates!B3");
  const moved = { ...constant, E3: true, E4: "=B2*2", E6: 20, E8: 200, E9: 50 };
  await e.display(moved);
  await e.edit("A2", "3");
  const changed = { ...moved, F1: 4, F4: 30, F5: 4, F8: 4, I11: ref };
  await check(changed);
  await e.edit("A1", "C4");
  await check({ ...changed, E1: 4, E2: 3, E3: false, E4: na, E5: "$C$4", E6: 30, E7: 403, E8: 0, E9: 30 });
});
test("Scoped references / only unresolved results omit their cache, then recover on edit", async (t) => {
  const forms = {
    E1: "LAMBDA(x,ROW(x))(B2:B4)",
    E3: "40+2",
    F1: "SUM(Keep(B2:B4))",
    G1: "ISREF(Keep(B3))",
    H1: "ROWS(1/0)",
    H2: 'COUNTIF(INDIRECT("invalid address"),">1")',
    H3: "COUNTIF(A5,1/0)",
    H4: 'SUM(OFFSET(Keep(INDIRECT("invalid address")),0,1))',
    H5: "SUM(OFFSET(Keep(1/0),0,1))",
    H6: "SUM(OFFSET(Keep(B2),-2,0))",
    H7: "SUM(OFFSET(Keep(23),0,0))",
    H8: 'SUMIF(A5,"#DIV/0!",A5)',
    H9: 'LET(x,INDIRECT("A5"),COUNTIF(x,"#DIV/0!"))',
  };
  const e = await openEditor(t, () => make(forms), "lexical-blocked");
  const good = {
    F1: 6,
    G1: true,
    H1: div,
    H2: ref,
    H3: div,
    H4: ref,
    H5: div,
    H6: ref,
    H7: bad,
    H8: div,
    H9: 1,
  };
  const blocked = { ...good, E1: "#SPILL!", E3: 42 };
  await e.display(blocked);
  const bytes = await e.save();
  const warning = e.prompts.shift();
  assert.match(warning, /Sales!E1/);
  assert.doesNotMatch(warning, /Sales![FGH]/);
  const { cells } = await inspect(bytes);
  assert.equal(cells.E1.v, undefined);
  verify(cells, forms, { ...good, E3: 42 });
  await e.open("blocked.xlsx", bytes);
  await e.tick();
  await e.display(blocked);
  await e.sel("E3");
  await press(e, "Delete");
  const fixed = { ...good, E1: 2, E2: 3, E3: 4 };
  delete forms.E3;
  await e.cycle(fixed, (cells) => verify(cells, forms, fixed));
});
test("A failed imported reference is not a spill, but an actual error cell has dimensions", async (t) => {
  const forms = {
    E1: "INDIRECT(A1)",
    F1: "ROWS(E1#)",
    F2: "COLUMNS(E1#)",
    F3: "ISREF(E1#)",
    F4: 'COUNTIF(E1#,"#DIV/0!")',
    F5: "ROWS(Keep(E1#))",
    F6: "ISREF(Keep(E1#))",
    F7: 'LET(x,E1#,COUNTIF(x,"#DIV/0!"))',
    G1: "ROWS(E1)",
    G2: "COLUMNS(E1)",
    G3: "ISREF(E1)",
    G4: "SUM(ROW(E1#))",
    G5: "SUM(COLUMN(E1#))",
    G6: 'SUM(ROW(INDIRECT("E1#")))',
  };
  const e = await openEditor(t, () => make(forms, { E1: "E3" }), "lexical-spill-identity");
  const good = {
    E1: 1,
    E2: 2,
    E3: 3,
    F1: 3,
    F2: 1,
    F3: true,
    F4: 0,
    F5: 3,
    F6: true,
    F7: 0,
    G1: 1,
    G2: 1,
    G3: true,
    G4: 6,
    G5: 5,
    G6: 6,
  };
  const error = { ...good, G4: 1, G6: 1, E1: div, E2: undefined, E3: undefined, F1: 1, F4: 1, F5: 1, F7: 1 };
  const missing = { ...error, E1: ref, F1: ref, F2: ref, F3: false, F4: ref, F5: ref, F6: false, F7: ref };
  const cycle = (want) =>
    e.cycle(want, (cells) => {
      for (const [k, v] of Object.entries(want)) {
        if (v === undefined) assert.equal(cells[k]?.v, undefined, k);
        else saved(cells, k, v, k in forms);
      }
      assert.equal(cells.E1.ref, want === good ? "E1:E3" : "E1:E1");
    });
  await e.edit("A1", "B2:B4");
  await cycle(good);
  await e.edit("A1", "A5");
  await cycle(error);
  await e.edit("A1", "NotAnAddress");
  await cycle(missing);
  await e.edit("A1", "B2:B4");
  await cycle(good);
});
