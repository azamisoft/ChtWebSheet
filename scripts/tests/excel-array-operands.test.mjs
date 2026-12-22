import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { column, openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { scalarArrayFormula } from "../../src/modules/formula/array-context.js";
import { functionSpelling } from "../../src/modules/formula/function-spelling.js";

const sources = [
  "B2:B5", "(B2:B5)", "Rates!B2:B5", "OFFSET(B2,0,0,4)", "INDEX(B2:B5,0)",
  "INDIRECT(A1)", "IF(TRUE,B2:B5,0)", "CHOOSE(1,B2:B5,0)", "LET(z,B2:B5,z)", "VSTACK(B2:B3,B4:B5)",
];
const data = [-1, 2, -3, 4], positive = [1, 2, 3, 4];
const arithmetic = [
  ["ABS(@)", positive],
  ["POWER(@,2)", [1, 4, 9, 16]],
  ["ROUND(@,0)", data],
  ["SIGN(@)", [-1, 1, -1, 1]],
  ["LEN(@)", [2, 1, 2, 1]],
  ['VALUE(TEXT(@,"0"))', data],
  ["-@", [1, -2, 3, -4]],
  ["MOD(@,5)", [4, 2, 2, 4]],
  ["IF(@>0,@,0)", [0, 2, 0, 4]],
  ["IFERROR(ABS(@),0)", positive],
  ["LET(v,@,ABS(v))", positive],
  ["@+1", [0, 3, -2, 5]],
  ["SQRT(ABS(@)^2)", positive],
  ["ABS(@+1)", [0, 3, 2, 5]],
  ["--ISNUMBER(@)", [1, 1, 1, 1]],
  ["IFERROR(@/0,C2:C5)", [10, 20, 30, 40]],
];
function readers(values) {
  const sum = values.reduce((s, x) => s + x, 0);
  const weighted = values.reduce((s, x, i) => s + x * (i + 1), 0);
  return [
    ["SUM(@)", sum],
    ["COUNT(@)", 4],
    ["ROWS(@)", 4],
    ["COLUMNS(@)", 1],
    ["INDEX(@,2,1)", values[1]],
    ["SUM(INDEX(@,0,1))", sum],
    ["SUMPRODUCT(@)", sum],
    ["SUMPRODUCT(@,{1;2;3;4})", weighted],
    ["SUMPRODUCT(--ISNUMBER(@))", 4],
    ["MATCH(INDEX(@,3,1),@,0)", values.indexOf(values[2]) + 1],
    ["SUM(IFERROR(@,0))", sum],
    ["SUMPRODUCT(IFERROR(@,0),{1;2;3;4})", weighted],
    ["SUM(INDEX(@,4,1))", values[3]],
    ["SUM(INDEX(@,1,1))", values[0]],
    ["SUM(INDEX(@,3,1))", values[2]],
    ["ROWS(INDEX(@,0))", 4],
  ];
}

// Each transform produces 1, 2, 3, 4. Vary which argument receives the
// computed array without changing the expected search positions or values.
const keys = [
  "ABS(@)", "IF(@<0,-@,@)", "SQRT(@*@)", "POWER(ABS(@),1)", "ABS(@)+0",
  "MOD(10,ABS(@)+10)-10+ABS(@)", "INT(ABS(@))", "POWER(2,MATCH(ABS(@),A2:A5,0)*0)*ABS(@)",
  'VALUE(RIGHT("x"&ABS(@),1))',
];
const searches = [
  ["MATCH(3,@,0)", 3],
  ["XMATCH(3,@,0)", 3],
  ["XLOOKUP(3,@,C2:C5)", 30],
  ["XLOOKUP(3,A2:A5,@)", 3],
  ["VLOOKUP(3,@,1,FALSE)", 3],
  ["LOOKUP(3,@,C2:C5)", 30],
  ["LOOKUP(3,A2:A5,@)", 3],
  ["SUMPRODUCT(@)", 10],
  ["SUM(@)", 10],
  ["ROWS(@)", 4],
  ["INDEX(@,3)", 3],
  ["SUM(INDEX(@,0))", 10],
  ["SUMPRODUCT(ISNUMBER(@)*1)", 4],
  ["SUMPRODUCT(@,C2:C5)", 300],
  ["SUMPRODUCT(--(@>1))", 3],
  ["INDEX(C2:C5,MATCH(3,@,0))", 30],
];

function workbook(formulas) {
  const book = new Excel.Workbook(), sheet = book.addWorksheet("Sales");
  for (const s of [sheet, book.addWorksheet("Rates")]) {
    s.getCell("A1").value = "B2:B5";
    data.forEach((v, i) => {
      s.getCell("A" + (i + 2)).value = i + 1;
      s.getCell("B" + (i + 2)).value = v;
      s.getCell("C" + (i + 2)).value = (i + 1) * 10;
    });
  }
  for (const [a, formula] of Object.entries(formulas)) sheet.getCell(a).value = { formula };
  return book.xlsx.writeBuffer();
}

const nested = "LET(v,LET(z,B2:B5,z),ABS(v))";
async function recalcOperands(zip, formulas, values) {
  // Calc can lose the inner name in a LET binding even with a constant
  // input. Keep the original in CWS. Test the two equivalent bindings
  // in one scope in a separate file, without replacing any calculated values.
  const refs = Object.keys(formulas).filter(a => formulas[a].includes(nested));
  if (!refs.length) return recalculate([{ zip, values }]);
  assert.equal(refs.length, 16);
  const copy = await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }));
  const path = "xl/worksheets/sheet1.xml";
  const xml = await copy.file(path).async("text");
  const source = functionSpelling(nested, "xlsx");
  const flat = functionSpelling("LET(z,B2:B5,v,z,ABS(v))", "xlsx");
  assert.equal(xml.split(source).length - 1, 17); // MATCH uses the expression twice.
  copy.file(path, xml.replaceAll(source, flat));
  const direct = { ...values };
  for (const a of refs) delete direct[a];
  await recalculate([{ zip, values: direct }, { zip: copy, values }]);
}

for (const [group, cases] of [
  ["value", arithmetic.map(([fn, values]) => [fn, readers(values)])],
  ["search", keys.map(fn => [fn, searches])],
]) {
  for (const [fn, checks] of cases) {
    test("Array operands / " + group + " / " + fn, async t => {
      const formulas = {}, values = {};
      sources.forEach((source, i) => {
        const c = String.fromCharCode(69 + i);
        const operand = fn.replaceAll("@", source);
        Object.assign(formulas, column(c, checks.map(([f]) => f.replaceAll("@", operand))));
        Object.assign(values, column(c, checks.map(([, v]) => v)));
      });
      const e = await openEditor(t, () => workbook(formulas), "array-" + group);
      await e.p.setViewportSize({ width: 1680, height: 970 });
      await e.cycle(values, async (cells, { zip }) => {
        for (const [a, v] of Object.entries(values)) {
          saved(cells, a, v);
          assert.equal(cells[a].f, functionSpelling(formulas[a], "xlsx"), a);
          if (group === "value" && [3, 4, 5, 6, 10, 13, 14, 15, 16].includes(+a.slice(1)))
            assert.equal(cells[a].ref, a + ":" + a, a);
          if (group === "search" && /^M([1-7]|16)$/.test(a))
            assert.equal(cells[a].ref, a + ":" + a, a);
        }
        await recalcOperands(zip, formulas, values);
      });
    });
  }
}


test("Array operands / distinguish mapped parameters, scalar offsets and native inputs", () => {
  for (const f of [
    "INDEX(ABS(A1:A4),2)", "INDEX(POWER(2,B1:B4),2)", "ROWS(MOD(10,Table1[Qty]))",
    "COLUMNS(LEN((A2:D2)))", "ROWS(ABS(INDIRECT(A1)))", "INDEX(ABS(F2#),1,2)",
    "MATCH(1,ABS(LET(items,A2:A4,items)),0)", "HLOOKUP(1,LET(items,A2:D2,items),1,FALSE)",
    "_xlfn.XLOOKUP(1,A2:A4,ABS(_xlfn.LET(_xlpm.z,B2:B4,_xlpm.z)))",
  ]) assert.equal(scalarArrayFormula("=" + f), true, f);
  for (const f of [
    "INDEX(A1:A4,ABS(B2))", "INDEX(A1:A4,2+ROUND(B2,0))", "ROWS(ABS(@A2:A5))",
    "INDEX(ABS(Table1[@Qty]),1)", "ROWS(ABS(SUM(A2:A5)))", "ROWS(OFFSET(A1,-1,0,4))",
    'ROWS(TEXTAFTER(A1:A4,"-",-1))', "ROWS(FILTER(A2:A4,B2:B4>0))",
    "MATCH(LET(z,2,z),A2:A5,0)", "XLOOKUP(4,A2:A5,B2:B5,LET(z,10,z+1))",
    "XLOOKUP(4,A2:A5,B2:B5,LET(z,SUM(C2:C5),z+1))", "SUMPRODUCT(ABS(B2:B5),A2:A5)",
  ]) assert.equal(scalarArrayFormula("=" + f), false, f);
});

test("Array operands / horizontal and vertical spills resize through save, undo and reopen", async t => {
  const forms = {
    E2: "SEQUENCE(D1,1,-4,1)",
    F2: "SEQUENCE(1,D1,-4,1)",
    K1: "ROWS(ABS(E2#))",
    K2: "COLUMNS(ABS(F2#))",
    K3: "SUM(INDEX(ABS(E2#),0,1))",
    K4: "INDEX(ABS(F2#),1,2)",
    K5: "HLOOKUP(3,ABS(LET(line,F2#,line)),1,FALSE)",
    K6: "MATCH(3,ABS(LET(line,E2#,line)),0)",
    K7: "XLOOKUP(3,ABS(LET(line,E2#,line)),E2#)",
    K8: "INDEX(POWER(2,ABS(E2#)),2,1)",
  };
  const e = await openEditor(t, async () => {
    const book = new Excel.Workbook(), sheet = book.addWorksheet("Sales");
    sheet.getCell("D1").value = 4;
    for (const [a, formula] of Object.entries(forms)) sheet.getCell(a).value = { formula };
    return book.xlsx.writeBuffer();
  }, "operand-spills");
  const want = n => ({
    D1: n, E2: -4, E3: -3, F2: -4, G2: -3,
    E4: n === 4 ? -2 : undefined, E5: n === 4 ? -1 : undefined,
    H2: n === 4 ? -2 : undefined, I2: n === 4 ? -1 : undefined,
    ...column("K", [n, n, n === 4 ? 10 : 7, 3, 3, 2, -3, 8]),
  });
  const check = n => e.cycle(want(n), (cells) => {
    assert.equal(cells.E2.ref, n === 4 ? "E2:E5" : "E2:E3");
    assert.equal(cells.F2.ref, n === 4 ? "F2:I2" : "F2:G2");
    for (const [a, f] of Object.entries(forms)) {
      const native = f.replace(/([A-Z]\d+)#/g, "_xlfn.ANCHORARRAY($1)");
      assert.equal(cells[a].f, functionSpelling(native, "xlsx"), a);
      if (a.startsWith("K")) assert.equal(cells[a].ref, a + ":" + a, a);
    }
    for (const [a, v] of Object.entries(want(n))) {
      if (v === undefined) assert.equal(cells[a]?.v, undefined, a);
      else saved(cells, a, v, !!forms[a]);
    }
  });
  await check(4);
  await e.edit("D1", "2");
  await e.display(want(2));
  await press(e, "Control+z");
  await e.display(want(4));
  await press(e, "Control+y");
  await check(2);
  await e.edit("D1", "4");
  await check(4);
});
