import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { functionSpelling, invalidFunctionSpelling } from "../../src/modules/formula/function-spelling.js";

const names = {
  OptAdd:
    "_xlfn.LAMBDA(_xlpm.base,_xlop.delta,IF(_xlfn.ISOMITTED(_xlpm.delta),_xlpm.base+Sales!$C$1,_xlpm.base+_xlpm.delta))",
  Flag: "_xlfn.LAMBDA(_xlpm.base,_xlop.delta,_xlfn.ISOMITTED(_xlpm.delta))",
  OptPair:
    "_xlfn.LAMBDA(_xlop.xx,_xlop.yy,IF(_xlfn.ISOMITTED(_xlpm.xx),10,_xlpm.xx)+IF(_xlfn.ISOMITTED(_xlpm.yy),20,_xlpm.yy))",
  Nested: "_xlfn.LAMBDA(_xlpm.x,_xlop.delta,OptAdd(_xlpm.x,_xlpm.delta))",
  増額: "_xlfn.LAMBDA(_xlpm.数量,_xlop.係数,IF(_xlfn.ISOMITTED(_xlpm.係数),_xlpm.数量*3,_xlpm.数量*_xlpm.係数))",
};
async function make(forms, defs = {}) {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales");
  for (let i = 1; i <= 4; i++) {
    s.getCell("A" + i).value = i;
    s.getCell("B" + i).value = i * 10;
  }
  s.getCell("C1").value = 7;
  for (const [k, formula] of Object.entries(forms)) s.getCell(k).value = { formula };
  const z = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  if (Object.keys(defs).length) {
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
  }
  return z.generateAsync({ type: "nodebuffer" });
}

const basic = [
  ["LAMBDA(x,y,IF(ISOMITTED(y),99,x+y))(1,)", 99],
  ["LAMBDA(x,y,ISOMITTED(y))(1,)", true],
  ["LAMBDA(x,y,ISOMITTED(y))(1,0)", false],
  ['LAMBDA(x,y,ISOMITTED(y))(1,"")', false],
  ["LAMBDA(x,y,ISOMITTED(y))(1,FALSE)", false],
  ["LAMBDA(x,y,ISOMITTED(y))(1,A5)", false],
  ["LAMBDA(x,y,ISOMITTED(y))(1,NA())", false],
  ["LAMBDA(x,y,ISOMITTED(y))(1,1/0)", false],
  ["LAMBDA(x,y,IF(ISOMITTED(y),99,x+y))(1,3)", 4],
  ["LAMBDA(x,y,IF(ISOMITTED(y),99,x+y))(1)", "#VALUE!"],
  ["LAMBDA(x,[y],IF(ISOMITTED(y),99,x+y))(1)", 99],
  ["LAMBDA(x,y,x+y)(1,)", 1],
  ["LAMBDA(x,y,IF(ISOMITTED(x),100,0)+IF(ISOMITTED(y),1,0))(,)", 101],
  ["LAMBDA(x,y,IF(ISOMITTED(x),100,0)+IF(ISOMITTED(y),1,0))(,2)", 100],
  ["LAMBDA(x,y,z,IF(ISOMITTED(y),x+z,y))(1,,3)", 4],
  ["LET(fn,LAMBDA(x,y,IF(ISOMITTED(y),99,x+y)),fn(2,))", 99],
  ["LET(fn,LAMBDA(x,y,x+y),fn(3,6))", 9],
  ["LAMBDA(x,x+1)", "#CALC!"],
  ["LAMBDA(x,x+1)(2)", 3],
  ["LAMBDA(42)()", 42],
  ["LAMBDA(x,x+1)()", "#VALUE!"],
  ["LET(fn,LAMBDA(x,x+1),fn)", "#CALC!"],
  ["IFERROR(LAMBDA(x,x+1),17)", 17],
  ['LAMBDA(x,IF(x,1,2))("FALSE")', 2],
  ['LAMBDA(x,IF(x,1,2))("hello")', "#VALUE!"],
  ["LAMBDA(x,IF(x,1,2))(A5)", 2],
  ["LAMBDA(x,IF(x,1,2))(0)", 2],
  ["LAMBDA(x,IF(x,1,2))(TRUE)", 1],
  ["LAMBDA(x,IF(x,1,2))(1/0)", "#DIV/0!"],
  ["SUM(MAP(A1:A4,LAMBDA(x,IF(x,1,0))))", 4],
  ["SUM(MAP(A1:A4,LAMBDA(x,IF(ISOMITTED(x),99,1))))", 4],
  ["SUM(BYROW(A1:B4,LAMBDA(rw,SUM(rw))))", 110],
  ["SUM(BYCOL(A1:B4,LAMBDA(cl,SUM(cl))))", 110],
  ["REDUCE(0,A1:B4,LAMBDA(acc,v,acc+v))", 110],
  ["REDUCE(0,A1:B4,LAMBDA(acc,v,IF(v>5,acc+v,acc)))", 100],
  ["SUM(MAP(A1:B4,LAMBDA(x,x+1)))", 118],
  ["SUM(MAP(A1:A4,B1:B4,LAMBDA(x,y,x+y)))", 110],
  ["SUM(BYROW(A1:B4,LAMBDA(rw,INDEX(rw,1,2))))", 100],
  ["SUM(BYROW(A1:B4,LAMBDA(rw,IF(SUM(rw)>15,SUM(rw),0))))", 99],
  ["SUM(MAP(A1:A4,LAMBDA(x,x>2)))", 0],
  ["SUM(--MAP(A1:A4,LAMBDA(x,x>2)))", 2],
  ["SUM(A1:A4>2)", 0],
  ["SUM(--(A1:A4>2))", 2],
  ["SUM(IF(A1:A4>2,TRUE,FALSE))", 0],
  ["SUM(IF(A1:A4>2,1,0))", 2],
  ["SUM(MAP(A1:A4,LAMBDA(x,IF(x>2,1,0))))", 2],
  ["SUM(MAP(A1:A4,LAMBDA(x,LAMBDA(y,x+y)(2))))", 18],
  ["SUM(MAP(A1:A4,LAMBDA(x,LET(y,2,x+y))))", 18],
  ["SUM(MAP(A1:A4,LAMBDA(x,LET(fn,LAMBDA(y,y+x),fn(2)))))", 18],
  ["SUM(MAP(A1:A4,LAMBDA(x,LET(fn,LAMBDA(y,z,IF(ISOMITTED(z),y+x,z)),fn(2,)))))", 18],
  ["SUM(BYROW(A1:A4,LAMBDA(rw,rw)))", 10],
  ["SUM(BYCOL(A1:B1,LAMBDA(cl,cl)))", 11],
  ["SUM(BYROW(A1:B4,LAMBDA(rw,rw)))", "#CALC!"],
  ["SUM(MAP(A1:A4,LAMBDA(x,y,x)))", "#VALUE!"],
  ["LET(fn,LAMBDA(x,y,x+y),REDUCE(0,A1:B4,fn))", 110],
  ["LET(fn,LAMBDA(x,y,x+y),SUM(SCAN(0,A1:B4,fn)))", 340],
  ["SUM(MAP(A1:A4,LAMBDA(x,IF(x<3,NA(),x))))", "#N/A"],
  ["SUM(IFERROR(MAP(A1:A4,LAMBDA(x,IF(x<3,NA(),x))),0))", 7],
  ["LET(delta,4,SUM(MAP(A1:A4,LAMBDA(x,delta+x))))", 26],
  ["LAMBDA(a,b,IF(ISOMITTED(b),SUM(MAP(A1:A4,LAMBDA(x,x+a))),0))(2,)", 18],
  ["ISOMITTED(A5)", false],
  ["SUM(MAP(A1:A5,LAMBDA(x,IF(ISBLANK(x),100,x))))", 110],
  ["LAMBDA(x,TYPE(x))(A5)", 1],
  ["SUM(MAP(A1:A5,LAMBDA(x,IF(ISOMITTED(x),100,x))))", 10],
];

const optional = [
  ["OptAdd(10)", 17],
  ["OptAdd(10,0)", 10],
  ["OptAdd(10,A5)", 10],
  ["OptAdd(10,1/0)", "#DIV/0!"],
  ["OptAdd(10,3)", 13],
  ["OptAdd()", "#VALUE!"],
  ["OptAdd(10,2,5)", "#VALUE!"],
  ["OptAdd(10,)", 17],
  ["Flag(2)", true],
  ["Flag(2,)", true],
  ["Flag(2,0)", false],
  ["Flag(2,A5)", false],
  ['Flag(2,"")', false],
  ["Flag(2,FALSE)", false],
  ["Flag(2,NA())", false],
  ["Flag(2,1/0)", false],
  ["OptPair()", 30],
  ["OptPair(3)", 23],
  ["OptPair(3,4)", 7],
  ["OptPair(,4)", 14],
  ["OptPair(,)", 30],
  ["OptPair(0,0)", 0],
  ["OptPair(A5,)", 20],
  ["OptPair(0,)", 20],
  ["Nested(5)", 12],
  ["Nested(5,2)", 7],
  ["Nested(5,A5)", 5],
  ["Nested(5,0)", 5],
  ["増額(4)", 12],
  ["増額(4,2)", 8],
  ["増額(4,A5)", 0],
  ["増額(4,0)", 0],
  ["LAMBDA(x,[y],y)(1)", 0],
  ["LAMBDA(x,y,ISBLANK(y))(1,)", true],
  ["LAMBDA(x,y,ISBLANK(y))(1,A5)", true],
  ["LAMBDA(x,y,ISBLANK(y))(1,0)", false],
  ["LAMBDA(x,[y],ISOMITTED(y))(1)", true],
  ["LAMBDA([x],ISOMITTED(x))()", true],
  ["LAMBDA(x,[y],ISOMITTED((y)))(1)", true],
  ["LAMBDA(x,[y],LET(z,2,IF(ISOMITTED(y),x+z,y)))(2)", 4],
  ["LAMBDA(x,[y],IF(ISOMITTED(y),x+y,y))(2)", 2],
  ["LET(fn,LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y)),fn(2))", 2],
  ["LET(fn,LAMBDA([v],IF(ISOMITTED(v),42,v)),fn())", 42],
  ["LAMBDA(x,[y],LAMBDA(z,IF(ISOMITTED(y),x+z,y))(3))(2)", 5],
  ["LET(x,99,LAMBDA([x],IF(ISOMITTED(x),10,x))())", 10],
  ["LAMBDA(x,[y],LET(y,7,ISOMITTED(y)))(2)", false],
  ["LAMBDA(a,[b],IF(ISOMITTED(b),SUM(MAP(A1:A4,LAMBDA(x,x+a))),b))(2)", 18],
  ["LET(ad,LAMBDA(x,[y],IF(ISOMITTED(y),x*2,x+y)),SUM(MAP(A1:A4,LAMBDA(v,ad(v)))))", 20],
  ["LAMBDA(x,[x],x)(1)", "#VALUE!"],
  ["LAMBDA([x],y,x+y)(1,2)", "#VALUE!"],
  ["LAMBDA(x,y,x+y)(1)", "#VALUE!"],
  ["LAMBDA(x,x)(1,2)", "#VALUE!"],
  ["LAMBDA(x,ISOMITTED(x))()", "#VALUE!"],
  ["LAMBDA(x,ISOMITTED(x))(NA())", false],
  ["LAMBDA(x,ISERROR(x))(1/0)", true],
  ["LAMBDA(x,IFERROR(x,9))(1/0)", 9],
  ['LAMBDA(x,IFS(x,1,TRUE,2))("FALSE")', 2],
  ["LAMBDA(x,IFS(x,1,TRUE,2))(A5)", 2],
  ['LAMBDA(x,IFS(x,1,TRUE,2))("hello")', "#VALUE!"],
  ['LAMBDA(x,IF(x,1,2))("")', 2],
  ['LAMBDA(x,IF(x,1,2))("0")', "#VALUE!"],
  ["LAMBDA(x,IF(x,1,2))(FALSE)", 2],
  ["LAMBDA(x,IF(x,1,2))(-1)", 1],
  ["LAMBDA(x,IF(x,x/0,3))(0)", 3],
  ["LAMBDA(x,[extra],IF(ISOMITTED(extra),x+2,x+extra))(5)", 7],
  ["LAMBDA(数量,[割引],IF(ISOMITTED(割引),数量,数量-割引))(15)", 15],
  ["LAMBDA(数量,[割引],IF(ISOMITTED(割引),数量,数量-割引))(15,3)", 12],
  ["LAMBDA(x,[offsetX],IF(ISOMITTED(offsetX),x,x+offsetX))(2,7)", 9],
  ["LET(fn,LAMBDA(x,[y],x+IF(ISOMITTED(y),1,y)),SUM(MAP(A1:A4,fn)))", 14],
  ["SUM(MAP(A1:A4,OptAdd))", 38],
  ["SUM(BYROW(A1:A4,LAMBDA(x,[v],IF(ISOMITTED(v),SUM(x),v))))", 10],
  ["REDUCE(0,A1:A4,LAMBDA(a,x,[y],a+x+IF(ISOMITTED(y),1,y)))", 14],
  ['LAMBDA(x,[y],IF(ISOMITTED(y),x,"[x]"))(2,3)', "[x]"],
  ['LAMBDA(x,[y],IF(ISOMITTED(y),x,"[x]"))(2)', 2],
  ["LAMBDA(x,LAMBDA(y,x+y))(2)", "#CALC!"],
  ["LET(fn,LAMBDA(x,x*2),fn(3))", 6],
  ["IF(TRUE,LAMBDA(x,x),0)", "#CALC!"],
  ["LAMBDA(x,x)+1", "#VALUE!"],
  ["SUM(LAMBDA(x,x))", "#VALUE!"],
  ['"a"&LAMBDA(x,x)', "#VALUE!"],
];

test("Optional LAMBDA declarations stay distinct from body references and table columns", () => {
  const display = "=LAMBDA(qty,[rate],IF(ISOMITTED(rate),Orders[rate],qty*rate))";
  const xml =
    "=_xlfn.LAMBDA(_xlpm.qty,_xlop.rate,IF(_xlfn.ISOMITTED(_xlpm.rate),Orders[rate],_xlpm.qty*_xlpm.rate))";
  assert.equal(functionSpelling(display, "xlsx"), xml);
  assert.equal(functionSpelling(xml, "xlsx"), xml);
  assert.equal(functionSpelling(xml, "display"), display);
  assert.equal(invalidFunctionSpelling(xml), undefined);
  assert.ok(invalidFunctionSpelling(xml.replace("_xlop.rate", "[rate]")));
  assert.equal(functionSpelling("=LAMBDA(x,[x])", "xlsx"), "=_xlfn.LAMBDA(_xlpm.x,[x])");
});

const address = (i) => String.fromCharCode(68 + Math.floor(i / 16)) + ((i % 16) + 1);
for (const [name, rows, defs] of [
  ["expressions", basic, {}],
  ["optional", optional, names],
]) {
  test(
    "Excel LAMBDA " + name + " preserve argument presence, selected branches and cached types",
    async (t) => {
      const forms = Object.fromEntries(rows.map(([f], i) => [address(i), f]));
      const expected = Object.fromEntries(rows.map(([, v], i) => [address(i), v]));
      const e = await openEditor(t, () => make(forms, defs), "lambda-" + name);
      const verify =
        (want) =>
        async (cells, { xml }) => {
          for (const [key, v] of Object.entries(want)) {
            saved(cells, key, v);
            const f = cells[key].f;
            assert.doesNotMatch(f, /\bCWS[A-Z]+\(/, key);
            assert.equal(invalidFunctionSpelling(f), undefined, key + " " + f);
            assert.equal(f, functionSpelling(forms[key], "xlsx"), key);
          }
          const book = await xml("workbook");
          for (const [k, expr] of Object.entries(defs))
            assert.equal(book.querySelector('definedName[name="' + k + '"]')?.textContent, expr, k);
        };
      await e.cycle(expected, verify(expected));
      if (rows === optional) {
        const changed = { ...expected, D1: 19, D8: 19, E9: 14, H6: 46 };
        await e.edit("C1", "9");
        await e.display(changed);
        await press(e, "Control+z");
        await e.display(expected);
        await press(e, "Control+y");
        await e.cycle(changed, verify(changed));
      } else await e.cycle(expected, verify(expected));
    },
  );
}

test("Omitted values and array predicates survive spills, branch edits and reopening", async (t) => {
  const forms = {
    D1: "LAMBDA(base,[delta],MAP(A1:A4,LAMBDA(item,item+IF(ISOMITTED(delta),base,delta))))(C1)",
    E1: "SUM(D1#)",
    F1: "LAMBDA(vals,IF(vals>2,vals*2,0))(A1:A4)",
    G1: "SUM(F1#)",
    H1: "IF(FALSE,LAMBDA(x,x),5)",
    H2: "CHOOSE(1,LAMBDA(x,x),5)",
    H3: "IF(TRUE,IF(FALSE,2,LAMBDA(x,x)),0)",
    H4: "SUM(SCAN(0,A1:A4,LAMBDA(a,x,[extra],a+x+IF(ISOMITTED(extra),1,extra))))",
    H5: "REDUCE(,A1,LAMBDA(x,x))",
    H6: "SUM(CHOOSECOLS(GROUPBY(A1:A4,B1:B4,LAMBDA(vals,total,[extra],SUM(vals)+IF(ISOMITTED(extra),1,extra)),0,0),2))",
    H7: "IFS(FALSE,0,TRUE,LAMBDA(x,x))",
    H8: "SWITCH(A1,1,LAMBDA(x,x),0)",
  };
  const e = await openEditor(t, () => make(forms), "lambda-spill");
  const initial = {
    D1: 8,
    D2: 9,
    D3: 10,
    D4: 11,
    E1: 38,
    F1: 0,
    F2: 0,
    F3: 6,
    F4: 8,
    G1: 14,
    H1: 5,
    H2: "#CALC!",
    H3: "#CALC!",
    H4: 30,
    H5: "#VALUE!",
    H6: 104,
    H7: "#CALC!",
    H8: "#CALC!",
  };
  const check = (want) =>
    e.cycle(want, (cells) => {
      for (const [k, v] of Object.entries(want)) saved(cells, k, v, !!forms[k]);
    });
  await check(initial);
  await e.edit("H1", "=LAMBDA(x,[y],IF(ISOMITTED(y),x*2,y))(C1)");
  await e.display({ H1: 14 });
  await e.edit("C1", "10");
  await e.edit("A2", "5");
  await check({ ...initial, D1: 11, D2: 15, D3: 13, D4: 14, E1: 53, F2: 10, G1: 24, H1: 20, H4: 39 });
});

// Calc versions without native LAMBDA support still provide an independent
// oracle for the arithmetic. Recalculate the controls without cached values.
test("Higher-order sums and coerced comparisons match independently recalculated controls", async (t) => {
  const forms = {
    D1: "SUM(BYROW(A1:B4,LAMBDA(x,SUM(x))))",
    D2: "SUM(MAP(A1:B4,LAMBDA(x,x+1)))",
    D3: "SUM(REDUCE(0,A1:B4,LAMBDA(a,x,a+x)))",
    D4: "SUM(A1:B4>2)",
    D5: "SUM(--(A1:B4>2))",
    E1: "SUM(A1:B4)",
    E2: "SUM(A1:B4)+COUNT(A1:B4)",
    E3: "SUM(A1:A4)+SUM(B1:B4)",
    E5: 'COUNTIF(A1:B4,">2")',
  };
  const e = await openEditor(t, () => make(forms), "lambda-controls");
  const controls = { E1: 110, E2: 118, E3: 110, E5: 6 };
  const want = { D1: 110, D2: 118, D3: 110, D4: 0, D5: 6, ...controls };
  await e.cycle(want, async (cells, { zip }) => {
    for (const [k, v] of Object.entries(want)) saved(cells, k, v);
    await recalculate([{ zip, values: controls }]);
  });
});
