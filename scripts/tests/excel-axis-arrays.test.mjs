import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, saved, press, inspect } from "./helpers/excel-editor.mjs";
import { scalarArrayFormula } from "../../src/modules/formula/array-context.js";
import { recalculate } from "./helpers/excel-recalculate.mjs";

const q = "'Q1 O''Brien'!";
const refs = [
  "B2:C4",
  "_xlfn.ANCHORARRAY(E2)",
  'INDIRECT("E2#")',
  "INDIRECT(A1)",
  'INDIRECT("Orders[[Qty]:[Fee]]")',
  "Orders[[Qty]:[Fee]]",
  q + "B2:C4",
  "SpillBody",
  'INDIRECT("SpillBody")',
  "INDIRECT(A2)",
  'INDIRECT("SpillHome#")',
  "_xlfn.ANCHORARRAY(SpillHome)",
];

const col = (i) => String.fromCharCode(66 + i);
const viaSpill = (i) => [1, 2, 7, 8, 9, 10, 11].includes(i);
async function make(forms, arrays = {}, labels = ["Orders[[Qty]:[Fee]]", "E2#"]) {
  const w = new Excel.Workbook(),
    s = w.addWorksheet("Sales"),
    b = w.addWorksheet("Q1 O'Brien");
  b.addTable({
    name: "Orders",
    ref: "B1",
    columns: ["Qty", "Fee", "Rate"].map((name) => ({ name })),
    rows: [
      [1, 10, 100],
      [2, 20, 200],
      [3, 30, 300],
    ],
  });
  for (const i of [1, 2, 3]) {
    s.getCell("B" + (i + 1)).value = i;
    s.getCell("C" + (i + 1)).value = i * 10;
  }
  s.getColumn(1).width = 29;
  labels.forEach((v, i) => (s.getCell("A" + (i + 1)).value = v));
  for (const [k, formula] of Object.entries(forms))
    s.getCell(k).value = arrays[k] ? { formula, shareType: "array", ref: k + ":" + arrays[k] } : { formula };
  const z = await JSZip.loadAsync(await w.xlsx.writeBuffer());
  const p = "xl/workbook.xml",
    x = await z.file(p).async("string");
  const names =
    '<definedName name="SpillHome">Sales!$E$2</definedName><definedName name="SpillBody">_xlfn.ANCHORARRAY(Sales!$E$2)</definedName>';
  z.file(p, x.replace("<calcPr", "<definedNames>" + names + "</definedNames><calcPr"));
  return z.generateAsync({ type: "nodebuffer" });
}

// Both regions contain the same numbers. Coordinate consumers must still
// distinguish the source B2:C4 from the live spill in E2:F4.
test("Reference axes / 68 consumers across 12 reference paths survive save and reopen", async (t) => {
  const checks = [
    ["SUM(_)", 66],
    ["ROWS(_)", 3],
    ["COLUMNS(_)", 2],
    ["ISREF(_)", true],
    ["COUNT(_)", 6],
    ["COUNTA(_)", 6],
    ['COUNTIF(_,">2")', 4],
    ['SUMIF(_,">2")', 63],
    ["SUMPRODUCT(_,_)", 1414],
    ["SUMPRODUCT(_*2)", 132],
    ["SUM(INDEX(_,0,2))", 60],
    ["INDEX(_,2,2)", 20],
    ["SUM(OFFSET(_,0,0))", 66],
    ["SUM(OFFSET(_,1,0,2,2))", 55],
    ["SUM(INDEX(_,1,1):INDEX(_,3,2))", 66],
    ["MAX(_)", 30],
    ["MIN(_)", 1],
    ["AVERAGE(_)", 11],
    ["MEDIAN(_)", 6.5],
    ["LARGE(_,2)", 20],
    ["SMALL(_,2)", 2],
    ["STDEV(_)", Math.sqrt(137.6)],
    ["VAR(_)", 137.6],
    ["SUBTOTAL(9,_)", 66],
    ["SUBTOTAL(109,_)", 66],
    ["_xlfn.AGGREGATE(9,6,_)", 66],
    ["SUMSQ(_)", 1414],
    ["PRODUCT(_)", 36000],
    ["COUNTBLANK(_)", 0],
    ['SUMIFS(_,_,">2")', 63],
    ['COUNTIFS(_,">2")', 4],
    ['AVERAGEIF(_,">2")', 15.75],
    ['AVERAGEIFS(_,_,">2")', 15.75],
    ["SUM(_+1)", 72],
    ["SUM(_*2)", 132],
    ["SUM(TRANSPOSE(_))", 66],
    ["SUM(_xlfn.TOCOL(_))", 66],
    ["SUM(_xlfn._xlws.FILTER(_,INDEX(_,0,1)>1))", 55],
    ["SUM(_xlfn.LET(_xlpm.it,_,_xlpm.it))", 66],
    ["SUM(ABS(_))", 66],
    ["SUM(IFERROR(_,0))", 66],
    ["SUM(ROUND(_,0))", 66],
    ["SUM(_xlfn.UNIQUE(_))", 66],
    ["SUM(_xlfn._xlws.SORT(_))", 66],
    ["SUM(_xlfn.CHOOSECOLS(_,2))", 60],
    ["SUM(_xlfn.TAKE(_,2))", 33],
    ["SUM(_xlfn.DROP(_,1))", 55],
    ["SUM(_xlfn.BYROW(_,_xlfn.LAMBDA(_xlpm.x,SUM(_xlpm.x))))", 66],
    ["SUM(_xlfn.MAP(_,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)))", 72],
    ["SUM(_xlfn.REDUCE(0,_,_xlfn.LAMBDA(_xlpm.a,_xlpm.x,_xlpm.a+_xlpm.x)))", 66],
    ["SUM(MMULT(_,{1;1}))", 66],
    ["SUM(IF(_>1,_,0))", 65],
    ["SUM(FREQUENCY(_,{3;20}))", 6],
    ["SUM(POWER(_,2))", 1414],
    ["SUM(1*_)", 66],
    ["SUM(_^2)", 1414],
    ["SUM(_>2)", 0],
    ["SUM(1/_)", 121 / 60],
    ["SUM(1+_)", 72],
    ["SUM(-_)", -66],
    ["SUM(1-_)", -60],
    ["SUM(--_)", 66],
    ["SUM(_/10)", 6.6],
    ["SUM(_%)", 0.66],
    ["SUM(LEN(_))", 9],
    ['_xlfn.TEXTJOIN(",",TRUE,_)', "1,10,2,20,3,30"],
    ["SUM(ROW(_))", 9],
    ["SUM(COLUMN(_))", 5],
  ];
  // Numeric operations over structured fields also need array evaluation.
  const tableChecks = new Set([33, 34, 38, 39, 40, 41, 51, 53, 54, 55, 57, 58, 59, 60, 61, 62, 63, 64]);
  const forms = { E2: "INDIRECT(A1)" },
    expected = {},
    visible = {},
    independent = {};
  for (const [i, [expression, value]] of checks.entries())
    for (const [j, ref] of refs.entries()) {
      const k = col(j) + (i + 9);
      forms[k] = expression.replace(/(?<![a-z0-9.])_(?![a-z])/gi, ref);
      expected[k] = expression === "SUM(COLUMN(_))" && viaSpill(j) ? 11 : value;
      if (i < 5) visible[k] = expected[k];
      // Calc cannot use Excel's # references or ANCHORARRAY. Force real
      // recalculation of both axes for every non-spill form, including tables.
      if ((i >= 66 && !viaSpill(j)) || (j === 5 && tableChecks.has(i))) independent[k] = expected[k];
    }
  assert.equal(Object.keys(expected).length, 816);
  assert.equal(Object.keys(independent).length, 28);
  const e = await openEditor(t, () => make(forms), "reference-consumers");
  await e.p.setViewportSize({ width: 1730, height: 980 });
  const coordinates = Object.fromEntries(Object.entries(expected).filter(([k]) => +k.slice(1) >= 75));
  const checkAxes = async () => {
    await e.jump("B76");
    await e.display(coordinates);
    await e.jump("A1");
  };
  await checkAxes();
  await e.cycle(visible, async (cells, { zip }) => {
    for (const [k, v] of Object.entries(expected)) saved(cells, k, v);
    for (const i of tableChecks) assert.equal(cells["I" + (i + 9)].ref, "I" + (i + 9) + ":I" + (i + 9));
    for (const k of Object.keys(independent)) {
      assert.equal(cells[k].ref, k + ":" + k, k);
      assert.equal(cells[k].f, forms[k], k);
    }
    await recalculate([{ zip, values: independent }]);
  });
  await checkAxes();
});

test("Reference axes / selectors resize both dimensions and discard stale followers", async (t) => {
  const forms = {
    E2: "INDIRECT(A1)",
    B5: "ROW()",
    C5: "COLUMN()",
    D5: "ROW(B2)",
    E5: "COLUMN(C2)",
    F5: "ROW(B2:C2)",
    G5: "COLUMN(B2:B4)",
    H5: "SUMPRODUCT(ROW(B2:C4))",
    I5: "SUMPRODUCT(COLUMN(B2:C4))",
    J5: "SUM(ROW(OFFSET(B2,0,0,3,2)))",
    K5: "SUM(COLUMN(INDEX(B2:C4,2,0)))",
    L5: "_xlfn.SINGLE(ROW(B2:C4))",
    M5: "_xlfn.SINGLE(COLUMN(B2:C4))",
    B22: "ROW(2:4)",
    C22: "COLUMN(B:D)",
    F22: "ROW(OFFSET(B2,1,0,2,2))",
    G22: "COLUMN(INDEX(B2:C4,1,0))",
    J22: "ROW(B2:INDEX(B2:B4,3,1))",
    K22: "COLUMN(C4:B2)",
    N22: "ROW(B2:C4)+10",
    O22: "COLUMN(B2:C4)*2",
    B27: "ROW(B2:B4)",
    C27: "COLUMN(B2:C4)",
    F27: "ROW((B2:C4))",
    H27: 'ROW(INDIRECT("B2:C4"))',
    J27: 'COLUMN(INDIRECT("B2:C4"))',
    M27: "ROW(C4:B2)",
    O27: "COLUMN(OFFSET(B2,1,0,2,2))",
    B31: "SUM(ROW(2:4))",
    C31: "SUM(COLUMN(B:D))",
    D31: "SUM(ROW((B2:C4)))",
    E31: "SUM(COLUMN((B2:C4)))",
    F31: "SUM(ROW(C4:B2))",
    G31: "SUM(COLUMN(C4:B2))",
    B34: "ROW(B2:C4)",
    C34: "COLUMN(B2:C4)",
    D34: "ROW(OFFSET(B2,0,0,3,1))",
    E34: "COLUMN(INDIRECT(A1))",
    F34: "ROW(INDIRECT(A1))",
    G34: "ROW(2:4)",
    H34: "COLUMN(B:D)",
    I34: "ROW(B2:B4)",
    I35: "42",
  };
  const arrays = {
    B22: "B24",
    C22: "E22",
    F22: "F23",
    G22: "H22",
    J22: "J24",
    K22: "L22",
    N22: "N24",
    O22: "P22",
    B27: "B29",
    C27: "D27",
    F27: "F29",
    H27: "H29",
    J27: "K27",
    M27: "M29",
    O27: "P27",
  };
  const anchors = refs.map((ref, i) => {
    const x = col(i),
      y = 4 * (i % 4),
      r = 13 + Math.floor(i / 4);
    forms[x + "8"] = "ROW(" + ref + ")";
    forms[col(y) + r] = "COLUMN(" + ref + ")";
    forms[x + "17"] = "SUM(ROW(" + ref + "))";
    forms[x + "18"] = "SUM(COLUMN(" + ref + "))";
    arrays[x + "8"] = x + "10";
    arrays[col(y) + r] = col(y + 1) + r;
    return { x, y, r };
  });
  const e = await openEditor(t, () => make(forms, arrays), "reference-resize");
  await e.p.setViewportSize({ width: 1870, height: 1640 });
  const fixed = {
    B5: 5,
    C5: 3,
    D5: 2,
    E5: 3,
    F5: 2,
    G5: 2,
    H5: 9,
    I5: 5,
    J5: 9,
    K5: 5,
    L5: 2,
    M5: 2,
    B22: 2,
    B23: 3,
    B24: 4,
    C22: 2,
    D22: 3,
    E22: 4,
    F22: 3,
    F23: 4,
    G22: 2,
    H22: 3,
    J22: 2,
    J23: 3,
    J24: 4,
    K22: 2,
    L22: 3,
    N22: 12,
    N23: 13,
    N24: 14,
    O22: 4,
    P22: 6,
    B27: 2,
    B28: 3,
    B29: 4,
    C27: 2,
    D27: 3,
    F27: 2,
    F28: 3,
    F29: 4,
    H27: 2,
    H28: 3,
    H29: 4,
    J27: 2,
    K27: 3,
    M27: 2,
    M28: 3,
    M29: 4,
    O27: 2,
    P27: 3,
    B31: 9,
    C31: 9,
    D31: 9,
    E31: 5,
    F31: 9,
    G31: 5,
    B34: 2,
    C34: 2,
    D34: 2,
    G34: 2,
    H34: 2,
    I34: 2,
    I35: 42,
  };
  const error = "#REF!";
  for (const [label, h, w, start] of [
    [null, 3, 2, 2],
    ["Orders[#Data]", 3, 3, 2],
    ["Orders[Fee]", 3, 1, 3],
    ["Orders[Missing]", 0, 0, 0],
    [q + "B2:C3", 2, 2, 2],
    ["Orders[[Qty]:[Fee]]", 3, 2, 2],
  ]) {
    if (label) await e.edit("A1", label.startsWith("'") ? "'" + label : label);
    const want = { ...fixed, E34: start || error, F34: h ? 2 : error },
      end = { ...arrays };
    for (const [i, { x, y, r }] of anchors.entries()) {
      // A failed INDIRECT has no coordinates. E2# still identifies the
      // one-cell error at E2, which has both a row and a column.
      const [n, m, first] = i === 3 ? [h, w, start] : viaSpill(i) ? [h || 1, w || 1, 5] : [3, 2, 2];
      for (let j = 0; j < 3; j++) {
        want[x + (8 + j)] = j < n ? 2 + j : j ? undefined : error;
        want[col(y + j) + r] = j < m ? first + j : j ? undefined : error;
      }
      end[x + "8"] = x + (7 + Math.max(n, 1));
      end[col(y) + r] = col(y + Math.max(m, 1) - 1) + r;
      want[x + "17"] = n ? (n * (n + 3)) / 2 : error;
      want[x + "18"] = m ? (m * (2 * first + m - 1)) / 2 : error;
    }
    await e.cycle(want, async (cells, { zip }) => {
      for (const [k, v] of Object.entries(want)) {
        if (v === undefined) assert.equal(cells[k]?.v, undefined, k);
        else saved(cells, k, v, k in forms);
      }
      for (const [k, to] of Object.entries(end)) assert.equal(cells[k].ref, k + ":" + to, k);
      for (const k of [
        "B5",
        "C5",
        "D5",
        "E5",
        "F5",
        "G5",
        "L5",
        "M5",
        "B34",
        "C34",
        "D34",
        "E34",
        "F34",
        "G34",
        "H34",
        "I34",
      ]) {
        assert.equal(cells[k].ref, null, k);
        assert.equal(cells[k].f, forms[k], k);
      }
      if (!label)
        await recalculate([
          {
            zip,
            values: Object.fromEntries(
              [
                "H5",
                "I5",
                "J5",
                "K5",
                "B22",
                "C22",
                "F22",
                "G22",
                "J22",
                "K22",
                "B27",
                "C27",
                "B31",
                "C31",
                "D31",
                "E31",
                "F31",
                "G31",
              ].map((k) => [k, want[k]]),
            ),
          },
        ]);
    });
  }
});
test("Reference axes / new formulas, blockers, cancel, undo and recovery preserve typed cells", async (t) => {
  const e = await openEditor(
    t,
    () => make({ B8: "ROW(B2:C4)", F8: "COLUMN(B2:C4)", J8: "SUM(B8#)", K8: "SUM(F8#)" }),
    "axis-edits",
  );
  const legacy = { B8: 2, B9: undefined, F8: 2, G8: undefined, J8: "#REF!", K8: "#REF!" };
  await e.display(legacy);
  await e.edit("B10", "77");
  await e.edit("G8", "88");
  await e.edit("B8", "=ROW(B2:B4)");
  await e.edit("F8", "=COLUMN(B2:C2)");
  const blocked = { B8: "#SPILL!", B9: undefined, B10: 77, F8: "#SPILL!", G8: 88, J8: "#REF!", K8: "#REF!" };
  await e.display(blocked);
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /Sales!B8/);
  const bytes = await e.save();
  assert.match(e.prompts.shift(), /Sales!F8/);
  const { cells } = await inspect(bytes);
  for (const k of ["B8", "F8"]) {
    assert.equal(cells[k].v, undefined);
    assert.equal(cells[k].ref, k + ":" + k);
  }
  saved(cells, "B10", 77, false);
  saved(cells, "G8", 88, false);
  await e.open("blocked.xlsx", bytes);
  await e.tick();
  await e.display(blocked);
  await e.sel("B10");
  await press(e, "Delete");
  const rows = { ...blocked, B8: 2, B9: 3, B10: 4, J8: 9 };
  await e.display(rows);
  await press(e, "Control+z");
  await e.display(blocked);
  await press(e, "Control+y");
  await e.display(rows);
  await e.sel("G8");
  await press(e, "Delete");
  const both = { ...rows, F8: 2, G8: 3, K8: 5 };
  await e.cycle(both, (c) => {
    assert.equal(c.B8.ref, "B8:B10");
    assert.equal(c.F8.ref, "F8:G8");
    for (const [k, v] of Object.entries(both)) saved(c, k, v, !["B9", "B10", "G8"].includes(k));
  });
});
test("Reference axes / full axes check the destination before expanding, coordinates ignore source errors", async (t) => {
  const forms = {
    B6: "ROW(A:A)",
    C6: "COLUMN(1:1)",
    D6: "_xlfn.SINGLE(ROW(A:A))",
    E6: "_xlfn.SINGLE(COLUMN(1:1))",
    B8: "ROW(A:A)",
    C8: "COLUMN(1:1)",
    G8: "ROW(G8:G10)",
    H8: "COLUMN(H8:J8)",
    K8: "1/0",
    K9: "NA()",
    L8: "SUM(ROW(K8:K9))",
    L9: "SUM(COLUMN(K8:L9))",
    M8: 'SUM(ROW(INDIRECT("Missing!B2:C4")))',
    M9: "SUM(COLUMN(#REF!))",
  };
  const e = await openEditor(t, () => make(forms, { B8: "B8", C8: "C8", G8: "G10", H8: "J8" }), "axis-edges");
  const want = {
    B6: 1,
    C6: 1,
    D6: 1,
    E6: 1,
    B8: "#SPILL!",
    C8: "#SPILL!",
    G8: 8,
    G9: 9,
    G10: 10,
    H8: 8,
    I8: 9,
    J8: 10,
    K8: "#DIV/0!",
    K9: "#N/A",
    L8: 17,
    L9: 23,
    M8: "#REF!",
    M9: "#REF!",
  };
  await e.display(want);
  const bytes = await e.save();
  const warning = e.prompts.shift();
  assert.match(warning, /Sales!B8/);
  assert.match(warning, /Sales!C8/);
  const { cells } = await inspect(bytes);
  for (const k of ["B8", "C8"]) {
    assert.equal(cells[k].v, undefined);
    assert.equal(cells[k].ref, k + ":" + k);
  }
  for (const [k, v] of Object.entries(want)) if (v !== "#SPILL!") saved(cells, k, v, k in forms);
  await e.open("edges.xlsx", bytes);
  await e.tick();
  await e.display(want);
});
test("Reference axes / structured selectors distinguish vectors from current-row and intersection scalars", () => {
  for (const ref of [
    "Orders[Qty]",
    "Orders[[Qty]:[Fee]]",
    "Orders[[#Data],[Fee]]",
    "Orders[@[Qty]:[Rate]]",
    "Orders[#All]",
    "Orders['@Price]",
    "[Fee]",
    "Orders[[#Headers],[Qty]:[Rate]]",
  ]) {
    assert.equal(scalarArrayFormula("=SUM(" + ref + "*2)"), true, ref);
    assert.equal(scalarArrayFormula("=SUM(" + ref + ")"), false, ref);
  }
  for (const ref of [
    "Orders[@Qty]",
    "Orders[@[Unit price]]",
    "Orders[[#This Row],[Fee]]",
    "Orders[[#Totals],[Fee]]",
    "Orders[[#Headers],[Fee]]",
    "@Orders[Fee]",
    "[1]Sales!B5",
    '"Orders[Qty]"',
  ]) {
    assert.equal(scalarArrayFormula("=SUM(" + ref + "*2)"), false, ref);
  }
  assert.equal(scalarArrayFormula("=SUM(ROW(Prices))"), true);
  assert.equal(scalarArrayFormula("=SUM(COLUMN(Orders[Qty]))"), true);
  assert.equal(scalarArrayFormula("=SUM(ROW(Orders[@Qty]))"), false);
});
test("Reference axes / scoped ranges and scalar names use the binding on the formula sheet", async (t) => {
  const forms = {
    B8: "SUM(Prices*2)",
    C8: "SUM(GlobalRows*2)",
    D8: "SUM(Orders*2)",
    E8: "SUM(LET(Prices,10,Prices*2))",
    F8: "SUM(Prices)",
    G8: "SUM(ROW(GlobalRows))",
    H8: "SUM(COLUMN(GlobalRows))",
  };
  const fixture = async () => {
    const zip = await JSZip.loadAsync(await make(forms));
    const part = "xl/workbook.xml";
    const names =
      '<definedName name="Prices">Sales!$B$2</definedName><definedName name="Prices" localSheetId="0">Sales!$B$2:$C$4</definedName><definedName name="GlobalRows">Sales!$B$2:$C$4</definedName>';
    zip.file(
      part,
      (await zip.file(part).async("string")).replace("</definedNames>", names + "</definedNames>"),
    );
    let xml = await zip.file("xl/worksheets/sheet2.xml").async("string");
    xml = xml
      .replace(
        "</sheetData>",
        '<row r="8"><c r="B8"><f>SUM(Prices*2)</f></c><c r="C8"><f>SUM(GlobalRows*2)</f></c></row></sheetData>',
      )
      .replace('ref="B1:D4"', 'ref="B1:D8"');
    zip.file("xl/worksheets/sheet2.xml", xml);
    return zip.generateAsync({ type: "nodebuffer" });
  };
  const e = await openEditor(t, fixture, "named-coordinates");
  const expected = { B8: 132, C8: 132, D8: 1332, E8: 20, F8: 66, G8: 9, H8: 5 };
  await e.cycle(expected, async (cells, { xml, zip }) => {
    for (const [k, v] of Object.entries(expected)) {
      saved(cells, k, v);
      assert.equal(cells[k].ref, ["E8", "F8"].includes(k) ? null : k + ":" + k, k);
    }
    const other = await xml("worksheets/sheet2");
    for (const [k, v, ref] of [
      ["B8", "2", null],
      ["C8", "132", "C8:C8"],
    ]) {
      const cell = other.querySelector('c[r="' + k + '"]');
      assert.equal(cell.querySelector("v").textContent, v);
      assert.equal(cell.querySelector("f").getAttribute("ref"), ref);
    }
    await recalculate([{ zip, values: { C8: 132, G8: 9, H8: 5 } }]);
  });
});
