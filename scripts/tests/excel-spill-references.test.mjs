import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import { doc, openEditor, saved, press } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import { expandReferences, exportSpillReferences } from "../../src/modules/formula/excel-references.js";

const ref = "#REF!", na = "#N/A", bad = "#VALUE!";
const cols = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
const sequence = "=SEQUENCE(A1,A2,10,10)";
const vertical = "=SEQUENCE(A1,1,10,10)";

function setFormulas(sheet, formulas) {
  for (const [k, formula] of Object.entries(formulas)) sheet.getCell(k).value = { formula };
}

// Calc cannot evaluate ANCHORARRAY. Use independently specified extents on
// a separate copy. Remove both formula caches and formula-less array followers.
async function control(zip, areas, values) {
  for (const part of zip.file(/^xl\/worksheets\/sheet\d+\.xml$/)) {
    const xml = doc(await part.async("text"));
    const cells = new Map([...xml.querySelectorAll("sheetData c")].map(c => [c.getAttribute("r"), c]));
    for (const f of xml.querySelectorAll('f[t="array"]')) {
      const [, left, top, right, bottom] = /^([A-Z])(\d+):([A-Z])(\d+)$/.exec(f.getAttribute("ref"));
      for (let i = +top; i <= +bottom; i++) for (let j = cols.indexOf(left); j <= cols.indexOf(right); j++)
        cells.get(cols[j] + i)?.querySelector("v")?.remove();
    }
    for (const f of xml.querySelectorAll("f")) {
      f.textContent = f.textContent.replace(/_xlfn\.ANCHORARRAY\(([^)]+)\)/g,
        (text, at) => areas[at.replaceAll("$", "")] || text);
    }
    zip.file(part.name, xml.documentElement.outerHTML);
  }
  return { zip, values };
}

function verifyFormulas(cells, formulas, want) {
  for (const [k, f] of Object.entries(formulas)) {
    saved(cells, k, want[k]);
    const normalize = text => text.replace(/_xlfn\.(?:_xlws\.)?/g, "")
      .replace(/ANCHORARRAY\(([^)]+)\)/g, "$1#");
    assert.equal(normalize(cells[k].f), normalize(f), k);
    assert.doesNotMatch(cells[k].f, /CWS(?:SPILL|RANGE|OFFSET|INDEX)\(/);
    if (f.includes("#") && !f.includes('"') || f.includes("ANCHORARRAY"))
      assert.match(cells[k].f, /_xlfn\.ANCHORARRAY\(/);
  }
}

function fixture() {
  const book = new Excel.Workbook();
  for (const name of ["Sales", "Q 1"]) {
    const sheet = book.addWorksheet(name);
    const data = {
      A1: 3, A2: 2, A3: 2, A4: 1, A5: 2, A6: 3, A7: 4, A8: 5,
      B3: 7, C3: 8, D3: 9, D4: 11, D5: 13, D6: 15, D7: 17, D8: 19,
      A10: 2, A11: 3, A12: 4, A13: 5, A14: 6,
    };
    for (const [k, v] of Object.entries(data)) sheet.getCell(k).value = v;
    setFormulas(sheet, {
      B4: name === "Sales" ? sequence.slice(1) : "SEQUENCE(A1,A2,100,100)",
      B10: "SEQUENCE(A1,1,1,1)", C10: vertical.slice(1),
    });
  }
  return book;
}

async function checkRanges(t, name, list, states) {
  const book = fixture();
  const keys = list.map((_, i) => cols[4 + Math.floor(i / 14)] + (i % 14 + 1));
  const keyed = values => Object.fromEntries(keys.map((k, i) => [k, values[i]]));
  const formulas = keyed(list);
  setFormulas(book.worksheets[0], formulas);
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), name);
  const checks = [];
  for (const { edits, height, width, expected, omit } of states) {
    assert.equal(expected.length, keys.length);
    for (const edit of edits) await e.edit(...edit);
    const want = keyed(expected);
    const areas = {
      B4: "B4:" + cols[width] + (height + 3), B10: "B10:B" + (height + 9),
      C10: "C10:C" + (height + 9), "'Q 1'!B4": "'Q 1'!B4:C6",
    };
    await e.cycle(want, async (cells, { zip }) => {
      verifyFormulas(cells, formulas, want);
      for (const k of ["B4", "B10", "C10"]) assert.equal(cells[k].ref, areas[k], k);
      const values = Object.fromEntries(Object.entries(want).filter(([k]) => !omit(k)));
      checks.push(await control(zip, areas, values));
    });
  }
  await recalculate(checks);
}

test("Spill references / sheet identity, metadata, growth, shrink and re-expansion", async t => {
  const list = ["B4#", "INDEX(B4#,A3,1)", "XLOOKUP(A3,B10#,C10#)", "'Q 1'!B4#",
    "INDEX(B4#,0,2)", "_xlfn.ANCHORARRAY($B$4)"].flatMap(a => [
    "SUM(" + a + ")", "ROWS(" + a + ")", "COLUMNS(" + a + ")", "ISREF(" + a + ")",
    'CELL("address",' + a + ")", "SHEET(" + a + ")", "ISFORMULA(" + a + ")", "FORMULATEXT(" + a + ")",
    "SUM(OFFSET(" + a + ",0,1))", "SUM(OFFSET(" + a + ",1,0,1,1))", 'SUMIF(A4:A6,">0",' + a + ")",
    "SUM(B3:" + a + ")", "SUM(" + a + ":D6)", "ISREF(OFFSET(" + a + ",1,0))",
  ]);
  const remote = [2100, 3, 2, true, "$B$4", 2, true, "=SEQUENCE(A1,A2,100,100)", 1239, 300, 900, ref, ref, true];
  const missing = [ref, ref, ref, false, ref, ref, false, ref, ref, ref, ref, ref, ref, false];
  function state(edits, height, width, total, move, index, lookup, second) {
    const first = [total, height, width, true, "$B$4", 1, true, sequence, ...move, true];
    return {
      edits, height, width, expected: [...first, ...index, ...lookup, ...remote, ...second, ...first],
      // Calc's legacy array formula metadata, cross-sheet CELL qualifiers
      // and cross-sheet endpoint handling differ from the CWS assertions.
      omit: k => /^[E-J][78]$/.test(k) || ["H5", "H12", "H13"].includes(k),
    };
  }
  await checkRanges(t, "spill-references", list, [
    state([], 3, 2, 210, [159, 30, 90, 225, 249],
      [30, 1, 1, true, "$B$5", 1, false, na, 40, 50, 80, 47, 208, true],
      [20, 1, 1, true, "$C$11", 1, false, na, 0, 30, 50, 258, 141, true],
      [120, 3, 1, true, "$C$4", 1, false, na, 39, 40, 120, 225, 159, true]),
    state([["A1", "2"]], 2, 2, 100, [84, 30, 40, 115, 139],
      [30, 1, 1, true, "$B$5", 1, false, na, 40, 0, 30, 47, 98, true],
      [20, 1, 1, true, "$C$11", 1, false, na, 0, 0, 20, 148, 81, true],
      [60, 2, 1, true, "$C$4", 1, false, na, 24, 40, 60, 115, 99, true]),
    state([["A2", "1"]], 2, 1, 30, [0, 20, 30, 37, 69],
      [20, 1, 1, true, "$B$5", 1, false, na, 0, 0, 20, 37, 48, true],
      [20, 1, 1, true, "$C$11", 1, false, na, 0, 0, 20, 78, 81, true], missing),
    state([["A1", "1"], ["A3", "1"]], 1, 1, 10, [0, 0, 10, 17, 49],
      [10, 1, 1, true, "$B$4", 1, true, sequence, 0, 0, 10, 17, 49, true],
      [10, 1, 1, true, "$C$10", 1, true, vertical, 0, 0, 10, 36, 61, true], missing),
    state([["A2", "2"], ["A1", "4"]], 4, 2, 360, [256, 30, 90, 375, 416],
      [10, 1, 1, true, "$B$4", 1, true, sequence, 20, 30, 90, 17, 249, true],
      [10, 1, 1, true, "$C$10", 1, true, vertical, 0, 20, 60, 386, 201, true],
      [200, 4, 1, true, "$C$4", 1, false, na, 56, 40, 120, 375, 256, true]),
  ]);
});

test("Spill references / reversed endpoints, conditional sums, INDIRECT and invalid anchors", async t => {
  const list = [
    "SUM(B4#:D6)", "SUM(B3:B4#)", "SUM(B4#:B10#)", "SUM(B10#:B4#)", "SUM(B4#:C10#)",
    "SUM(B4#:OFFSET(B4#,0,1))", "SUM((B4#):(D6))", "SUM(OFFSET(B3,1,0):B4#)",
    "SUM(B3:INDEX(B4#,A1,A2))", "SUM(INDEX(B4#,2,2):B10#)", "SUM(XLOOKUP(A3,B10#,C10#):C12)",
    "SUM(B4#:B4#)", 'SUMIF(B10#,">0",B4#)', 'AVERAGEIF(B10#,">0",B4#)',
    'SUMIF(B10#,">0",C10#)', 'SUMIF(B10#,">0",INDEX(B4#,1,1))', 'SUMIFS(C10#,B10#,">0")',
    "SUMPRODUCT(B10#,C10#)", 'COUNTIF(B4#,">20")', "ROWS(OFFSET(B4#,1,0))", "COLUMNS(OFFSET(B4#,1,0))",
    "ISREF(B10#)", "ISREF(A3#)", "SUM(A3#)", "SUM(B5#)", 'SUM("B4#")',
    "SUM(_xlfn.ANCHORARRAY(B4))", "SUM(OFFSET(B4#,0,1,2,2))",
    'SUM(INDIRECT("B4#"))', 'SUM(INDIRECT("B"&A7&"#"))', 'SUM(INDIRECT("R4C2#",FALSE))',
    'ISREF(INDIRECT("B4#"))', 'SUM(OFFSET(INDIRECT("B4#"),0,1))',
    "SUM(INDEX(B4#,A3))", "SUM(INDEX(B4#,0,A3))", "SUM(INDEX((B4#,C10#),1,1,A3))",
    "SUM(INDEX((B4#,C10#),1,1,1))", "SUM(INDEX((B4#,C10#),1,1,2))",
    "ROW(INDEX(B4#,2,1))", "COLUMN(INDEX(B4#,2,2))", "SUM(OFFSET(INDEX(B4#,2,1),0,1))",
    "SUM(OFFSET(XLOOKUP(2,B10#,C10#),0,-1))",
  ];
  await checkRanges(t, "spill-endpoints", list, [{
    edits: [], height: 3, width: 2,
    expected: [
      249, 225, 276, 276, 276, 249, 249, 210, 225, 246, 50, 210, 90, 30,
      60, 90, 60, 140, 4, 3, 2, true, false, ref, ref, bad, 210, 84,
      210, 210, 210, true, 159, 70, 120, 10, 10, 10, 5, 3, 40, 2,
    ],
    // Invalid anchors and text references do not have a fixed-range equivalent.
    omit: k => ["F9", "F10", "F11", "G1", "G2", "G3", "G4", "G5"].includes(k),
  }]);
});

test("Spill references / arithmetic cannot mutate shared source or sibling results", async t => {
  const book = new Excel.Workbook(), sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = 3;
  const formulas = {
    B4: "SEQUENCE(A1,2,10,10)", D1: "B4#+1", G1: "1+B4#", J1: "ROW(B4#)", K1: "COLUMN(B4#)",
    D6: "2*_xlfn.ANCHORARRAY(B4)", G6: "B4#*2", J6: "SUM(ROW(B4#))", J7: "SUM(COLUMN(B4#))",
    J8: "SUM(B4#*2)", J9: "SUM(2*B4#)", D11: "B4#", G11: "OFFSET(B4#,0,0)", J11: "INDEX(B4#,0,2)",
    K11: "SUM(G11#)", K12: "SUM(D11#)", K13: "SUM(J11#)",
  };
  setFormulas(sheet, formulas);
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "spill-arithmetic");
  const checks = [];
  for (const [height, total, second, rows] of [[3, 210, 120, 15], [1, 30, 20, 4], [4, 360, 200, 22]]) {
    if (height !== 3) await e.edit("A1", String(height));
    const want = { K1: 2, L1: 3, J6: rows, J7: 5, J8: 2 * total, J9: 2 * total,
      K11: total, K12: total, K13: second };
    const refs = { K1: "K1:L1" };
    // Include the old footprint, to catch stale values after shrink.
    for (let i = 0; i < 4; i++) {
      const item = v => i < height ? v : undefined;
      want["J" + (i + 1)] = item(4 + i);
      want["J" + (i + 11)] = item(20 * (i + 1));
      for (let j = 0; j < 2; j++) {
        const v = 10 * (1 + i * 2 + j);
        want[cols[1 + j] + (i + 4)] = item(v);
        for (const x of [3, 6]) {
          want[cols[x + j] + (i + 1)] = item(v + 1);
          want[cols[x + j] + (i + 6)] = item(2 * v);
          want[cols[x + j] + (i + 11)] = item(v);
        }
      }
    }
    for (const [a, last] of Object.entries({ B4: "C", D1: "E", G1: "H", J1: "J", D6: "E", G6: "H",
      D11: "E", G11: "H", J11: "J" })) refs[a] = a + ":" + last + (Number(a.slice(1)) + height - 1);
    await e.cycle(want, async (cells, { zip }) => {
      verifyFormulas(cells, formulas, want);
      for (const [k, range] of Object.entries(refs)) assert.equal(cells[k].ref, range, k);
      for (const [k, v] of Object.entries(want)) {
        if (v === undefined) assert.equal(cells[k]?.v, undefined, k);
        else if (!formulas[k]) saved(cells, k, v, false);
      }
      // Both products must still be reduced over the entire input after
      // an independent engine discards all cached results.
      for (const k of ["J8", "J9"]) assert.equal(cells[k].ref, k + ":" + k);
      const values = Object.fromEntries(Object.keys(formulas).map(k => [k, want[k]]));
      checks.push(await control(zip, refs, values));
    });
  }
  await recalculate(checks);
});

test("Spill references / stable anchor, scalar replacement, repeated reopen and recovery", async t => {
  const book = new Excel.Workbook(), sheet = book.addWorksheet("Sales");
  sheet.getCell("A1").value = 3;
  const formulas = {
    D1: "B4#+1", E1: "1+B4#", F1: "ROW(B4#)", G1: "B4#", H1: 'INDIRECT("B4#")',
    I1: "OFFSET(B4#,0,0)", J1: "INDEX(B4#,0)", K1: "-B4#", L1: "B4#*2",
    D7: "SUM(B4#)", D8: 'SUM(INDIRECT("B4#"))', D9: 'ISREF(INDIRECT("B4#"))',
    D10: "ISREF(B4#)", D11: "ROWS(B4#)", D12: "SUM(B4#:C5)",
    D13: "SUM(OFFSET(B4#,1,0))", D14: 'SUM(OFFSET(INDIRECT("B4#"),1,0))',
  };
  const axis = [..."DEFGHIJKL"];
  for (const c of axis) formulas[c + 6] = "SUM(" + c + "1#)";
  setFormulas(sheet, { ...formulas, B4: vertical.slice(1) });
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "spill-lifecycle");
  const checks = [];
  for (const [h, edit] of [[3], [1, ["A1", "1"]], [1], [4, ["A1", "4"]], [0, ["B4", "10"]], [0], [4, ["B4", vertical]]]) {
    if (edit) await e.edit(...edit);
    const sum = h ? 5 * h * (h + 1) : ref;
    const want = { D7: sum, D8: sum, D9: !!h, D10: !!h, D11: h || ref, D12: sum,
      D13: h ? sum - 10 : ref, D14: h ? sum - 10 : ref };
    const areas = {};
    if (h) areas.B4 = "B4:B" + (h + 3);
    for (let i = 0; i < 4; i++) {
      const v = 10 * (i + 1);
      want["B" + (4 + i)] = !i || i < h ? v : undefined;
      const row = [v + 1, v + 1, i + 4, v, v, v, v, -v, 2 * v];
      for (const [j, c] of axis.entries()) want[c + (1 + i)] = i < h ? row[j] : i ? undefined : ref;
    }
    for (const c of axis) {
      areas[c + 1] = c + "1:" + c + (h || 1);
      want[c + 6] = h ? Array.from({ length: h }, (_, i) => want[c + (i + 1)]).reduce((a,b) => a+b) : ref;
    }
    await e.cycle(want, async (cells, { zip }) => {
      verifyFormulas(cells, formulas, want);
      for (const [k, extent] of Object.entries(areas)) assert.equal(cells[k].ref, extent, k);
      for (const [k, v] of Object.entries(want)) {
        if (v === undefined) assert.equal(cells[k]?.v, undefined, k);
        else if (!formulas[k]) saved(cells, k, v, !!h && k === "B4");
      }
      // No true range exists while the master is a scalar. The indirect
      // references contain literal # strings, which must never be rewritten.
      if (h) {
        const indirect = new Set(["H1", "H6", "D8", "D9", "D14"]);
        const values = Object.fromEntries(Object.keys(formulas).filter(k => !indirect.has(k)).map(k => [k, want[k]]));
        checks.push(await control(zip, areas, values));
      }
    });
  }
  await recalculate(checks);
});

test("Spill references / blocked save, cancel, undo and release", async t => {
  const book = new Excel.Workbook(), sheet = book.addWorksheet("Sales");
  const formulas = {
    B4: "SEQUENCE(3,1,10,10)", C1: "SUM(B4#)", C2: "ISREF(B4#)", C3: 'SUM(INDIRECT("B4#"))',
    C4: "SUM(OFFSET(B4#,0,0))", C5: "SUM(B4#:B7)", G1: "B4#+10",
  };
  setFormulas(sheet, formulas);
  sheet.getCell("B5").value = 99;
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "blocked-anchor");
  const blocked = { B4: "#SPILL!", B5: 99, C1: ref, C2: false, C3: ref, C4: ref, C5: ref, G1: ref };
  const released = { B4: 10, B5: 20, B6: 30, C1: 60, C2: true, C3: 60, C4: 60, C5: 60, G1: 20, G2: 30, G3: 40 };
  await e.display(blocked);
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /Sales!B4/);
  await e.display(blocked);
  await e.sel("B5");
  await press(e, "Delete");
  await e.display(released);
  await press(e, "Control+z");
  await e.display(blocked);
  await press(e, "Control+y");
  await e.cycle(released, async (cells, { zip }) => {
    verifyFormulas(cells, formulas, released);
    for (const k of ["B5","B6","G2","G3"]) saved(cells, k, released[k], false);
    assert.equal(cells.B4.ref, "B4:B6");
    assert.equal(cells.G1.ref, "G1:G3");
    await recalculate([await control(zip, {B4: "B4:B6"}, {B4: 10, C1: 60, C4: 60, C5: 60, G1: 20})]);
  });
});

test("Spill references / quoting, external workbooks and native syntax", () => {
  const input = 'SUM(B3:\'Q 1\'!$B$4#)&"B4#"';
  assert.equal(exportSpillReferences(input), 'SUM(B3:_xlfn.ANCHORARRAY(\'Q 1\'!$B$4))&"B4#"');
  assert.equal(expandReferences(input, {}), 'SUM(B3:CWSSPILL(\'Q 1\'!$B$4))&"B4#"');
  assert.equal(exportSpillReferences("SUM('[1]Q 1'!B4#)"), "SUM(_xlfn.ANCHORARRAY('[1]Q 1'!B4))");
  assert.equal(expandReferences("SUM('[1]Q 1'!B4#)", {}), "SUM(#REF!)");
});
