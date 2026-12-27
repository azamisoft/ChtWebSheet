import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, inspect, saved, press } from "./helpers/excel-editor.mjs";
import { verifyRecalculation } from "./helpers/excel-array-results.mjs";

const definitions = {
  FixedList: "Sales!$A$1:$A$3",
  InputCount: "Sales!$B$1",
  FirstItem: "Sales!$A$1",
  LiveList: "OFFSET(Sales!$A$1,0,0,Sales!$B$1,1)",
  TailList: "Sales!$A$1:INDEX(Sales!$A$1:$A$5,Sales!$B$1)",
  TextList: 'INDIRECT("Sales!A1:A"&Sales!$B$1)',
  OrderQty: "Orders[Qty]",
  EchoList: "_xlfn.ANCHORARRAY(Sales!$A$13)",
  IndirectList: "OFFSET(FirstItem,0,0,InputCount,1)",
  AliasList: "LiveList",
  RangeName: "(Sales!$A$1:$A$3)",
};
const names = [
  "FixedList",
  "LiveList",
  "TailList",
  "TextList",
  "OrderQty",
  "EchoList",
  "IndirectList",
  "AliasList",
  "RangeName",
];
const axis = [..."DEFGHIJKL"];
const cases = {
  names,
  inline: names.map((k) => definitions[k]),
  bytext: names.map((k) => 'INDIRECT("' + k + '")'),
};
const rows = (x) => [
  x,
  null,
  null,
  null,
  null,
  null,
  "SUM(" + x + ")",
  "ROWS(" + x + ")",
  "COLUMNS(" + x + ")",
  "ISREF(" + x + ")",
  "INDEX(" + x + ",2)",
  "SUM(OFFSET(" + x + ",0,0))",
  "COUNTIF(" + x + ',">1")',
  "SUM(_xlfn.ANCHORARRAY(ZZZ1))",
  "SUM(ZZZ1:ZZZ5)",
];
async function make(list, setup = () => {}, extra = "") {
  const book = new Excel.Workbook(),
    s = book.addWorksheet("Sales");
  for (let r = 1; r <= 5; r++) s.getCell("A" + r).value = r;
  s.getCell("B1").value = 3;
  s.getCell("A13").value = { formula: "_xlfn.SEQUENCE(B1)" };
  const b = book.addWorksheet("Input Data");
  b.addTable({ name: "Orders", ref: "A1", columns: [{ name: "Qty" }], rows: [[10], [20], [30]] });
  list.forEach((x, i) =>
    rows(x).forEach((f, j) => {
      if (f) s.getCell(axis[i] + (j + 1)).value = { formula: f.replaceAll("ZZZ", axis[i]) };
    }),
  );
  setup(s, b);
  const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const xml = await zip.file("xl/workbook.xml").async("string");
  const entries = Object.entries(definitions)
    .map(([n, v]) => '<definedName name="' + n + '">' + v.replaceAll("&", "&amp;") + "</definedName>")
    .join("");
  zip.file(
    "xl/workbook.xml",
    xml.replace("<calcPr", "<definedNames>" + entries + extra + "</definedNames><calcPr"),
  );
  return zip.generateAsync({ type: "nodebuffer" });
}

async function verifyNames(xml) {
  const root = await xml("workbook");
  const entries = [...root.querySelectorAll("definedName")].map((el) => [
    el.getAttribute("name"),
    el.textContent,
  ]);
  assert.equal(entries.length, Object.keys(definitions).length);
  assert.deepEqual(Object.fromEntries(entries), definitions);
}

function expected(n, second) {
  const want = {},
    refs = {};
  const source = [1, second, 3, 4, 5];
  for (const col of axis) {
    const data =
      col === "H"
        ? [10, 20, 30]
        : col === "I"
          ? Array.from({ length: n }, (_, i) => i + 1)
          : source.slice(0, col === "D" || col === "L" ? 3 : n);
    const sum = data.reduce((a, b) => a + b, 0);
    refs[col + 1] = col + "1:" + col + data.length;
    data.forEach((v, i) => (want[col + (i + 1)] = v));
    [sum, data.length, 1, true, data[1] ?? "#REF!", sum, data.filter((v) => v > 1).length, sum, sum].forEach(
      (v, i) => (want[col + (7 + i)] = v),
    );
  }
  return { want, refs };
}
for (const [key, list] of Object.entries(cases)) {
  test("Computed ranges / " + key + " / resize, edit, persist and reopen", async (t) => {
    const e = await openEditor(t, () => make(list), "computed-" + key);
    for (const [a, v, n, second] of [
      [null, null, 3, 2],
      ["B1", 1, 1, 2],
      ["B1", 5, 5, 2],
      ["A2", 22, 5, 22],
      ["B1", 3, 3, 22],
    ]) {
      if (a) await e.edit(a, String(v));
      const { want, refs } = expected(n, second);
      await e.cycle(want, async (cells, { xml }) => {
        await verifyNames(xml);
        for (const [i, col] of axis.entries()) {
          assert.equal(cells[col + 1].ref, refs[col + 1], col);
          rows(list[i]).forEach((f, j) => {
            const address = col + (j + 1);
            if (!(address in want))
              return assert.equal(cells[address]?.v, undefined, address + " stale follower");
            saved(cells, address, want[address], !!f);
            if (f) assert.equal(cells[address].f, f.replaceAll("ZZZ", col), address);
          });
        }
      });
    }
  });
}
test("INDIRECT / two dynamic name selectors, stale edge removal and error recovery", async (t) => {
  const formula = "SUM(INDIRECT(B2))+SUM(INDIRECT(B3))";
  const e = await openEditor(
    t,
    () =>
      make(["INDIRECT(B2)", "INDIRECT(B3)"], (s) => {
        s.getCell("B2").value = "LiveList";
        s.getCell("B3").value = "TailList";
        s.getCell("G1").value = { formula };
      }),
    "computed-selectors",
  );
  const ref = "#REF!";
  for (const [a, v, l, n, r, m, total] of [
    [null, null, 6, 3, 6, 3, 12],
    ["B2", "OrderQty", 60, 3, 6, 3, 66],
    ["B1", 4, 60, 3, 10, 4, 70],
    ["A3", 20, 60, 3, 27, 4, 87],
    ["B2", "TextList", 27, 4, 27, 4, 54],
    ["B3", "EchoList", 27, 4, 10, 4, 37],
    ["B1", 2, 3, 2, 3, 2, 6],
    ["B2", "NoSuch", ref, ref, 3, 2, ref],
    ["B2", "SUM(A1:A3)", ref, ref, 3, 2, ref],
    ["B2", "AliasList", 3, 2, 3, 2, 6],
    ["B1", 3, 23, 3, 6, 3, 29],
  ]) {
    if (a) await e.edit(a, String(v));
    const want = { D7: l, D8: n, D14: l, E7: r, E8: m, E14: r, G1: total };
    await e.cycle(want, async (cells, { xml }) => {
      await verifyNames(xml);
      for (const [key, value] of Object.entries(want)) saved(cells, key, value);
      assert.equal(cells.G1.f, formula);
    });
  }
});
test("Computed names / blocked spill cancel, save, reopen, release and undo", async (t) => {
  const e = await openEditor(
    t,
    () => make(["LiveList"], (s) => (s.getCell("D3").value = 77)),
    "computed-blocked",
  );
  const blocked = { D1: "#SPILL!", D3: 77, D7: 6, D14: "#REF!" };
  await e.display(blocked);
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  assert.match(e.prompts.shift(), /Sales!D1/);
  const bytes = await e.save();
  assert.match(e.prompts.shift(), /Sales!D1/);
  const { cells } = await inspect(bytes);
  assert.equal(cells.D1.f, "LiveList");
  assert.equal(cells.D1.v, undefined);
  assert.equal(cells.D2?.v, undefined);
  saved(cells, "D3", 77, false);
  await e.open("reopen-blocked.xlsx", bytes);
  await e.tick();
  await e.display(blocked);
  await e.sel("D3");
  await press(e, "Delete");
  const want = { D1: 1, D2: 2, D3: 3, D7: 6, D14: 6 };
  await e.display(want);
  await press(e, "Control+z");
  await e.display(blocked);
  await press(e, "Control+y");
  await e.cycle(want, async (cells) => assert.equal(cells.D1.ref, "D1:D3"));
});
test("Computed names / independent recalculation with caches removed", async (t) => {
  const forms = {
    D1: "SUM(FixedList)",
    E1: "SUM(LiveList)",
    F1: "SUM(TailList)",
    G1: "SUM(IndirectList)",
    H1: "SUM(OrderQty)",
    I1: "SUM(AliasList)",
    J1: "ROWS(LiveList)",
    K1: "SUM(RangeName)",
    L1: "SUM(TextList)",
  };
  const e = await openEditor(
    t,
    () =>
      make([], (s) => {
        s.getCell("A13").value = null;
        for (const [a, formula] of Object.entries(forms)) s.getCell(a).value = { formula };
      }),
    "computed-recalculate",
  );
  await e.display({ E1: 6, F1: 6, G1: 6, H1: 60, I1: 6, J1: 3, K1: 6, L1: 6 });
  await e.edit("B1", "5");
  const want = { D1: 6, E1: 15, F1: 15, G1: 15, H1: 60, I1: 15, J1: 5, K1: 6, L1: 15 };
  await e.cycle(want, async (cells, data) => {
    for (const [a, v] of Object.entries(want)) saved(cells, a, v);
    await verifyRecalculation(data, { forms, want });
  });
});

test("Computed names / sheet scope, OFFSET prefix, LET shadowing and scalar controls", async (t) => {
  const extra = [
    '<definedName name="ScopeList" localSheetId="0">OFFSET(Sales!$A$1,0,0,Sales!$B$1,1)</definedName>',
    '<definedName name="ScopeList" localSheetId="1">OFFSET(\'Input Data\'!$A$2,0,0,Sales!$B$1,1)</definedName>',
    '<definedName name="OffsetRange">LiveList</definedName>',
    '<definedName name="OffsetTotal">SUM(LiveList)</definedName>',
    '<definedName name="TextTotal">SUM(INDIRECT("LiveList"))</definedName>',
    '<definedName name="Rate">0.12</definedName>',
    '<definedName name="MyList">MyAlias</definedName>',
    '<definedName name="MyAlias">MyList</definedName>',
  ].join("");
  const forms = {
    D1: "SUM(ScopeList)",
    D2: 'SUM(INDIRECT("ScopeList"))',
    E1: "SUM('Input Data'!ScopeList)",
    E2: "SUM(INDIRECT(\"'Input Data'!ScopeList\"))",
    F1: "FirstItem",
    F2: "SUM(_xlfn.ANCHORARRAY(F1))",
    F3: "_xlfn.LET(LiveList,11,LiveList+1)",
    F4: '"LiveList"',
    G1: "SUM(OffsetRange)",
    G2: 'SUM(INDIRECT("OffsetRange"))',
    G3: "_xlfn.LET(OffsetRange,SUM(OffsetRange),OffsetRange+1)",
    G4: "OffsetTotal",
    G5: "Rate",
    G6: 'SUM(INDIRECT("OffsetTotal"))',
    G7: "IFERROR(SUM(MyList),0)",
    H1: "LiveList*2",
    I1: "TextTotal",
    I2: 'SUM(INDIRECT("TextTotal"))',
    I3: "ISREF(TextTotal)",
  };
  const e = await openEditor(
    t,
    () =>
      make(
        [],
        (s) => {
          for (const [a, formula] of Object.entries(forms)) s.getCell(a).value = { formula };
        },
        extra,
      ),
    "computed-scope",
  );
  for (const sum of [6, 3]) {
    if (sum === 3) await e.edit("B1", "2");
    const want = {
      D1: sum,
      D2: sum,
      E1: sum * 10,
      E2: sum * 10,
      F1: 1,
      F2: "#REF!",
      F3: 12,
      F4: "LiveList",
      G1: sum,
      G2: sum,
      G3: sum + 1,
      G4: sum,
      G5: 0.12,
      G6: "#REF!",
      G7: 0,
      H1: 2,
      H2: 4,
      I1: sum,
      I2: "#REF!",
      I3: false,
      ...(sum === 6 ? { H3: 6 } : {}),
    };
    await e.cycle(want, async (cells, { xml }) => {
      for (const [a, v] of Object.entries(want)) saved(cells, a, v, a in forms);
      if (sum === 3) assert.equal(cells.H3?.v, undefined);
      assert.equal(cells.F1.ref, null);
      assert.equal(cells.G4.ref, null);
      const local = [...(await xml("workbook")).querySelectorAll('definedName[name="ScopeList"]')];
      assert.deepEqual(local.map((el) => el.getAttribute("localSheetId")).sort(), ["0", "1"]);
    });
  }
});

test("Computed names / arithmetic preserves single-element ranges on either side", async (t) => {
  const expressions = [
    "LiveList*2",
    "2*LiveList",
    "TextList*2",
    "2*TextList",
    "2*TailList",
    "2*INDIRECT(B2)",
  ];
  const e = await openEditor(
    t,
    () =>
      make([], (s) => {
        s.getCell("B2").value = "LiveList";
        expressions.forEach((formula, i) => {
          const c = axis[i];
          s.getCell(c + 1).value = { formula };
          s.getCell(c + 7).value = { formula: "SUM(_xlfn.ANCHORARRAY(" + c + "1))" };
        });
        s.getCell("K1").value = { formula: "SUM(LiveList)*2" };
        s.getCell("K7").value = { formula: "SUM(_xlfn.ANCHORARRAY(K1))" };
      }),
    "computed-operator",
  );
  for (const n of [3, 1, 5]) {
    if (n !== 3) await e.edit("B1", String(n));
    const sum = n * (n + 1);
    const want = { K1: sum, K7: "#REF!" };
    expressions.forEach((_, i) => {
      for (let r = 1; r <= n; r++) want[axis[i] + r] = 2 * r;
      want[axis[i] + 7] = sum;
    });
    await e.cycle(want, async (cells) => {
      expressions.forEach((f, i) => {
        const c = axis[i];
        assert.equal(cells[c + 1].f, f);
        assert.equal(cells[c + 1].ref, c + "1:" + c + n);
        for (let r = 1; r <= n; r++) saved(cells, c + r, 2 * r, r === 1);
        for (let r = n + 1; r <= 5; r++) assert.equal(cells[c + r]?.v, undefined);
        saved(cells, c + 7, sum);
      });
      assert.equal(cells.K1.ref, null);
      saved(cells, "K7", "#REF!");
    });
  }
});
