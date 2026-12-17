import { session } from "./helpers/excel-session.mjs";
import test from "node:test";
import { writeFile } from "node:fs/promises";
import { join } from "node:path";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { dataExpression } from "../../src/modules/data/query-expressions.js";
import { planQueryOutput, queryOutputRange } from "../../src/modules/data/query-output.js";
import { roundDisplayed } from "../../src/modules/formula/display-precision.js";

const sheet = "xl/worksheets/sheet1.xml",
  book = "xl/workbook.xml",
  read = (z, name) => z.file(name).async("string");
const saveModel = async (save) =>
  JSON.parse(
    (await save("html"))
      .toString()
      .match(/<script id="websheet-model"[^>]*data-cws-model[^>]*>([\s\S]*?)<\/script>/)[1],
  );
const change = async (z, f, a, b) => {
  const s = await read(z, f);
  if (!s.includes(a)) throw Error("missing " + a);
  z.file(f, s.replace(a, b));
};
const cell = (x, k) => x.match(new RegExp('<c r="' + k + '"[^>]*>.*?</c>'))?.[0];
const make = () => {
  const b = new ExcelJS.Workbook(),
    s = b.addWorksheet("Sales");
  s.addRows([
    ["Key", "Qty"],
    ["A", 2],
    ["B", 3],
    ["C", 4],
  ]);
  s.getCell("H9").value = "end";
  s.views = [{ state: "frozen", xSplit: 7 }];
  return [b, s];
};
async function refresh(p) {
  await p.click('[data-ribbon-tab="data"]');
  await p.click('[data-ribbon-command="data-refresh-menu"]');
  await p.click('[data-data-menu-action="refresh-all"]');
  await p.waitForFunction(
    () =>
      document.querySelector("#statusText")?.textContent.includes("件の接続を更新しました") ||
      document.querySelector("[data-message-box-result]"),
  );
  if (await p.locator("[data-message-box-result]").count())
    await p.locator("[data-message-box-result]").first().click();
}
const go = async (p, k) => {
  const b = p.locator("#selectedCellLabel");
  await b.click();
  await b.fill(k);
  await b.press("Enter");
  await p.waitForFunction((k) => document.querySelector("#selectedCellLabel")?.textContent === k, k);
};
const loadM = async (p, expr, lang = "M") => {
  for (const sel of [
    '[data-ribbon-tab="data"]',
    '[data-ribbon-command="data-get-menu"]',
    '[data-data-menu-action="other-data-sources"]',
    '[data-data-menu-action="get-blank-query"]',
  ])
    await p.click(sel);
  await p.selectOption("[data-expression-language]", lang);
  await p.fill("[data-query-expression]", expr);
  await p.click('[data-data-dialog-action="query-transform-expression"]');
  await p.waitForSelector("[data-query-expression]:placeholder-shown");
  await p.click('[data-data-dialog-action="query-transform-load"]:visible');
};

const asDoc = async (fn, m, name) =>
  fn(
    name + ".html",
    Buffer.from(
      '<script id="websheet-model" type="application/json">' +
        JSON.stringify(m).replace(/</g, "\\u003c") +
        "</script>",
    ),
  );
// Real UI -> XLSX -> fresh open. The cell text and underlying types must both survive.
const expected = {
  mtypes: ["00123", "=1+2", "00000000800012345678", "1E5"],
  typedText: ["00123", "=1+2"],
  mnull: ["3", "", "", "ok"],
  dax: ["1", "2", "9", "1"],
  csvText: ["=1+2", "000123"],
  csvBlank: ["", "C"],
  space: ["A", "   "],
  hidden: ["A", ""],
  missingOwner: ["Manual after unlink", ""],
  "shift-insert": ["USER-ENTRY", "", "", "", "Result", "A", "B"],
  "shift-insertRow": ["USER-ENTRY", "Result", "A", "B", "", "", ""],
  "shift-delete": ["USER-ENTRY", "", "", "", "", "", ""],
  precision: ["0.33", "0.33", "0.66", "66"],
  metadata: ["2"],
  crossSpill: ["1", "2", "", "3"],
  chain: ["2", "3", "6"],
  literal: ["=1+2", "000123", "001234567890123456789", "-1", " +1 "],
  caseCheck: ["11", "-3", "42", "2", "3", "45", "5"],
  format: ["13", "12.6", "12.57", "1257%", "", "13", "00013"],
  percent: Array(2).fill(["12.5%", "12.57", "", "$1,234.00", "00042"]).flat(),
};
const run = (name, f) =>
  test("Excel integrity / " + name, async (t) => {
    const ctx = await session(t),
      [b, s] = make(),
      { open, p, save, errors, prompts } = ctx;
    const info = {};
    const start = async (data) => {
      const z = await JSZip.loadAsync(data || (await b.xlsx.writeBuffer()));
      // Put generated font elements in schema order before testing the importer.
      const styles = await read(z, "xl/styles.xml");
      z.file(
        "xl/styles.xml",
        styles.replace(
          /<font>(<color [^>]+\/>)(<family [^>]+\/>)(<scheme [^>]+\/>)(<sz [^>]+\/>)(<name [^>]+\/>)<\/font>/g,
          "<font>$4$1$5$2$3</font>",
        ),
      );
      return open(name + ".xlsx", await z.generateAsync({ type: "nodebuffer" }));
    };
    const show = (ks) =>
      p.evaluate(
        (keys) =>
          keys.map(
            (k) =>
              document.querySelector('.sheet-cell[data-address="' + k + '"] .cell-content')?.textContent ??
              "",
          ),
        ks,
      );
    const inspect = async (ks) => {
      info.shown = await show(ks);
      const raw = await save();
      if (process.env.CWS_NATIVE_FIXTURE_DIR)
        await writeFile(join(process.env.CWS_NATIVE_FIXTURE_DIR, "integrity-" + name + ".xlsx"), raw);
      const z = await JSZip.loadAsync(raw);
      const x = await read(z, sheet);
      const w = await read(z, book);
      info.cells = ks.map((k) => cell(x, k));
      info.calcPr = w.match(/<calcPr [^>]+>/)?.[0];
      await open(name + "-reopen.xlsx", raw);
      info.reopen = await show(ks);
      return { z, x, w, raw };
    };
    await f({ ...ctx, b, s, start, show, inspect, info });
    assert.deepEqual(errors, []);
    assert.deepEqual(prompts, []);
    if (name === "metadata") {
      for (const attr of ['saveExternalLinkValues="0"', 'autoCompressPictures="0"'])
        assert.ok(info.wb.includes(attr), info.wb);
      for (const attr of [
        'published="0"',
        'enableFormatConditionsCalculation="0"',
        'transitionEvaluation="1"',
        'codeName="SalesCode"',
      ])
        assert.ok(info.pr.includes(attr), info.pr);
    }
    if (name === "manual") {
      assert.match(info.calcPr, /calcMode="manual"/);
      assert.match(info.cells[1], /<v>80<\/v>/);
      assert.deepEqual(info.before, ["20"]);
      assert.deepEqual(info.shown, ["8", "20"]);
      assert.deepEqual(info.reopen, ["8", "80"]); // default calcOnSave
      return;
    }
    if (name.startsWith("shift-")) {
      const { tables, queries } = info.afterState;
      assert.equal(queries.length, 1);
      const [range, owner, status, error] = queries[0];
      if (name === "shift-delete") {
        assert.equal(status, "failed");
        assert.ok(error);
        assert.equal(tables.length, 0);
      } else {
        assert.equal(status, "success", error);
        assert.equal(tables.length, 1);
        assert.equal(owner, tables[0][2]);
        assert.equal(owner, info.beforeState.queries[0][1]);
        assert.equal(tables[0][1], name === "shift-insert" ? "E1:E3" : "D2:D4");
        assert.deepEqual(
          [range.top, range.left, range.bottom, range.right],
          name === "shift-insert" ? [1, 5, 3, 5] : [2, 4, 4, 4],
        );
      }
    }
    if (["space", "hidden", "missingOwner"].includes(name)) {
      assert.equal(info.status, "failed");
      assert.ok(info.error);
      assert.deepEqual(info.before, info.shown);
      if (name === "hidden") assert.match(info.cells[1], /<v>75<\/v>/);
    }
    if (name.startsWith("csv")) assert.equal(info.status, "success", info.error);
    if (name === "crossSpill") assert.deepEqual(info.before, ["1", "2", "3", "6"]);
    if (name === "chain") assert.deepEqual(info.before, ["6", "12"]);
    if (name === "caseCheck") assert.deepEqual(info.before, ["9", "-3", "42", "2", "3", "29", "3"]);
    if (["literal", "typedText", "csvText", "mtypes"].includes(name)) {
      for (const xml of info.cells) {
        assert.match(xml, / t="s"/);
        assert.doesNotMatch(xml, /<f[ >]/);
      }
    }
    if (name === "precision") {
      for (const xml of info.cells) assert.doesNotMatch(xml, /CWSDISPLAYPRECISION/);
      assert.match(info.calcPr, /fullPrecision="0"/);
      assert.deepEqual(
        info.cells.map((v) => Number(v.match(/<v>([^<]+)/)[1])),
        [0.33, 0.33, 0.66, 66],
      );
    }
    assert.deepEqual(info.shown, expected[name], "in grid");
    assert.deepEqual(info.reopen, expected[name], "after re-opening XLSX");
  });
const expr = [
  ["mtypes", "M", '#table({"Key","Text","Code","SKU"},{{"00123","=1+2","00000000800012345678","1E5"}})'],
  ["mnull", "M", '#table({"Count","Math","Product","End"},{{List.Count({1,null,2}),null+1,null*2,"ok"}})'],
  [
    "dax",
    "DAX",
    'EVALUATE ROW("Empty",IF(COUNTROWS(FILTER(Facts,Facts[Qty]<0))==BLANK(),1,0),"Measure",CALCULATE(CALCULATE(SUM(Facts[Qty]),Facts[Qty]=2),Facts[Qty]=3),"Test",SUM(Facts[Qty]),"End",1)',
  ],
];
for (const [n, lang, exprText] of expr)
  run(n, async ({ start, p, s, inspect, info }) => {
    if (lang === "DAX")
      s.addTable({
        name: "Facts",
        ref: "A1",
        columns: [{ name: "Key" }, { name: "Qty" }],
        rows: [
          ["A", 2],
          ["B", 3],
          ["C", 4],
        ],
      });
    info.request = exprText;
    await start();
    await go(p, "D1");
    await loadM(p, exprText, lang);
    await inspect(["D2", "E2", "F2", "G2"]);
  });
for (const n of ["space", "hidden", "missingOwner", "csvText", "csvBlank"])
  run(n, async ({ s, start, p, open, save, info, inspect, show }) => {
    s.getCell("D1").value = "Key";
    s.getCell("D2").value = "A";
    if (n === "space") s.getCell("D3").value = "   ";
    if (n === "hidden") {
      s.getCell("D3").value = 75;
      s.getCell("D3").numFmt = ";;;";
    }
    if (n === "missingOwner") s.getCell("D2").value = "Manual after unlink";
    await start();
    let m = await saveModel(save);
    m.sheets[0].queries = [
      {
        id: "q",
        name: "CSV",
        sourceName: "local.csv",
        sourceType: "textCsv",
        range: { sheetIndex: 0, top: 1, bottom: 2, left: 4, right: 4 },
        sourceText: n === "csvText" ? "Key\n=1+2\n000123" : n === "csvBlank" ? "Key\n\nC" : "Key\nB\nC",
        delimiter: ",",
        typeDetection: "none",
        hasHeader: true,
        loadMode: "table",
        refreshWithAll: true,
        transformSteps: [],
        ...(n === "missingOwner" ? { outputTableId: "deleted-table" } : {}),
      },
    ];
    await asDoc(open, m, n);
    info.before = await show(["D2", "D3"]);
    await refresh(p);
    const result = await saveModel(save);
    const q = result.sheets[0].queries[0];
    info.status = q.lastRefreshStatus;
    info.error = q.refreshError;
    if (n === "csvText") assert.ok(!result.sheets[0].cells["2:4"]?.formula);
    await inspect(["D2", "D3"]);
  });
run("precision", async ({ b, s, start, inspect }) => {
  for (let row = 2; row <= 3; row++) {
    const c = s.getCell("D" + row);
    c.value = { formula: "1/3", result: 0.33 };
    c.numFmt = "0.00";
  }
  s.getCell("D4").value = { formula: "SUM(D2:D3)", result: 0.66 };
  s.getCell("D4").numFmt = "0.00";
  s.getCell("D5").value = { formula: "D4*100", result: 66 };
  s.getCell("D5").numFmt = "0";
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(z, book, "<calcPr ", '<calcPr fullPrecision="0" ');
  await start(await z.generateAsync({ type: "nodebuffer" }));
  await inspect(["D2", "D3", "D4", "D5"]);
});
run("manual", async ({ b, s, start, edit, show, inspect, info }) => {
  s.getCell("D2").value = { formula: "B2*10", result: 20 };
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(z, book, "<calcPr ", '<calcPr calcMode="manual" ');
  await start(await z.generateAsync({ type: "nodebuffer" }));
  info.before = await show(["D2"]);
  await edit("B2", "8");
  await inspect(["B2", "D2"]);
});
run("crossSpill", async ({ b, s, start, edit, show, inspect, info }) => {
  b.addWorksheet("Input").getCell("A1").value = 3;
  s.getCell("B2").value = { formula: "Input!A1", result: 3 };
  s.getCell("D2").value = { formula: "_xlfn.SEQUENCE(B3)", result: 1 };
  s.getCell("F2").value = { formula: "SUM(D2#)", result: 6 };
  const cells = ["D2", "D3", "D4", "F2"];
  await start();
  info.before = await show(cells);
  await edit("B3", "2");
  await inspect(cells);
});
run("metadata", async ({ b, s, start, inspect, info }) => {
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(z, book, "<workbookPr ", '<workbookPr saveExternalLinkValues="0" autoCompressPictures="0" ');
  await change(
    z,
    sheet,
    "<dimension ",
    '<sheetPr published="0" enableFormatConditionsCalculation="0" transitionEvaluation="1" codeName="SalesCode"/><dimension ',
  );
  await start(await z.generateAsync({ type: "nodebuffer" }));
  const { x, w } = await inspect(["B2"]);
  info.wb = w.match(/<workbookPr\b[^>]+>/)?.[0];
  info.pr = x.match(/<sheetPr\b[^>]+>/)?.[0];
});

for (const action of ["insert", "delete", "insertRow"])
  run("shift-" + action, async ({ s, p, start, show, edit, save, info, inspect }) => {
    await start();
    await go(p, "D1");
    info.request = '#table({"Result"},{{"A"},{"B"}})';
    await loadM(p, info.request);
    await p.waitForFunction(
      () => document.querySelector('.sheet-cell[data-address="D3"] .cell-content')?.textContent === "B",
    );
    const isRow = action === "insertRow";
    await p
      .locator(isRow ? '.row-header[data-row="1"]' : '.column-header[data-col="4"]')
      .first()
      .click({ button: "right" });
    await p.click(
      '[data-cell-menu-action="' +
        (action === "delete" ? "delete" : "insert") +
        "-entire-" +
        (isRow ? "row" : "column") +
        '"]',
    );
    await edit("D1", "USER-ENTRY");
    const points = ["D1", "D2", "D3", "D4", "E1", "E2", "E3"];
    info.before = await show(points);
    const snapshot = async (label) => {
      const m = await saveModel(save);
      const s = m.sheets[0];
      info[label] = {
        tables: s.tables.map((t) => [t.name, t.ref, t.id]),
        queries: s.queries.map((q) => [q.range, q.outputTableId, q.lastRefreshStatus, q.refreshError]),
      };
    };
    await snapshot("beforeState");
    await refresh(p);
    await snapshot("afterState");
    await inspect(points);
  });
run("format", async ({ s, start, inspect }) => {
  for (const [r, fmt] of ["0", "0.0", "0.00", "0%", ";;;", "#,##0", "00000"].entries()) {
    const c = s.getCell("D" + (r + 2));
    c.value = 12.567;
    c.numFmt = fmt;
  }
  await start();
  await inspect(["D2", "D3", "D4", "D5", "D6", "D7", "D8"]);
});
run("literal", async ({ s, start, inspect }) => {
  for (const [r, v] of ["=1+2", "000123", "001234567890123456789", "-1", " +1 "].entries()) {
    const c = s.getCell("D" + (r + 2));
    c.value = v;
    c.numFmt = "@";
  }
  await start();
  await inspect(["D2", "D3", "D4", "D5", "D6"]);
});
run("chain", async ({ b, s, start, inspect, edit, show, info }) => {
  let other = b.addWorksheet("Input");
  other.getCell("A1").value = { formula: "Sales!B3", result: 3 };
  other.getCell("B1").value = { formula: "_xlfn.SEQUENCE(A1)", result: 1 };
  s.getCell("D2").value = { formula: "SUM(Input!B1#)", result: 6 };
  s.getCell("E2").value = { formula: "D2*2", result: 12 };
  await start();
  info.before = await show(["D2", "E2"]);
  await edit("B3", "2");
  await inspect(["B3", "D2", "E2"]);
});
run("caseCheck", async ({ s, start, inspect, info, edit, show }) => {
  for (const [row, formula] of [
    "SUM(B2:B4)",
    "ROUND(-2.5,0)",
    "IFERROR(1/0,42)",
    'SUMIF(A2:A4,"a",B2:B4)',
    'COUNTIF(A2:A4,"*")',
    "SUMPRODUCT(B2:B4,B2:B4)",
    'INDEX(B2:B4,MATCH("B",A2:A4,0))',
  ].entries())
    s.getCell("D" + (row + 2)).value = { formula, result: 999 };
  await start();
  const ks = ["D2", "D3", "D4", "D5", "D6", "D7", "D8"];
  info.before = await show(ks);
  await edit("B3", "5");
  await inspect(ks);
});

run("percent", async ({ s, start, inspect }) => {
  s.views = [{ state: "normal" }];
  s.getColumn("D").width = 22;
  s.getColumn("E").width = 22;
  for (const [i, [v, fmt]] of [
    [0.125, "0.0%"],
    [12.567, "0.00"],
    [0.125, ";;;"],
    [1234, '"$"#,##0.00'],
    [42, "00000"],
  ].entries()) {
    for (const col of ["D", "E"]) {
      const c = s.getCell(col + (i + 2));
      c.value = col === "D" ? v : { formula: String(v), result: v };
      c.numFmt = fmt;
    }
  }
  await start();
  await inspect(["D2", "D3", "D4", "D5", "D6", "E2", "E3", "E4", "E5", "E6"]);
});
run("typedText", async ({ start, p, inspect, info }) => {
  info.request =
    'let T=#table({"Code","Key"},{{"00123","=1+2"}}) in Table.TransformColumnTypes(T,{{"Code",type text},{"Key",type text}})';
  await start();
  await go(p, "D1");
  await loadM(p, info.request);
  await inspect(["D2", "E2"]);
});

test("An existing table identity outranks stale coordinates and cannot be stolen by an overlapping query", () => {
  const old = { top: 1, left: 1, right: 2, bottom: 3 };
  const moved = { ...old, left: 4, right: 5 };
  const query = { id: "q", range: old, outputTableId: "bound" };
  const table = { id: "bound", queryId: "q", range: moved };
  const data = { tables: [table], queries: [query] };
  assert.deepEqual(queryOutputRange(data, query), moved);
  assert.equal(planQueryOutput(data, moved, query).owner, table);
  assert.throws(() => planQueryOutput(data, old, query));
  assert.throws(() => planQueryOutput({ ...data, tables: [{ ...table, queryId: "other" }] }, moved, query));
  assert.throws(() => planQueryOutput({ ...data, tables: [table, { ...table, id: "stale" }] }, moved, query));
  const deleted = { ...data, tables: [] };
  assert.throws(() => planQueryOutput(deleted, old, query));
  assert.equal(planQueryOutput(deleted, old, query, { rebind: true }).old, null);
});
test("Typed M nulls and DAX BLANK respect operator and filter scope", () => {
  const evaluate = (language, expression) =>
    dataExpression({ language, expression }, null, () => ({
      columns: ["Qty", "Code"],
      rows: [
        [2, "A"],
        [3, "B"],
        [2, "C"],
      ],
    })).rows[0][0];
  const m = (e) => evaluate("M", e);
  const dax = (e) => evaluate("DAX", e);
  assert.equal(m("List.NonNullCount({null, 0, false})"), 2);
  for (const op of ["+", "-", "*", "/", "<", ">="]) assert.equal(m("1 " + op + " null"), null);
  assert.equal(m("null = null"), true);
  assert.equal(dax("COUNTROWS(FILTER(Facts,Facts[Qty]<0))"), null);
  assert.equal(dax('CALCULATE(CALCULATE(SUM(Facts[Qty]),Facts[Qty]=2),Facts[Qty]=3,Facts[Code]="A")'), 2);
  assert.equal(dax("CALCULATE(CALCULATE(COUNTROWS(Facts),KEEPFILTERS(Facts[Qty]=2)),Facts[Qty]=3)"), null);
  assert.equal(dax("CALCULATE(COUNTROWS(Facts),Facts[Qty]>1,Facts[Qty]<3)"), 2);
});
test("Displayed precision respects sign, optional decimals, percent and quoted literals", () => {
  for (const [input, format, want] of [
    [-1.005, "0;[Red](0.00)", -1.01],
    [0.12678, "0.0%", 0.127],
    [12.345, '0.##"%"', 12.35],
    [9999.5, "#,##0", 10000],
    [2.45, "General", 2.45],
    [45300.25, "yyyy/mm/dd", 45300.25],
    ["0002", "0", "0002"],
  ])
    assert.equal(roundDisplayed(input, format), want);
});
test("Manual calculation without calcOnSave retains cached result until Calculate Now", async (t) => {
  const { open, p, edit, save, grid, prompts, errors } = await session(t);
  const [b, s] = make();
  s.getCell("D2").value = { formula: "B2*10", result: 20 };
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(z, book, "<calcPr ", '<calcPr calcMode="manual" calcOnSave="0" ');
  await open("manual-no-save.xlsx", await z.generateAsync({ type: "nodebuffer" }));
  await edit("B2", "7");
  assert.equal(await grid("D2"), "20");
  await open("manual-reopen.xlsx", await save());
  assert.equal(await grid("D2"), "20");
  await p.click('[data-ribbon-tab="formula"]');
  await p.click('[data-ribbon-command="formula-calculate-now"]');
  assert.equal(await grid("D2"), "70");
  await open("manual-calculated.xlsx", await save());
  assert.equal(await grid("D2"), "70");
  assert.deepEqual([errors, prompts], [[], []]);
});
