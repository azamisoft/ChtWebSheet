import { dataExpression } from "../../src/modules/data/query-expressions.js";
import { planQueryOutput, clearQueryTail } from "../../src/modules/data/query-output.js";
import { session } from "./helpers/excel-session.mjs";
import test from "node:test";
import fs from "node:fs/promises";
import assert from "node:assert/strict";
import path from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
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
const cell = (x, k) => x.match(new RegExp('<c r="' + k + '"[^>]*>.*?</c>'))?.[0]?.slice(0, 161);
const make = () => {
  let b = new ExcelJS.Workbook(),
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

const run = (name, f) =>
  test("Excel write integrity / " + name, async (t) => {
    const ctx = await session(t);
    const [b, s] = make();
    await f({
      ...ctx,
      b,
      s,
      info: {},
      start: async (input) => ctx.open(name + ".xlsx", input ?? (await b.xlsx.writeBuffer())),
      out: async () => {
        const bytes = await ctx.save();
        if (
          process.env.CWS_NATIVE_FIXTURE_DIR &&
          ["wblock", "properties", "shrink", "validation2"].includes(name)
        )
          await fs.writeFile(path.join(process.env.CWS_NATIVE_FIXTURE_DIR, "guard-" + name + ".xlsx"), bytes);
        const z = await JSZip.loadAsync(bytes);
        return { z, x: await read(z, sheet), w: await read(z, book), bytes };
      },
    });
    assert.deepEqual(ctx.errors, []);
    if (name !== "blocked" && name !== "loss") assert.deepEqual(ctx.prompts, []);
    else assert.ok(ctx.prompts.length);
  });
const asDoc = async (fn, m, name) =>
  fn(
    name + ".html",
    Buffer.from(
      '<script id="websheet-model" type="application/json">' +
        JSON.stringify(m).replace(/</g, "\\u003c") +
        "</script>",
    ),
  );
run("properties", async ({ b, s, info, start, out }) => {
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(
    z,
    book,
    "<sheets>",
    '<workbookProtection lockStructure="1" workbookPassword="83AF"/><sheets>',
  );
  await change(z, sheet, "<dimension ", '<sheetPr codeName="Sheet_Sales"/><dimension ');
  await change(
    z,
    sheet,
    "</worksheet>",
    '<phoneticPr fontId="0" type="Hiragana" alignment="left"/><ignoredErrors><ignoredError sqref="B2:B4" numberStoredAsText="1"/></ignoredErrors></worksheet>',
  );
  await start(await z.generateAsync({ type: "nodebuffer" }));
  let { x, w } = await out();
  assert.match(w, /lockStructure="1"/);
  assert.match(w, /workbookPassword="83AF"/);
  assert.match(x, /codeName="Sheet_Sales"/);
  assert.match(x, /<phoneticPr (?=[^>]*type="Hiragana")(?=[^>]*fontId="\d+")(?=[^>]*alignment="left")/);
  assert.match(x, /<ignoredError (?=[^>]*numberStoredAsText="1")(?=[^>]*sqref="B2:B4")/);
});
run("blocked", async ({ s, info, start, out, grid, open, edit }) => {
  s.getCell("D2").value = { formula: "_xlfn.SEQUENCE(3)", result: { error: "#SPILL!" } };
  s.getCell("D3").value = "KeepMe";
  s.getCell("E2").value = { formula: "D2+1", result: { error: "#SPILL!" } };
  await start();
  info.before = await Promise.all(["D2", "D3", "D4", "E2"].map(grid));
  let { x, bytes } = await out();
  info.saved = ["D2", "D3", "D4", "E2"].map((k) => cell(x, k));
  await open("blocked2.xlsx", bytes);
  info.after = await Promise.all(["D2", "D3", "D4", "E2"].map(grid));
  assert.deepEqual(info.before, ["#SPILL!", "KeepMe", "", "#SPILL!"]);
  assert.deepEqual(info.after, info.before);
  assert.match(info.saved[0], /SEQUENCE/);
  assert.doesNotMatch(info.saved[0], /<v>0/);
});
run("subtotal", async ({ s, info, start, out, grid }) => {
  s.getRow(3).hidden = true;
  s.getCell("B5").value = { formula: "SUBTOTAL(109,B2:B4)", result: 6 };
  for (const [i, f] of [
    "SUBTOTAL(109,B2:B5)",
    "AGGREGATE(9,1,B2:B5)",
    "AGGREGATE(9,5,B2:B5)",
    "AGGREGATE(9,4,B2:B5)",
    "SUBTOTAL(109,B2:B4,B2:B4)",
  ].entries())
    s.getCell("D" + (i + 2)).value = { formula: f, result: 999 };
  await start();
  let keys = ["B5", "D2", "D3", "D4", "D5", "D6"];
  info.before = await Promise.all(keys.map(grid));
  let { x } = await out();
  info.cache = keys.map((k) => cell(x, k)?.match(/<v>(.*)<\/v>/)?.[1]);
  assert.deepEqual(info.before, ["6", "6", "6", "12", "15", "12"]);
  assert.deepEqual(info.cache, info.before);
});
run("shrink", async ({ b, s, info, start, out, open, grid, p, edit, save }) => {
  s.addTable({
    name: "SalesData",
    ref: "A1",
    columns: [{ name: "Key" }, { name: "Qty" }],
    rows: [
      ["A", 2],
      ["B", 3],
      ["C", 4],
    ],
  });
  await start();
  await go(p, "D1");
  await loadM(
    p,
    'let T=Excel.CurrentWorkbook(){[Name="SalesData"]}[Content] in Table.SelectRows(T, each [Qty] > 1)',
  );
  const ks = ["D2", "D3", "D4", "E4"];
  info.before = await Promise.all(ks.map(grid));
  await edit("B3", "0");
  await refresh(p);
  await p.waitForFunction(
    () => document.querySelector('.sheet-cell[data-address="D3"] .cell-content')?.textContent === "C",
  );
  const displayed = () =>
    p.evaluate(
      (keys) =>
        keys.map(
          (k) =>
            document.querySelector('.sheet-cell[data-address="' + k + '"] .cell-content')?.textContent ?? "",
        ),
      ks,
    );
  info.after = await displayed();
  const saved = await saveModel(save);
  info.tables = saved.sheets[0].tables.map((t) => [t.name, t.range.top, t.range.bottom]);
  info.query = saved.sheets[0].queries.map((t) => [t.name, t.range.bottom]);
  let { x, z, bytes } = await out();
  info.export = cell(x, "E4");
  info.outputs = await Promise.all(
    z
      .file(/^xl\/tables\/.*xml$/)
      .map(async (f) => [f.name, (await f.async("string")).match(/ ref="(.*?)"/)?.[1]]),
  );
  await open("shrink2.xlsx", bytes);
  await grid("D3");
  info.reopen = await displayed();
  assert.deepEqual(info.before, ["A", "B", "C", "4"]);
  assert.deepEqual(info.after, ["A", "C", "", ""]);
  assert.deepEqual(info.reopen, info.after);
  assert.deepEqual(info.tables, [
    ["SalesData", 1, 4],
    ["Table2", 1, 3],
  ]);
  assert.equal(info.query[0][1], 3);
  assert.deepEqual(info.outputs.map((f) => f[1]).sort(), ["A1:B4", "D1:E3"]);
});
run("wblock", async ({ b, p, start, out, open, save }) => {
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(
    z,
    book,
    "<sheets>",
    '<workbookProtection lockStructure="1" workbookPassword="83AF"/><sheets>',
  );
  await start(await z.generateAsync({ type: "nodebuffer" }));
  let { w, bytes } = await out();
  assert.match(w, /lockStructure="1"/);
  await open("locked.xlsx", bytes);
  await p.keyboard.press("Shift+F11");
  const saved = await saveModel(save);
  assert.equal(saved.sheets.length, 1);
  assert.equal(saved.excelMetadata.workbookProtection.workbookPassword, "83AF");
});
run("writeLocked", async ({ b, s, info, start, out, save, open, p, grid }) => {
  s.getCell("B3").protection = { locked: false };
  await s.protect("test", { spinCount: 5 });
  await start();
  const m = await saveModel(save);
  info.protected = m.sheets[0].protection.enabled;
  info.lock = m.sheets[0].cells["2:2"].protection || "default";
  m.macros = [
    {
      id: "local",
      name: "TryWrite",
      code: 'Sub TryWrite()\nRange("B3").Value = 55\nRange("B2").Value = 99\nEnd Sub',
    },
  ];
  await asDoc(open, m, "locked");
  info.before = await grid("B2");
  await p.click('[data-ribbon-tab="view"]');
  await p.click('[data-ribbon-command="view-macros"]');
  await p.click('[data-data-dialog-action="macro-run"]');
  info.after = await grid("B2");
  info.dialog = await p.locator("[data-message-box-result]").count();
  assert.equal(info.before, "2");
  assert.equal(info.after, "2");
  assert.equal(await grid("B3"), "3");
  assert.ok(info.dialog);
  await p.locator("[data-message-box-result]").first().click();
  assert.ok(!(await saveModel(save)).macros[0].lastRunAt);
  let { x } = await out();
  assert.match(x, /sheetProtection/);
  assert.ok(cell(x, "B2").includes("<v>2</v>"));
  assert.ok(cell(x, "B3").includes("<v>3</v>"));
});
for (const scenario of ["collision", "protectedCollision", "lockedTail", "unlocked"])
  run("CSV refresh / " + scenario, async ({ s, p, info, start, out, save, open, grid }) => {
    const protect = scenario !== "collision";
    s.getCell("D1").value = "ID";
    s.getCell("D2").value = "A";
    if (scenario.endsWith("ollision")) s.getCell("D3").value = "manual-text";
    if (["lockedTail", "unlocked"].includes(scenario)) {
      for (const k of ["D1", "D2"]) s.getCell(k).protection = { locked: false };
      if (scenario === "unlocked") s.getCell("D3").protection = { locked: false };
    }
    if (protect) await s.protect("test", { spinCount: 7 });
    await start();
    const m = await saveModel(save);
    m.sheets[0].queries = [
      {
        id: "probe",
        name: "Csv",
        sourceName: "test.csv",
        sourceType: "textCsv",
        range: { sheetIndex: 0, top: 1, bottom: 2, left: 4, right: 4 },
        sourceText: "ID\nB\nC",
        delimiter: ",",
        hasHeader: true,
        loadMode: "table",
        refreshWithAll: true,
        transformSteps: [],
      },
    ];
    await asDoc(open, m, "csv" + protect);
    info.before = await Promise.all(["D2", "D3"].map(grid));
    await refresh(p);
    const waitRefresh = async () => {
      await p.waitForFunction(
        () =>
          document.querySelector('.sheet-cell[data-address="D2"] .cell-content')?.textContent === "B" ||
          document.querySelector("[data-message-box-result]"),
      );
    };
    await waitRefresh();
    info.after = await Promise.all(["D2", "D3"].map(grid));
    if (scenario === "unlocked") {
      assert.deepEqual(info.after, ["B", "C"]);
      await p.keyboard.press("Control+z");
      assert.equal(await grid("D2"), "A");
      await refresh(p);
      await waitRefresh();
      assert.equal(await grid("D2"), "B", await p.locator("#statusText").textContent());
      const updated = (await saveModel(save)).sheets[0];
      assert.equal(updated.queries[0].lastRefreshStatus, "success");
      assert.equal(updated.tables.length, 1);
      assert.equal(updated.queries[0].outputTableId, updated.tables[0].id);
      const { bytes } = await out();
      await open("unlocked.xlsx", bytes);
      assert.deepEqual(await Promise.all(["D2", "D3"].map(grid)), info.after);
      return;
    }
    await p.locator("[data-message-box-result]").first().click();
    assert.deepEqual(info.after, info.before);
    const m2 = await saveModel(save);
    const q = m2.sheets[0].queries[0];
    assert.equal(q.lastRefreshStatus, "failed");
    assert.ok(q.refreshError);
    assert.match(q.refreshError, protect ? /保護/ : /既存/);
    assert.equal(q.range.bottom, 2);
    assert.equal(!!m2.sheets[0].protection?.enabled, protect);
    const { bytes } = await out();
    await open("csv-locked.xlsx", bytes);
    assert.deepEqual(await Promise.all(["D2", "D3"].map(grid)), info.before);
  });
run("round", async ({ info, start, p, grid, out }) => {
  await start();
  await go(p, "D1");
  await loadM(p, 'let T=#table({"n"},{{2.5},{-3.5}}) in Table.TransformColumnTypes(T,{{"n", Int64.Type}})');
  info.round = await Promise.all(["D2", "D3"].map(grid));
  let { x } = await out();
  info.caches = ["D2", "D3"].map((a) => cell(x, a));
  assert.deepEqual(info.round, ["2", "-4"]);
  assert.ok(info.caches[0].includes("<v>2</v>"));
  assert.ok(info.caches[1].includes("<v>-4</v>"));
});
run("validation2", async ({ info, start, p, grid, out, open, edit, b, s, save }) => {
  s.getCell("D2").value = 5;
  s.getCell("D3").value = 6;
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(
    z,
    sheet,
    "</sheetData>",
    '</sheetData><dataValidations count="2"><dataValidation type="custom" showErrorMessage="1" sqref="D2"><formula1>D2&gt;B2</formula1></dataValidation><dataValidation type="custom" showErrorMessage="1" sqref="D3"><formula1>D2&gt;B2</formula1></dataValidation></dataValidations>',
  );
  await start(await z.generateAsync({ type: "nodebuffer" }));
  let tryEdit = async () => {
    await edit("D3", "1");
    const button = p.locator('[data-message-box-result="cancel"]');
    const flag = await button.count();
    if (flag) await button.click();
    return [flag, await grid("D3")];
  };
  let { x, bytes } = await out();
  info.rules = x.match(/<dataValidations.+?<\/dataValidations>/)?.[0];
  info.before = await tryEdit();
  await save("html");
  await open("v2.xlsx", bytes);
  info.reopened = await tryEdit();
  assert.equal(info.rules.match(/<dataValidation /g).length, 2);
  assert.deepEqual(info.before, [0, "1"]);
  assert.deepEqual(info.reopened, info.before);
});

run("dax", async ({ s, info, p, start, grid, out }) => {
  s.addTable({
    name: "Facts",
    ref: "A1",
    columns: [{ name: "Key" }, { name: "Qty" }],
    rows: [
      ["A", 0],
      ["B", null],
      ["C", 4],
    ],
  });
  await start();
  await go(p, "D1");
  await loadM(
    p,
    'EVALUATE ROW("Normal",COUNTROWS(FILTER(Facts,Facts[Qty]=0)),"Strict",COUNTROWS(FILTER(Facts,Facts[Qty]==0)))',
    "DAX",
  );
  info.counts = await Promise.all(["D2", "E2"].map(grid));
  const { x } = await out();
  info.cache = ["D2", "E2"].map((a) => cell(x, a));
  assert.deepEqual(info.counts, ["2", "1"]);
  assert.ok(info.cache[0].includes("<v>2</v>"));
  assert.ok(info.cache[1].includes("<v>1</v>"));
});

run("loss", async ({ b, start, out, prompts, downloads, save }) => {
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(z, sheet, "</worksheet>", '<cellWatches><cellWatch r="B2"/></cellWatches></worksheet>');
  await start(await z.generateAsync({ type: "nodebuffer" }));
  await save("xlsx", false);
  assert.equal(downloads.length, 0);
  assert.ok(prompts.some((text) => text.includes("cellWatches")));
  await out();
});
test("M ties round symmetrically, DAX coerces only loose comparisons", () => {
  const evalExpr = (language, expression) =>
    dataExpression({ language, expression }, null, () => null).rows[0][0];
  for (const [n, expected] of [
    [2.5, 2],
    [3.5, 4],
    [-2.5, -2],
    [-3.5, -4],
    [2.6, 3],
    [-2.6, -3],
  ]) {
    assert.equal(evalExpr("M", "Int64.From(" + n + ")"), expected);
    assert.equal(evalExpr("M", "Number.Round(" + n + ")"), expected);
  }
  assert.equal(evalExpr("M", "null = 0"), false);
  assert.equal(evalExpr("M", "Int64.From(null)"), null);
  assert.throws(() => evalExpr("M", "Int64.From(9007199254740992)"));
  for (const constant of ['""', "FALSE()", "0"]) {
    assert.equal(evalExpr("DAX", "BLANK() = " + constant), true);
    assert.equal(evalExpr("DAX", constant + " == BLANK()"), false);
    assert.equal(evalExpr("DAX", constant + " <> BLANK()"), false);
  }
  assert.equal(evalExpr("DAX", "BLANK() == BLANK()"), true);
});
test("query output owns only its rectangle, including width changes", () => {
  const range = { top: 1, left: 2, bottom: 3, right: 4 },
    query = { id: "q", range, outputTableId: "t" };
  const sheet = { queries: [query], tables: [{ id: "t", range, queryId: "q" }] };
  const plan = planQueryOutput(sheet, { ...range, bottom: 2, right: 3 }, query);
  assert.equal(plan.owner, sheet.tables[0]);
  const cleared = [];
  clearQueryTail(plan, (r, c) => cleared.push([r, c]));
  assert.deepEqual(cleared, [
    [1, 4],
    [2, 4],
    [3, 2],
    [3, 3],
    [3, 4],
  ]);
  const other = { ...range, left: 5, right: 5 };
  for (const objects of [
    { tables: [{ id: "other", range }] },
    { merges: [other] },
    { queries: [query, { range: other }] },
  ]) {
    assert.throws(() => planQueryOutput({ ...sheet, ...objects }, { ...range, right: 5 }, query));
  }
  assert.throws(() => planQueryOutput(sheet, { ...range, right: 16385 }, query));
});

run("resize cycle", async ({ s, p, grid, edit, save, start, open }) => {
  s.addTable({
    name: "Items",
    ref: "A1",
    columns: [{ name: "Key" }, { name: "Qty" }],
    rows: [
      ["A", 2],
      ["B", 3],
      ["C", 4],
    ],
  });
  s.getCell("F6").value = { formula: "SUM(E2:E4)", result: 0 };
  await start();
  await go(p, "D1");
  await loadM(
    p,
    'let T=Excel.CurrentWorkbook(){[Name="Items"]}[Content] in Table.SelectRows(T, each [Qty] > 1)',
  );
  assert.equal(await grid("D4"), "C");
  for (const addr of ["B2", "B3", "B4"]) await edit(addr, "0");
  for (const [i, [key, qty]] of [
    ["", 0],
    ["B", 8],
    ["B", 8],
  ].entries()) {
    if (i === 1) await edit("B3", "8");
    await refresh(p);
    await p.waitForFunction(
      (k) =>
        (document.querySelector('.sheet-cell[data-address="D2"] .cell-content')?.textContent ?? "") === k,
      key,
    );
    const bytes = await save();
    const z = await JSZip.loadAsync(bytes);
    const refs = await Promise.all(
      z.file(/^xl\/tables\/.*xml$/).map(async (f) => (await f.async("string")).match(/ ref="(.+?)"/)[1]),
    );
    assert.deepEqual(refs.sort(), ["A1:B4", key ? "D1:E2" : "D1:E1"]);
    for (const part of z.file(/^xl\/tables\/.*xml$/)) {
      const table = await part.async("string");
      const ref = table.match(/<table\b[^>]*\bref="([^"]+)"/)?.[1];
      assert.ok(ref);
      assert.equal(table.match(/<autoFilter\b[^>]*\bref="([^"]+)"/)?.[1], ref);
    }
    await open("cycle" + i + ".xlsx", bytes);
    assert.equal(await grid("D1"), "Key");
    assert.equal(await grid("F6"), String(qty));
    assert.equal(
      await p.evaluate(
        () => document.querySelector('.sheet-cell[data-address="D2"] .cell-content')?.textContent ?? "",
      ),
      key,
    );
  }
});

run("shifted validation and ignored error areas", async ({ b, s, p, start, out }) => {
  b.addWorksheet("Other").getCell("A1").value = 1;
  s.getCell("D2").dataValidation = { type: "custom", formulae: ["D2>$B2+Other!A$1"] };
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  await change(
    z,
    sheet,
    "</worksheet>",
    '<ignoredErrors><ignoredError sqref="D2:D4" numberStoredAsText="1"/></ignoredErrors></worksheet>',
  );
  await start(await z.generateAsync({ type: "nodebuffer" }));
  for (const [axis, selector] of [
    ["row", '.row-header[data-row="2"]'],
    ["column", '.column-header[data-col="2"]'],
  ]) {
    await p.locator(selector).first().click({ button: "right" });
    await p.click('[data-cell-menu-action="insert-entire-' + axis + '"]');
  }
  const { x } = await out();
  assert.equal(x.match(/<formula1>([^<]+)/)?.[1], "E3&gt;$C3+Other!A$1");
  assert.match(x, /<dataValidation [^>]*sqref="E3"/);
  assert.match(x, /<ignoredError [^>]*sqref="E3:E5"/);
});
