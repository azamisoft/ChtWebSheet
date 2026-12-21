// node --test scripts/rag-export.test.mjs
// The workbooks here are written by hand in the shape CWS saves (cells by "row:col", merges, images with a shape).
import { test } from "node:test";
import assert from "node:assert/strict";
import { modelFromHtml, exportUnits, coverageOf, unitsToMarkdown, formatValue, headingClass, diagramsOf, objectsOf } from "../src/rag-export/units.js";
import { createRagExport, createRagArchive, ragBaseName } from "../src/rag-export/export.js";
import { ragMessage, ragPreferredLanguage, ragLanguagePreference } from "../src/rag-export/messages.js";
import JSZip from "jszip";

const SIDE = { style: "solid", width: 1 };
const BOX = { left: SIDE, right: SIDE, top: SIDE, bottom: SIDE };

/** cells: [row, col, value, {box, right, bottom, css, numFmt, formula, richText}] */
function sheet(name, cells, extra = {}) {
  const map = {};
  const merges = [];
  for (const [row, col, raw, o = {}] of cells) {
    const cell = { row, col, raw };
    if (o.box) cell.borders = BOX;
    if (o.css) cell.css = o.css;
    if (o.numFmt) cell.numFmt = o.numFmt;
    if (o.formula) { cell.formula = o.formula; cell.cached = raw; delete cell.raw; }
    if (o.richText) cell.richText = o.richText;
    map[`${row}:${col}`] = cell;
    if (o.right || o.bottom) merges.push({ top: row, left: col, bottom: o.bottom || row, right: o.right || col });
  }
  return { name, state: "visible", rowCount: 300, colCount: 40, cells: map, merges, rows: [], columns: [], images: [],
    defaultColumnWidth: 20, defaultRowHeight: 20, ...extra };
}
const book = (...sheets) => ({ version: 8, sourceName: "設計書.html", sheets });
const at = (x, y) => ({ col: 0, row: 0, nativeCol: 0, nativeRow: 0, nativeColOff: x * 9525, nativeRowOff: y * 9525 });
const shape = (id, x, y, w, h, text, preset, more = {}) => ({ id, name: id, tl: at(x, y), ext: { width: w, height: h },
  shape: { type: more.type || "rect", sourcePreset: preset, text, fillColor: "#FFFFFF", outlineColor: "#000000", ...more } });
const label = (id, x, y, text) => shape(id, x, y, 30, 14, text, "rect", { fillColor: "none", outlineColor: "none" });
function line(id, x1, y1, x2, y2, connections, more = {}) {
  const [x, y, w, h] = [Math.min(x1, x2), Math.min(y1, y2), Math.abs(x2 - x1) || 1, Math.abs(y2 - y1) || 1];
  return { id, name: id, tl: at(x, y), ext: { width: w, height: h }, shape: { type: "arrow", sourcePreset: "straightConnector1",
    points: { x1: (x1 - x) / w, y1: (y1 - y) / h, x2: (x2 - x) / w, y2: (y2 - y) / h }, lineStartArrow: false, lineEndArrow: true, connections, ...more } };
}
const run = (model, opts) => exportUnits(model, { doc: "設計書", ...opts });
const body = (units, type, n = 0) => units.filter((u) => u.type === type)[n].body;

test("the model is the script that parses, not the mention of it before", () => {
  const html = `<!-- edit <script id="websheet-model" type="application/json"> only --><html><body>
    <script id="websheet-model" type="application/json">{"version":8,"sheets":[{"name":"S","cells":{}}]}</script></body></html>`;
  assert.equal(modelFromHtml(html).sheets[0].name, "S");
  assert.throws(() => modelFromHtml("<html></html>"), /no CWS workbook model/);
});

test("a date is written as a date only where the format says so", () => {
  assert.equal(formatValue(40875, "yyyy/mm/dd"), "2011-11-28");
  assert.equal(formatValue(40875, "0.00E+00"), "40875");
  assert.equal(formatValue(40875, "@"), "40875");
  assert.equal(formatValue(0.5, "h:mm"), "0.5");
  assert.equal(formatValue("abc", "yyyy/mm/dd"), "abc");
});

test("headings are told by how a line starts", () => {
  assert.equal(headingClass("［１］処理概要"), "bracket");
  assert.equal(headingClass("１）初期処理"), "paren");
  assert.equal(headingClass("(2)データ追加"), "fullparen");
  assert.equal(headingClass("＜参照テーブル：X＞"), "angle");
  assert.equal(headingClass("5.1 概要"), "dotted");
  assert.equal(headingClass("2024.10.24 に更新した"), null);
  assert.equal(headingClass("１）の４で取得した日報日付をセットする。"), null);
});

// a definition table on squared paper: merged header cells, a record that goes on in the next row, notes, change marks
const definition = () => {
  const cells = [
    [1, 1, "SYS", { box: true, right: 4, bottom: 2 }], [1, 5, "初期設計書", { box: true, right: 11, bottom: 2 }], [1, 12, "日報確定", { box: true, right: 24 }],
    [2, 12, "テーブル定義", { box: true, right: 24 }],
    [5, 1, "［１］参照テーブル"],
    [7, 2, "＜参照テーブル：日報トラン（CB_DLY）＞"],
    [8, 2, "No", { box: true, right: 3 }], [8, 4, "フィールドＩＤ", { box: true, right: 10 }], [8, 11, "説明", { box: true, right: 20 }], [8, 21, "型", { box: true, right: 24 }], [8, 25, "備考", { box: true, right: 36 }],
    [9, 2, 1, { box: true, right: 3 }], [9, 4, "CB_DAY", { box: true }], [9, 11, "登録日", { box: true }], [9, 21, "Date", { box: true }], [9, 25, 40875, { box: true, numFmt: "yyyy/mm/dd" }],
    [10, 2, 2, { box: true, right: 3 }], [10, 4, "CB_KND", { box: true }], [10, 11, "識別子", { box: true }], [10, 21, "Sint", { box: true }], [10, 25, "※１", { box: true }], [10, 37, "*5"],
    [11, 11, "（訂正入力を含む）", { box: true }], [11, 37, "↓"],
    [12, 2, 3, { box: true, right: 3 }], [12, 4, "CB_AMT", { box: true }], [12, 11, "金額", { box: true }], [12, 21, "Int", { box: true }], [12, 37, "*7"],
    [13, 2, "※１"], [13, 4, "３０：登録　３１：誤登録"],
    [14, 4, "４１：訂正"],
  ];
  for (let r = 3; r <= 40; r++) cells.push([r, 39, ((r - 3) % 55) + 1, { formula: "=MOD(ROW()-3,55)+1" }]);
  return book(sheet("2 定義", cells));
};

test("a definition table keeps its columns, its records and its notes", () => {
  const { units, report } = run(definition(), { inlineTableChars: 0 });
  const t = units.find((u) => u.type === "table");
  assert.deepEqual(t.meta.columns, ["No", "フィールドＩＤ", "説明", "型", "備考"]);
  assert.equal(t.meta.rows, 3);
  assert.match(t.body, /\| 1 \| CB_DAY \| 登録日 \| Date \| 2011-11-28 \|/);
  assert.match(t.body, /\| 2 \| CB_KND \| 識別子<br>（訂正入力を含む） \| Sint \| ※１ \|/);          // the row without a number goes on
  assert.match(t.body, /※１ ３０：登録　３１：誤登録\n４１：訂正/);
  assert.deepEqual(t.path, ["［１］参照テーブル", "＜参照テーブル：日報トラン（CB_DLY）＞"]);
  assert.equal(t.anchor.range, "B8:AJ14");
  assert.deepEqual(t.meta.revisions, [5, 7]);
  // every row can be found by itself, with the table's name and the note it points to
  assert.ok(t.search.includes("＜参照テーブル：日報トラン（CB_DLY）＞｜No: 2｜フィールドＩＤ: CB_KND｜説明: 識別子 （訂正入力を含む）｜型: Sint｜備考: ※１｜注: ３０：登録 ３１：誤登録 ４１：訂正"));       // in a search line every run of blanks is one space
  assert.deepEqual(report.sheets[0].lineNumberColumns, [39]);
  assert.deepEqual(report.sheets[0].revisionColumns, [37]);
  assert.doesNotMatch(unitsToMarkdown(units), /\*5|↓/);
  assert.match(units[0].body, /2 定義（SYS 初期設計書 日報確定 \/ テーブル定義）/);        // the title block goes to the document unit
  assert.deepEqual(coverageOf(definition(), units, { inlineTableChars: 0 }).map((c) => c.missing), [[]]);
});

test("a No. column of a table is not taken for line numbers", () => {
  const cells = [[1, 2, "No.", { box: true }], [1, 3, "変更内容", { box: true }]];
  for (let r = 2; r <= 40; r++) cells.push([r, 2, r - 1, { box: true }], [r, 3, `変更 ${r - 1}`, { box: true }]);
  const { units, report } = run(book(sheet("履歴", cells)));
  assert.deepEqual(report.sheets[0].lineNumberColumns, []);
  assert.match(unitsToMarkdown(units), /\| No\. \| 変更内容 \|\n\|---\|---\|\n\| 1 \| 変更 1 \|[^]*\| 39 \| 変更 39 \|/);
});

test("a second header row names the columns under their group", () => {
  const cells = [
    [1, 10, "内部レビュー", { box: true, right: 11 }], [1, 12, "外部レビュー", { box: true, right: 13 }],
    [2, 2, "No.", { box: true }], [2, 3, "変更内容", { box: true, right: 9 }], [2, 10, "実施日", { box: true }], [2, 11, "実施者", { box: true }], [2, 12, "実施日", { box: true }], [2, 13, "実施者", { box: true }],
    [3, 2, 1, { box: true }], [3, 3, "インボイス対応", { box: true, right: 9 }], [3, 10, "4/27", { box: true }], [3, 11, "木村", { box: true }], [3, 13, "三田", { box: true }],
  ];
  const t = run(book(sheet("履歴", cells)), { inlineTableChars: 0 }).units.find((u) => u.type === "table");
  assert.deepEqual(t.meta.columns, ["No.", "変更内容", "内部レビュー > 実施日", "内部レビュー > 実施者", "外部レビュー > 実施日", "外部レビュー > 実施者"]);
  assert.match(t.body, /\| 1 \| インボイス対応 \| 4\/27 \| 木村 \|  \| 三田 \|/);
});

test("cells merged downwards hold for the rows below, and a table without a header gets column names", () => {
  const cells = [
    [1, 2, "機能", { box: true }], [1, 3, "処理", { box: true }],
    [2, 2, "出荷番号管理", { box: true, bottom: 3 }], [2, 3, "番号を保存", { box: true }],
    [3, 3, "通知メールを送信", { box: true }],
    [6, 2, "CPU", { box: true }], [6, 3, 62000, { box: true }], [6, 4, "円", { box: true }],
    [7, 2, "メモリ", { box: true }], [7, 3, 32600, { box: true }], [7, 4, "円", { box: true }],
  ];
  const text = unitsToMarkdown(run(book(sheet("機能", cells))).units);
  assert.match(text, /\| 出荷番号管理 \| 番号を保存 \|\n\| 出荷番号管理 \| 通知メールを送信 \|/);
  assert.match(text, /\| B列 \| C列 \| D列 \|\n\|---\|---\|---\|\n\| CPU \| 62000 \| 円 \|/);
});

// a procedure on squared paper: numbered headings by indentation, lines wrapped by hand, a small table inside a step
const procedure = (steps = 2) => {
  const cells = [[1, 1, "［４］処理内容"]];
  let r = 3;
  for (let n = 1; n <= steps; n++) {
    cells.push([r, 2, `${n}）取得処理 ${n}`]);
    cells.push([r + 1, 3, "日報関係トラン７ワークテーブルからデータを取得し、日報関係トラン７修正バックアッ"]);
    cells.push([r + 2, 3, "プテーブルに追加します。"]);
    cells.push([r + 3, 3, "・"], [r + 3, 4, "対象：当日分"]);
    cells.push([r + 5, 3, "取得条件(WHERE)"]);
    cells.push([r + 6, 3, "No", { box: true, right: 4 }], [r + 6, 5, "条件", { box: true, right: 20 }], [r + 6, 21, "演算子", { box: true, right: 24 }]);
    cells.push([r + 7, 3, 1, { box: true, right: 4 }], [r + 7, 5, `日付 = ${n} で取得した日報日付`, { box: true, right: 20 }], [r + 7, 21, "AND", { box: true, right: 24 }]);
    cells.push([r + 8, 3, 2, { box: true, right: 4 }], [r + 8, 5, "カウンタ = 0", { box: true, right: 20 }]);
    r += 11;
  }
  return book(sheet("4 処理", cells));
};

test("a step stays whole, preserving row breaks instead of guessing sentence joins", () => {
  const { units } = run(procedure(2));
  const s = units.filter((u) => u.type === "section");
  assert.equal(s.length, 1);
  assert.match(s[0].body, /^設計書 ＞ 4 処理 ＞ ［４］処理内容\n\n### 1）取得処理 1\n\n/);
  assert.match(s[0].body, /修正バックアッ\nプテーブルに追加します。\n- 対象：当日分/);
  assert.match(s[0].body, /\*\*取得条件\(WHERE\)\*\*\n\n\| No \| 条件 \| 演算子 \|\n\|---\|---\|---\|\n\| 1 \| 日付 = 1 で取得した日報日付 \| AND \|/);
  // the search lines carry the headings above them, and a table row its column names
  assert.ok(s[0].search.some((x) => x.startsWith("4 処理 ＞ ［４］処理内容 ＞ 2）取得処理 2\n") && x.includes("取得条件(WHERE)｜No: 2｜条件: カウンタ = 0")));
  assert.deepEqual(coverageOf(procedure(2), units).map((c) => c.missing), [[]]);
});

test("what is too long for one unit is cut at headings, never inside a step", () => {
  const model = procedure(12);
  const { units } = run(model, { maxChars: 900, targetChars: 500 });
  const s = units.filter((u) => u.type === "section");
  assert.ok(s.length >= 4);
  for (const u of s) {
    assert.ok(u.body.length <= 900, `${u.id} is ${u.body.length} long`);
    assert.equal((u.body.match(/###? \d+）取得処理/g) || []).length, (u.body.match(/\| 2 \| カウンタ = 0 \|/g) || []).length);   // each step with its table
    assert.match(u.title, /^［４］処理内容（\d+\/\d+）$/);
  }
  assert.deepEqual(coverageOf(model, units, { maxChars: 900, targetChars: 500 }).map((c) => c.missing), [[]]);
});

test("a long table is a unit of its own, cut between rows with the header again", () => {
  const cells = [[1, 1, "［２］項目一覧"], [2, 2, "項目ID", { box: true }], [2, 3, "名称", { box: true }]];
  for (let r = 3; r <= 62; r++) cells.push([r, 2, `ITEM_${String(r - 2).padStart(3, "0")}`, { box: true }], [r, 3, `項目の名称その ${r - 2}`, { box: true }]);
  const { units } = run(book(sheet("項目", cells)), { maxChars: 1000 });
  const t = units.filter((u) => u.type === "table");
  assert.ok(t.length >= 2);
  assert.equal(t.reduce((n, u) => n + u.meta.rows, 0), 60);
  for (const u of t) { assert.match(u.body, /\| 項目ID \| 名称 \|\n\|---\|---\|/); assert.ok(u.body.length <= 1000); }
  assert.match(t[0].title, /^［２］項目一覧（1\/\d）$/);
  assert.ok(Math.abs(t[0].meta.rows - t[t.length - 1].meta.rows) <= 3);           // about equally long
});

test("what is struck through or hidden is left out, unless asked for", () => {
  const cells = [
    [1, 1, "１．概要"], [2, 2, "旧仕様の説明です、これは削除されました。", { css: { textDecoration: "line-through" } }],
    [3, 2, "x", { richText: [{ text: "上限は ", css: {} }, { text: "100", css: { textDecoration: "line-through" } }, { text: "200 件です。", css: {} }] }],
    [4, 2, "隠した行の内容です。"],
  ];
  const model = () => book(sheet("概要", cells, { rows: [null, null, null, { hidden: true }] }), sheet("隠しシート", [[1, 1, "見せない内容です。"]], { state: "hidden" }));
  const { units, report } = run(model());
  const text = unitsToMarkdown(units);
  assert.match(text, /上限は 200 件です。/);
  assert.doesNotMatch(text, /旧仕様|100|隠した行|見せない/);
  assert.equal(report.sheets[0].struck, 2);
  assert.equal(report.sheets[1].skipped, "sheet is hidden");
  const all = unitsToMarkdown(run(model(), { includeStruck: true, includeHidden: true }).units);
  assert.match(all, /旧仕様の説明です/); assert.match(all, /隠した行の内容です/); assert.match(all, /見せない内容です/);
});

test("a heading with empty rows under it says that something was not taken over", () => {
  const { units, report } = run(book(sheet("処理", [[1, 1, "［３］処理フロー"], [40, 1, "［４］処理内容"], [41, 2, "初期処理を行います。"]])));
  assert.deepEqual(report.sheets[0].emptyHeadings, [{ title: "［３］処理フロー", row: 1, emptyRows: 38 }]);
  assert.match(unitsToMarkdown(units), /［３］処理フロー\n\n（この見出しの下 38 行には文字がありません。/);
});

// a flowchart: shapes by their kind, connectors glued to them, one line only placed next to its shapes
const flow = () => book(sheet("処理フロー", [[1, 1, "［３］処理フロー"]], { images: [
  shape("s1", 100, 40, 100, 30, "開始", "flowChartTerminator"),
  shape("s2", 100, 110, 100, 40, "日報日付を取得", "flowChartProcess"),
  shape("s3", 100, 190, 100, 50, "修正モード？", "flowChartDecision"),
  shape("s4", 280, 195, 110, 40, "差分を算出", "flowChartPredefinedProcess"),
  shape("s5", 100, 290, 100, 40, "日報トラン", "flowChartMagneticDisk"),
  line("c1", 150, 70, 150, 110, { start: { imageId: "s1", site: "connection-2" }, end: { imageId: "s2", site: "connection-0" } }),
  line("c2", 150, 150, 150, 190, { start: { imageId: "s2", site: "connection-2" }, end: { imageId: "s3", site: "connection-0" } }),
  line("c3", 200, 215, 280, 215, { start: { imageId: "s3", site: "connection-3" }, end: { imageId: "s4", site: "connection-1" } }),
  line("c4", 150, 242, 150, 288, undefined),                                   // not glued: found by where its ends are
  label("t1", 225, 196, "Yes"), label("t2", 156, 258, "No"),
  shape("far", 700, 600, 80, 30, "凡例", "rect"),
] }));

test("a flowchart becomes Mermaid: the kind of each shape, the direction and the label of each line", () => {
  const { units, report } = run(flow());
  const d = units.find((u) => u.type === "diagram");
  assert.match(d.body, /```mermaid\nflowchart TD\n  n1\(\["開始"\]\)\n  n2\["日報日付を取得"\]\n  n3\{"修正モード？"\}\n  n4\[\["差分を算出"\]\]\n  n5\[\("日報トラン"\)\]\n  n1 --> n2\n  n2 --> n3\n  n3 -->\|"Yes"\| n4\n  n3 -->\|"No"\| n5\n```/);
  assert.match(d.body, /注: 接続 1 本は線の端の位置から推定しました。/);
  assert.deepEqual(d.path, ["［３］処理フロー"]);
  assert.ok(d.search.includes("図 1｜修正モード？ から 差分を算出 へ（Yes）"));
  assert.deepEqual(d.anchor.objects.slice(0, 5), ["s1", "s2", "s3", "s4", "s5"]);
  assert.equal(report.sheets[0].looseLines, 0);
  assert.deepEqual(report.sheets[0].emptyHeadings, []);                      // the heading holds the figure
  assert.match(body(units, "shape-text"), /- 凡例/);                          // a shape that belongs to no diagram is still read
});

test("a line that ends nowhere is counted, not guessed", () => {
  const model = flow();
  model.sheets[0].images.push(line("c9", 500, 40, 560, 40, undefined));
  assert.equal(run(model).report.sheets[0].looseLines, 1);
});

test("a box drawn around others becomes a subgraph, a text next to a picture its name", () => {
  const model = book(sheet("構成", [], { images: [
    shape("ap", 40, 40, 300, 160, "APサーバ", "rect"),
    shape("b1", 60, 90, 100, 40, "バッチ", "roundRect"),
    shape("b2", 200, 90, 100, 40, "API", "roundRect"),
    shape("db", 420, 90, 90, 50, "DB", "can"),
    { id: "pic", name: "図 7", tl: at(420, 220), ext: { width: 60, height: 60 }, assetId: "img_1" },
    label("cap", 425, 284, "POS端末"),
    line("e1", 160, 110, 200, 110, { start: { imageId: "b1" }, end: { imageId: "b2" } }, { lineStartArrow: true, type: "doubleArrow" }),
    line("e2", 300, 112, 420, 114, { start: { imageId: "b2" }, end: { imageId: "db" } }),
    line("e3", 450, 220, 462, 142, { start: { imageId: "pic" } }),
  ] }));
  const d = run(model).units.find((u) => u.type === "diagram");
  assert.match(d.body, /  subgraph n1\["APサーバ"\]\n    n2\("バッチ"\)\n    n3\("API"\)\n  end\n  n4\[\("DB"\)\]\n  n5\["POS端末"\]\n  n2 <--> n3\n  n3 --> n4\n  n5 --> n4/);
  assert.ok(d.search.includes("図 1｜APサーバ の中: バッチ、API"));
  assert.ok(d.search.includes("図 1｜バッチ と API は双方向"));
  assert.equal(d.meta.unread_pictures, undefined);
});

test("a picture nothing names is listed as not read", () => {
  const { units } = run(book(sheet("画面", [[1, 1, "画面イメージ"]], { images: [{ id: "p1", name: "図 1", tl: at(40, 60), ext: { width: 300, height: 200 }, assetId: "img_9" }] })));
  const img = units.find((u) => u.type === "image");
  assert.equal(img.meta.needs_vision, true);
  assert.deepEqual(img.search, []);
  assert.equal(img.anchor.asset, "img_9");
  assert.doesNotMatch(unitsToMarkdown(units), /図 1/);
});

test("ids are unique and every unit says where it is from", () => {
  for (const model of [definition(), procedure(12), flow()]) {
    const { units } = run(model, { maxChars: 900 });
    assert.equal(new Set(units.map((u) => u.id)).size, units.length);
    for (const u of units) {
      assert.ok(u.body.startsWith("設計書"), u.id);
      if (u.type !== "document") assert.match(u.anchor.range, /^[A-Z]+\d+:[A-Z]+\d+$/);
    }
  }
});

test("independent long sentences and within-cell line breaks are not joined by width", () => {
  const first = "First independent sentence ".repeat(8);
  const second = "Second independent sentence ".repeat(8);
  const model = book(sheet("Text", [[1, 1, first], [2, 1, second], [3, 1, "Inside\na cell"]]));
  assert.match(unitsToMarkdown(run(model).units), new RegExp(`${first.trim()}\n${second.trim()}\nInside\na cell`));
  assert.match(unitsToMarkdown(run(procedure(), { joinWrappedLines: true }).units), /修正バックアップテーブル/);
});

test("strikethrough covers shared style zero, ranges, overrides and mixed rich text", () => {
  const s = sheet("Styles", [[1, 1, "shared-deleted"], [2, 1, "range-deleted"], [3, 1, "overridden-live", { css: { textDecoration: "none" } }],
    [4, 1, "underlined-live", { css: { textDecoration: "underline double" } }], [5, 1, "both-deleted", { css: { textDecoration: "underline line-through" } }],
    [6, 1, "mixed", { richText: [{ text: "removed", css: { textDecoration: "underline line-through" } }, { text: "retained", css: { textDecoration: "underline" } }] }]],
  { styleTable: { 0: { css: { textDecoration: "line-through" } } }, styleRanges: [{ top: 2, bottom: 3, left: 1, right: 1, styleId: 0 }] });
  s.cells["1:1"].styleId = 0;
  const { units, report } = run(book(s));
  const text = unitsToMarkdown(units);
  assert.doesNotMatch(text, /shared-deleted|range-deleted|both-deleted|removed/);
  for (const word of ["overridden-live", "underlined-live", "retained"]) assert.ok(text.includes(word));
  assert.equal(report.sheets[0].struck, 4);
});

test("Excel overlay text becomes the decision's label, preserving the diamond", () => {
  const images = [shape("diamond", 20, 20, 100, 60, "", "flowDecision"),
    shape("text", 20, 20, 100, 60, "判定？", "rect", { fillColor: "none", outlineColor: "none" }),
    shape("end", 20, 160, 100, 30, "終了", "flowTerminator"),
    line("edge", 70, 80, 70, 160, { start: { imageId: "diamond" }, end: { imageId: "end" } })];
  const d = run(book(sheet("Flow", [], { images }))).units.find((u) => u.type === "diagram");
  assert.match(d.body, /n1\{"判定？"\}/);
  assert.equal(d.meta.nodes, 2);
  assert.equal(d.meta.edges, 1);
});

test("connector fragments form one directed edge and retain every source line id", () => {
  const images = [shape("a", 0, 0, 40, 40, "A", "rect"), shape("b", 120, 100, 40, 40, "B", "rect"),
    line("l1", 40, 20, 80, 20, { start: { imageId: "a" } }, { lineEndArrow: false }),
    line("l2", 80, 20, 80, 120, { start: { imageId: "l1", site: "connection-1" } }, { lineEndArrow: false }),
    line("l3", 80, 120, 120, 120, { start: { imageId: "l2", site: "connection-1" }, end: { imageId: "b" } })];
  const s = sheet("Chain", [], { images });
  const drawn = diagramsOf(s);
  assert.equal(drawn.looseLines, 0);
  assert.equal(drawn.diagrams.length, 1);
  assert.equal(drawn.diagrams[0].edges.length, 1);
  assert.equal(drawn.diagrams[0].edges[0].a.id, "a");
  assert.equal(drawn.diagrams[0].edges[0].b.id, "b");
  assert.equal(drawn.diagrams[0].edges[0].kind, "to");
  assert.deepEqual(drawn.diagrams[0].edges[0].objectIds, ["l1", "l2", "l3"]);
});

test("a line crossing another is not a junction; equidistant nodes remain unresolved", () => {
  const images = [shape("a", 0, 0, 40, 40, "A", "rect"), shape("b", 160, 0, 40, 40, "B", "rect"),
    line("good", 40, 20, 160, 20, { start: { imageId: "a" }, end: { imageId: "b" } }),
    line("crossing", 100, -40, 100, 80)];
  assert.deepEqual(diagramsOf(sheet("Cross", [], { images })).looseLineIds, ["crossing"]);
  const ambiguous = [shape("a", 0, 0, 40, 40, "A", "rect"), shape("b", 60, 0, 40, 40, "B", "rect"),
    shape("c", 30, 100, 40, 40, "C", "rect"), line("tie", 50, 20, 50, 100, { end: { imageId: "c" } })];
  assert.equal(diagramsOf(sheet("Tie", [], { images: ambiguous })).looseLines, 1);
});

test("block arrows are nodes, hidden objects stay out, fractional anchors stay finite", () => {
  const s = sheet("Arrows", [], { images: [shape("block", 10, 10, 80, 30, "Next", "rightArrow", { type: "rightArrow" }),
    { ...shape("secret", 10, 80, 80, 30, "Hidden", "rect"), hidden: true },
    { id: "fraction", tl: { col: 1.5, row: 2.5 }, br: { col: 3.5, row: 4.5 }, assetId: "a" }] });
  assert.equal(diagramsOf(s).lines, 0);
  assert.equal(objectsOf(s).list.length, 2);
  assert.deepEqual(objectsOf(s).list.find((n) => n.id === "fraction"), { id: "fraction", name: "", x: 30, y: 50, w: 40, h: 40, shape: null, picture: "a", group: "" });
  assert.doesNotMatch(unitsToMarkdown(run(book(s)).units), /Hidden/);
});

test("unresolved connections are visible in both output formats", () => {
  const model = flow();
  model.sheets[0].images.push(line("unresolved", 500, 40, 560, 40));
  for (const language of ["ja", "zh", "en"]) {
    const result = createRagExport(model, { language });
    assert.equal(result.summary.lines, 1);
    assert.match(result.files[0].content, /"unresolved_lines"/);
    assert.ok(result.files[1].content.includes(ragMessage(language, "unresolved")));
    assert.match(result.files[1].content, /unresolved/);
  }
});

test("one and batch exports use the same ZIP format without mutating workbooks", async () => {
  const model = flow(), snapshot = structuredClone(model);
  const { buffer, reports } = await createRagArchive([{ model, baseName: "Design.html" }, { model, baseName: "design.xls" }]);
  const zip = await JSZip.loadAsync(buffer);
  assert.deepEqual(Object.keys(zip.files), ["Design.units.jsonl", "Design.units.md", "design (2).units.jsonl", "design (2).units.md"]);
  const units = (await zip.file("Design.units.jsonl").async("string")).trim().split("\n").map(JSON.parse);
  assert.equal(units.length, reports[0].summary.units);
  assert.equal(reports[0].summary.cells, 0);
  assert.deepEqual(model, snapshot);
  assert.equal(ragBaseName("/some/path/report.rag.zip"), "report");
  await assert.rejects(createRagArchive([{ model }], { signal: AbortSignal.abort() }), { name: "AbortError" });
});

test("RAG dialogs open in the interface language unless a choice was made under it", () => {
  assert.equal(ragPreferredLanguage(null, "ja"), "ja");
  assert.equal(ragPreferredLanguage(null, "en"), "en");
  assert.equal(ragPreferredLanguage(null, "zh-CN"), "zh");
  assert.equal(ragPreferredLanguage(null, ""), "ja");
  // A bare language saved before this rule (or taken from the browser) no longer wins.
  assert.equal(ragPreferredLanguage("zh", "ja"), "ja");
  assert.equal(ragPreferredLanguage("{broken", "en"), "en");
  // A choice made in a dialog holds while the interface language stays the same...
  assert.equal(ragPreferredLanguage(ragLanguagePreference("en", "ja"), "ja"), "en");
  assert.equal(ragPreferredLanguage(ragLanguagePreference("zh", "zh-CN"), "zh-CN"), "zh");
  // ...and gives way when the interface language changes.
  assert.equal(ragPreferredLanguage(ragLanguagePreference("en", "ja"), "zh-CN"), "zh");
  assert.equal(ragPreferredLanguage(JSON.stringify({ language: "fr", ui: "ja" }), "ja"), "ja");
});
