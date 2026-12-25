// node --test scripts/rag-export.test.mjs
// The workbooks here are written by hand in the shape CWS saves (cells by "row:col", merges, images with a shape).
import { test } from "node:test";
import assert from "node:assert/strict";
import { DEFAULTS, modelFromHtml, exportUnits, coverageOf, unitsToMarkdown, formatValue, headingClass, headingNumbers, formOf, namesOf, diagramsOf, objectsOf } from "../src/rag-export/units.js";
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

const note = (id, x, y, w, h, text) => shape(id, x, y, w, h, text, "rect", { fillColor: "none", outlineColor: "none" });
const edgesOf = (drawn) => drawn.diagrams.flatMap((d) => d.edges.map((e) => `${e.a.id}${e.kind === "both" ? "<>" : e.kind === "to" ? ">" : "-"}${e.b.id}${e.label ? `:${e.label}` : ""}`)).sort();

test("arrows that arrive at one point of a box, or leave from one, each end at that box", () => {
  const images = [shape("main", 0, 0, 100, 40, "Main", "rect"), shape("tool", 0, 200, 100, 40, "Tool", "rect"),
    shape("proxy", 300, 100, 120, 40, "Proxy", "rect"), shape("x", 600, 40, 80, 40, "X", "rect"), shape("y", 600, 160, 80, 40, "Y", "rect"),
    line("in1", 90, 20, 320, 120), line("in2", 90, 220, 320, 120),            // both end at one point inside the box
    line("out1", 420, 120, 600, 60), line("out2", 420, 120, 600, 180)];       // both leave from one point on its edge
  const drawn = diagramsOf(sheet("Fan", [], { images }));
  assert.deepEqual(edgesOf(drawn), ["main>proxy", "proxy>x", "proxy>y", "tool>proxy"]);
  assert.equal(drawn.diagrams.length, 1);
  assert.equal(drawn.looseLines, 0);
  assert.ok(drawn.diagrams[0].edges.every((e) => e.guessed && e.objectIds.length === 1));
});

test("pieces of a line that meet in the open space of a box drawn around others are one line", () => {
  const images = [shape("server", 0, 0, 400, 200, "Server", "rect"), shape("a", 20, 80, 60, 40, "A", "rect"), shape("b", 300, 80, 60, 40, "B", "rect"),
    line("p1", 80, 100, 200, 100, undefined, { lineEndArrow: false }), line("p2", 200, 100, 300, 100)];
  const drawn = diagramsOf(sheet("Inside", [], { images }));
  assert.deepEqual(edgesOf(drawn), ["a>b"]);
  assert.deepEqual(drawn.diagrams[0].edges[0].objectIds, ["p1", "p2"]);
  assert.equal(drawn.diagrams[0].parent.get(drawn.diagrams[0].nodes.find((n) => n.id === "a")).id, "server");
});

test("a short text beside a line is its label anywhere along the line, up to the label distance", () => {
  const ends = (from, to) => ({ start: { imageId: from }, end: { imageId: to } });
  const images = [shape("a", 0, 0, 80, 40, "A", "rect"), shape("b", 400, 0, 80, 40, "B", "rect"),
    shape("c", 0, 200, 80, 40, "C", "rect"), shape("d", 400, 200, 80, 40, "D", "rect"),
    shape("e", 0, 400, 80, 40, "E", "rect"), shape("f", 400, 400, 80, 40, "F", "rect"),
    line("ab", 80, 20, 400, 20, ends("a", "b")), line("cd", 80, 220, 400, 220, ends("c", "d")), line("ef", 80, 420, 400, 420, ends("e", "f")),
    note("t1", 100, 30, 60, 14, "送信"),                                       // at the start of its line, far from the middle
    note("t2", 200, 150, 120, 25, "HTTPS / wss"),                              // a row and a half above its line
    note("t3", 150, 426, 200, 20, "『アトリエを作成』クリック"),                  // thirteen full-width characters
    note("far", 200, 300, 60, 14, "注記"),                                      // further than the label distance from every line
    note("long", 90, 226, 300, 14, "この接続は夜間バッチの実行中だけ使われ、日中は閉じています。")];
  const drawn = diagramsOf(sheet("Labels", [], { images }));
  assert.deepEqual(edgesOf(drawn), ["a>b:送信", "c>d:HTTPS / wss", "e>f:『アトリエを作成』クリック"]);
  assert.deepEqual(drawn.texts.map((t) => t.id).sort(), ["far", "long"]);
});

test("a text as near to one line as to another labels neither; of two texts at one line the one at its middle is the label", () => {
  const between = [shape("a", 0, 0, 80, 40, "A", "rect"), shape("b", 400, 0, 80, 40, "B", "rect"),
    shape("c", 0, 80, 80, 40, "C", "rect"), shape("d", 400, 80, 80, 40, "D", "rect"),
    line("ab", 80, 20, 400, 20), line("cd", 80, 100, 400, 100), note("t", 200, 50, 60, 20, "どちら")];
  const tied = diagramsOf(sheet("Between", [], { images: between }));
  assert.deepEqual(edgesOf(tied), ["a>b", "c>d"]);
  assert.deepEqual(tied.texts.map((t) => t.id), ["t"]);
  // "back" belongs to the upward line, but stands as near to the slanted one as "home" does: "home" is at that line's middle
  const images = [shape("h", 0, 0, 100, 40, "Home", "rect"), shape("j", 0, 120, 100, 40, "Join", "rect"), shape("f", 500, 120, 100, 40, "Finish", "rect"),
    line("up", 80, 120, 80, 40), line("slant", 500, 130, 100, 30),
    note("back", 110, 55, 60, 14, "戻る"), note("home", 270, 95, 60, 14, "トップへ")];
  assert.deepEqual(edgesOf(diagramsOf(sheet("Two", [], { images }))), ["f>h:トップへ", "j>h:戻る"]);
});

test("the text left at a decision beside its one unlabelled way out is that way's label", () => {
  const images = (...more) => [shape("q", 0, 100, 200, 80, "条件を満たすか", "flowChartDecision"), shape("n", 300, 120, 100, 40, "エラー", "rect"),
    shape("y", 0, 240, 200, 60, "次の処理", "rect"), line("no", 200, 140, 300, 140), line("yes", 100, 180, 100, 240), ...more];
  // on a grid "はい" was put a column past the decision: 100 px from its own line, 50 px from the other
  const drawn = diagramsOf(sheet("Decision", [], { images: images(note("t1", 210, 118, 60, 14, "いいえ"), note("t2", 200, 190, 60, 40, "はい")) }));
  assert.deepEqual(edgesOf(drawn), ["q>n:いいえ", "q>y:はい"]);
  assert.deepEqual(drawn.texts, []);
  const two = diagramsOf(sheet("Two", [], { images: images(note("t1", 210, 118, 60, 14, "いいえ"), note("t2", 200, 182, 60, 14, "はい"), note("t3", 200, 198, 60, 14, "再試行")) }));
  assert.deepEqual(edgesOf(two), ["q>n:いいえ", "q>y"]);                       // two texts stand there: neither is taken
  const none = diagramsOf(sheet("None", [], { images: images(note("t2", 200, 190, 60, 40, "はい")) }));
  assert.deepEqual(edgesOf(none), ["q>n:はい", "q>y"].sort());                  // nothing says which way is which: the nearest line within reach, as for any text
});

const B = { box: true }, H = { box: true, css: { fontWeight: "700" } }, BOLD = { css: { fontWeight: "700" } };
const grid = (top, head, ...records) => [head, ...records].flatMap((cells, r) => cells.map((text, c) => [top + r, c + 1, text, r ? B : H]));

test("a heading is short, but a list in brackets after it does not make it a sentence", () => {
  const names = "mix・rgba・smooth1d・PreState・preRgba・underlyingPaint・DrawEnv・DrawRange・seg・polyline・ribbon・bristles";
  assert.ok(`5. 色と座標の補助（${names}）`.length > 80);
  assert.equal(headingClass(`5. 色と座標の補助（${names}）`), "dotted");
  assert.equal(headingClass(`5. Helpers (${names})`), "dotted");
  assert.equal(headingClass(`5. ${"色と座標の補助を行う関数の一覧と、その使い方について述べる".repeat(3)}`), null);
  // the long heading holds its table: the table is not put under the heading before it
  const { units } = run(book(sheet("描画", [[1, 1, "4. にじみ"], ...grid(2, ["関数", "役割"], ["bleed", "にじませる"]),
    [5, 1, `5. 色と座標の補助（${names}）`], ...grid(6, ["関数", "役割"], ["mix", "混ぜる"], ["rgba", "色を作る"])])), { inlineTableChars: 10 });
  assert.deepEqual(units.filter((u) => u.type === "table").map((u) => u.path[0]), ["4. にじみ", `5. 色と座標の補助（${names}）`]);
});

test("a bare number is a heading number only where the column holds the number before or after it", () => {
  const counted = run(book(sheet("概要", [[1, 1, "1. システム概要"], [2, 1, "目的を述べる。"],
    [4, 1, "3 つのモード", BOLD], ...grid(5, ["モード", "役割"], ["1台で描く", "1台の端末で描く"])]))).units;
  const text = unitsToMarkdown(counted);
  assert.match(text, /\*\*3 つのモード\*\*\n\n\| モード \| 役割 \|/);                // the caption of its table
  assert.doesNotMatch(text, /#+ 3 つのモード/);
  const numbered = unitsToMarkdown(run(book(sheet("仕様", [[1, 1, "1 概要"], [2, 1, "全体を述べる。"], [4, 1, "2 機能"], [5, 1, "機能を述べる。"],
    [7, 1, "3 画面"], [8, 1, "画面を述べる。"]]))).units);
  for (const title of ["1 概要", "2 機能", "3 画面"]) assert.match(numbered, new RegExp(`#+ ${title}\n`));
  // a chapter that has its sheet to itself: the first line is its title, whatever stands after the number
  const chapter = run(book(sheet("2章", [[1, 1, "2 機能概要"], [2, 1, "機能を述べる。"], [4, 1, "7 画材を使う"], [5, 1, "画材を述べる。"]]))).units;
  assert.match(unitsToMarkdown(chapter), /2章 ＞ 2 機能概要\n/);
  assert.doesNotMatch(unitsToMarkdown(chapter), /#+ 7 画材を使う/);
});

test("the line above a recognized table is its caption; a line that ends what is above is not the caption of the table below", () => {
  const native = sheet("機能", [[1, 1, "1. 概要"], [2, 1, "モードの一覧", BOLD], ...grid(3, ["モード", "役割"], ["solo", "1台で描く"], ["studio", "キャンバス側"]),
    [7, 1, "主な機能", BOLD], ...grid(8, ["機能", "内容"], ["混色", "指で混ぜる"], ["保存", "端末に保存する"]), [11, 1, "※1 保存はブラウザごと"]],
  { tables: [{ name: "Modes", range: { top: 3, left: 1, bottom: 5, right: 2 }, columns: [{ name: "モード" }, { name: "役割" }] },
    { name: "Features", range: { top: 8, left: 1, bottom: 10, right: 2 }, columns: [{ name: "機能" }, { name: "内容" }] }] });
  const text = unitsToMarkdown(run(book(native)).units);
  assert.match(text, /\*\*モードの一覧\*\*\n\n\| モード \| 役割 \|/);
  assert.match(text, /\*\*主な機能\*\*\n\n\| 機能 \| 内容 \|[^]*\| 保存 \| 端末に保存する \|\n\n※1 保存はブラウザごと/);
  // "出典" hangs under the remark below the first table and an empty row parts it from the second: it names neither
  const source = sheet("描画", [[1, 1, "4. にじみ"], ...grid(2, ["関数", "役割"], ["bleed", "にじませる"], ["update", "進める"]),
    [5, 1, "補足: 経路は帯と同じ曲線に沿う。"], [6, 1, "出典: client/render.ts"], ...grid(8, ["関数", "役割"], ["edge", "縁の半径"], ["strip", "縁の帯"]),
    [12, 1, "まとめ"], [14, 1, "一覧（つづき）"], ...grid(16, ["関数", "役割"], ["dry", "乾かす"], ["wet", "濡らす"])]);
  const tables = run(book(source), { inlineTableChars: 10 }).units.filter((u) => u.type === "table");
  assert.deepEqual(tables.map((u) => u.title), ["4. にじみ", "4. にじみ 表 2", "一覧（つづき）"]);       // a caption that stands alone may have an empty row under it
  assert.deepEqual(tables.map((u) => u.anchor.range), ["A2:B4", "A8:B10", "A14:B18"]);
});

test("a table whose first cells alone are set apart has its headings down the side", () => {
  const cover = sheet("表紙", [[2, 1, "設計書"], [4, 1, "システム名", H], [4, 2, "PadDraw", B], [5, 1, "文書名", H], [5, 2, "設計書", B], [6, 1, "版数", H], [6, 2, "0.1", B]]);
  assert.match(unitsToMarkdown(run(book(cover)).units), /\| 項目 \| 内容 \|\n\|---\|---\|\n\| システム名 \| PadDraw \|\n\| 文書名 \| 設計書 \|\n\| 版数 \| 0.1 \|/);
  const usual = sheet("一覧", [...grid(1, ["項目", "内容"], ["版数", "0.1"], ["作成日", "12/22"])]);
  assert.match(unitsToMarkdown(run(book(usual)).units), /\| 項目 \| 内容 \|\n\|---\|---\|\n\| 版数 \| 0.1 \|/);
});

test("a table of items, each cell a named value of its own, has no header; a first row set apart still is one", () => {
  assert.equal(formOf("gray-1 灰色1 #2a2a2a、gray-2 灰色2 #353535"), formOf("white-powder 白粉 #F2EFE6"));
  assert.notEqual(formOf("色 ID / 名称（日）/ HEX"), formOf("gray-1 灰色1 #2a2a2a"));
  assert.equal(formOf("10件"), formOf("項目"));                 // a digit inside a name is part of the name
  assert.equal(namesOf("5 件"), namesOf("6 件"));
  const all = (cells) => cells.map(([row, col, text]) => [row, col, text, B]);          // every cell boxed alike, none bold
  const chart = [[1, 1, "MANGA_COLORS — 各マスの左から「色 ID / 名称 / HEX」", BOLD],
    ...all([[2, 1, "manga-black 黒 #191919、gray-1 灰色1 #2a2a2a"], [2, 2, "gray-2 灰色2 #353535、gray-3 灰色3 #404040"],
      [3, 1, "gray-4 灰色4 #4b4b4b、gray-5 灰色5 #565656"], [3, 2, "gray-6 灰色6 #616161、manga-white 白 #FAFAF8"]])];
  const text = unitsToMarkdown(run(book(sheet("色", chart))).units);
  assert.match(text, /\| 項目 \| 内容 \|\n\|---\|---\|\n\| manga-black 黒 #191919、gray-1 灰色1 #2a2a2a \| gray-2[^\n]*\|\n\| gray-4/);
  // three columns: the columns are named by their letters, and the first row is a record
  const wide = all([[1, 1, "timeout 30"], [1, 2, "retry 3"], [1, 3, "limit 10"], [2, 1, "burst 5"], [2, 2, "depth 8"], [2, 3, "width 12"]]);
  assert.match(unitsToMarkdown(run(book(sheet("設定", wide))).units), /\| A列 \| B列 \| C列 \|\n\|---\|---\|---\|\n\| timeout 30 \| retry 3 \| limit 10 \|\n\| burst 5 /);
  // the same cells under a first row set apart by its fill or its bold: that row is the header
  const headed = unitsToMarkdown(run(book(sheet("設定", [...grid(1, ["timeout 30", "retry 3"], ["burst 5", "depth 8"], ["limit 10", "width 12"])]))).units);
  assert.match(headed, /\| timeout 30 \| retry 3 \|\n\|---\|---\|\n\| burst 5 \| depth 8 \|/);
  // the cells of a row share their name: months over counts, a header and its values
  const months = all([[1, 1, "10 月"], [1, 2, "11 月"], [2, 1, "5 件"], [2, 2, "6 件"], [3, 1, "7 件"], [3, 2, "9 件"]]);
  assert.match(unitsToMarkdown(run(book(sheet("件数", months))).units), /\| 10 月 \| 11 月 \|\n\|---\|---\|\n\| 5 件 \| 6 件 \|/);
  // names over names: nothing says the first row is not a header
  const plain = all([[1, 1, "項目"], [1, 2, "内容"], [2, 1, "版数"], [2, 2, "初版"], [3, 1, "作成者"], [3, 2, "設計担当"]]);
  assert.match(unitsToMarkdown(run(book(sheet("一覧", plain))).units), /\| 項目 \| 内容 \|\n\|---\|---\|\n\| 版数 \| 初版 \|/);
});

test("the lines to index: a paragraph or bullet each under a heading, and the book's contents in a few lines", () => {
  // Measured on a real book in Dify (parent-child, 110 questions): with 700 characters to a line a fact stood in the
  // middle of a line about three other things and was not found; a line each put the questions on sections first
  // more often (0.63 to 0.79). And a line for every sheet in the unit of the contents took the places of other units
  // whenever a question named the book.
  const facts = ["・接続先はページの場所から組み立てる。", "・ペアリングコードは 6 文字で、0・O・1・I は使わない。", "・招待は 10 分で期限切れになる。", "・ツール席は 1 ルームに 1 つである。"]
    .map((text) => text + "補足の説明をここに書く。".repeat(12));
  const cells = [[1, 1, "3. 通信仕様"], ...facts.map((text, i) => [2 + i, 1, text])];
  const section = (opts) => run(book(sheet("通信", cells)), opts).units.find((u) => u.type === "section");
  const lead = "通信 ＞ 3. 通信仕様\n";
  assert.deepEqual(section().search, facts.map((text) => lead + text));                     // each found by itself, under its heading
  assert.equal(DEFAULTS.lineChars, 320);
  assert.deepEqual(section({ lineChars: 700 }).search, [lead + facts.join("\n")]);          // as it was: the four in one line
  assert.equal(section().body, section({ lineChars: 700 }).body);                          // what is handed to the reader does not change
  // short paragraphs still share a line
  const short = run(book(sheet("概要", [[1, 1, "1. 目的"], [2, 1, "設計を示す。"], [3, 1, "対象は画面である。"]]))).units.find((u) => u.type === "section");
  assert.deepEqual(short.search, ["概要 ＞ 1. 目的\n設計を示す。\n対象は画面である。"]);

  // the contents: one line while it is short, each beginning with the book
  const few = run(book(sheet("概要", [[1, 1, "1. 目的"], [2, 1, "設計を示す。"]]), sheet("通信", cells))).units[0];
  assert.equal(few.type, "document");
  assert.deepEqual(few.search, ["設計書 ＞ 概要：1. 目的 ／ 通信：3. 通信仕様"]);
  const many = run(book(...Array.from({ length: 40 }, (_, i) => sheet(`第${i + 1}章 画面と処理の仕様`, [[1, 1, `${i + 1}. 画面と処理の仕様を定める章`], [2, 1, "本文。"]])))).units[0];
  assert.ok(many.search.length >= 2 && many.search.length <= 4, String(many.search.length));   // not a line a sheet
  assert.ok(many.search.every((text) => text.startsWith("設計書 ＞ 第") && text.length <= 720));
  for (let i = 1; i <= 40; i++) assert.equal(many.search.filter((text) => text.includes(`第${i}章 画面と処理の仕様：${i}. 画面と処理の仕様を定める章`)).length, 1, String(i));
});

test("the title of a sheet holds the headings written like it; a number that goes deeper stands under the shorter one", () => {
  assert.deepEqual([headingNumbers("dotted", "8. 描画"), headingNumbers("dotted", "８．１ 概要"), headingNumbers("dotted", "10.2.3 x"), headingNumbers("circled", "③ x"),
    headingNumbers("fullparen", "（12） x"), headingNumbers("angle", "■ x")], [[8], [8, 1], [10, 2, 3], [3], [12], []]);
  // the headings of the sheet as the document unit lists them: two levels, the second indented under the first
  const listed = (cells) => run(book(sheet("章", cells))).units[0].body.split("\n").filter((l) => /^ +- /.test(l)).map((l) => l.replace(/^  /, ""));
  const paths = (cells, opts) => [...new Set(run(book(sheet("章", cells)), opts).units.filter((u) => u.type === "section").map((u) => u.path.join(" ＞ ").replace(/（\d+\/\d+）$/, "")))];
  // a chapter that has the sheet to itself: its sections are numbered from 1 again, in the same column and style
  const chapter = [[1, 1, "8. 描画処理仕様"], [3, 1, "1. ストロークモデル"], [4, 1, "点の列を持つ。"], [6, 1, "2. 紙・下地"], [7, 1, "紙の色を決める。"],
    [9, 1, "9. 油絵"], [10, 1, "厚みを持つ。"]];
  assert.deepEqual(listed(chapter), ["- 8. 描画処理仕様", "  - 1. ストロークモデル", "  - 2. 紙・下地", "  - 9. 油絵"]);
  const units = run(book(sheet("章", chapter))).units;
  assert.deepEqual(units.slice(1).map((u) => u.path.join(" ＞ ")), ["8. 描画処理仕様"]);    // short enough to stay one unit, under the chapter
  assert.match(units[1].body, /#+ 1\. ストロークモデル\n\n点の列を持つ。/);
  assert.match(units[0].search.join("\n"), /章：8\. 描画処理仕様、1\. ストロークモデル、2\. 紙・下地、9\. 油絵/);   // found by its sections too
  // a sheet continued from another: the sections go on from 6
  assert.deepEqual(listed([[1, 1, "9. パレット（続き）"], [3, 1, "6. データ"], [4, 1, "色を持つ。"], [6, 1, "7. 操作"], [7, 1, "足す。"]]),
    ["- 9. パレット（続き）", "  - 6. データ", "  - 7. 操作"]);
  // sections that go on from the first: all of one level, as before
  assert.deepEqual(listed([[1, 1, "1. 概要"], [2, 1, "述べる。"], [4, 1, "2. 構成"], [5, 1, "述べる。"], [7, 1, "3. 運用"], [8, 1, "述べる。"]]), ["- 1. 概要", "- 2. 構成", "- 3. 運用"]);
  // the first heading is not in the first line of the sheet: nothing says it is the title
  assert.deepEqual(listed([[1, 1, "設計メモ"], [3, 1, "8. 描画"], [4, 1, "述べる。"], [6, 1, "1. 点"], [7, 1, "述べる。"]]), ["- 8. 描画", "- 1. 点"]);
  // numbers that go deeper: every heading is a unit of its own here, at its place under the shorter numbers
  const long = "述べる。".repeat(30);
  assert.deepEqual(paths([[1, 1, "1. 概要"], [2, 1, long], [4, 1, "1.1 目的"], [5, 1, long], [7, 1, "1.2 範囲"], [8, 1, long],
    [10, 1, "1.2.1 対象"], [11, 1, long], [13, 1, "2. 構成"], [14, 1, long], [16, 1, "2.1 全体"], [17, 1, long]], { maxChars: 200 }),
    ["1. 概要", "1. 概要 ＞ 1.1 目的", "1. 概要 ＞ 1.2 範囲", "1. 概要 ＞ 1.2 範囲 ＞ 1.2.1 対象", "2. 構成", "2. 構成 ＞ 2.1 全体"]);
});

test("a text that says which line it labels is that line's label while the drawing still fits what it says", () => {
  const ends = (from, to) => ({ start: { imageId: from }, end: { imageId: to } });
  const says = (from, to) => ({ semantic: { version: 1, kind: "flowchart", regionId: `edge-label:${from}>${to}`, role: "edge-label", from, to, source: "cws-agent" } });
  const marked = (id, x, y, text, from, to) => ({ ...note(id, x, y, 40, 14, text), ...says(from, to) });
  // two lines 40 px apart; each text stands nearer to the other line than to its own
  const boxes = [shape("a", 0, 0, 80, 40, "A", "rect"), shape("b", 400, 0, 80, 40, "B", "rect"), shape("c", 0, 60, 80, 40, "C", "rect"), shape("d", 400, 60, 80, 40, "D", "rect"),
    line("ab", 80, 30, 400, 30, ends("a", "b")), line("cd", 80, 70, 400, 70, ends("c", "d"))];
  const byPlace = diagramsOf(sheet("Place", [], { images: [...boxes, note("t1", 200, 52, 40, 14, "承認"), note("t2", 300, 34, 40, 14, "却下")] }));
  assert.deepEqual(edgesOf(byPlace), ["a>b:却下", "c>d:承認"]);                              // read by place alone: each goes to the nearer line
  const drawn = diagramsOf(sheet("Said", [], { images: [...boxes, marked("t1", 200, 52, "承認", "a", "b"), marked("t2", 300, 34, "却下", "c", "d")] }));
  assert.deepEqual(edgesOf(drawn), ["a>b:承認", "c>d:却下"]);
  assert.equal(drawn.texts.length, 0);
  assert.equal(drawn.diagrams.flatMap((d) => d.edges).filter((e) => e.declared).length, 2);
  const said = run(book(sheet("Said", [], { images: [...boxes, marked("t1", 200, 52, "承認", "a", "b"), marked("t2", 300, 34, "却下", "c", "d")] }))).units.filter((u) => u.type === "diagram");
  assert.deepEqual(said.map((u) => u.meta.declared_labels), [1, 1]);
  assert.match(said.map((u) => u.body).join("\n"), /承認/);
  // what a marker says must still be so: a name that is no shape, no line between the two, or a text moved away from its line
  const stale = (image) => edgesOf(diagramsOf(sheet("Stale", [], { images: [...boxes, image] })));
  assert.deepEqual(stale(marked("t", 200, 52, "承認", "a", "gone")), ["a>b", "c>d:承認"]);       // by place: nearer to c>d
  assert.deepEqual(stale(marked("t", 200, 52, "承認", "a", "d")), ["a>b", "c>d:承認"]);
  assert.deepEqual(stale(marked("t", 200, 110, "承認", "a", "b")), ["a>b", "c>d:承認"]);         // 80 px from a>b: moved to the other line
  const twice = [...boxes, shape("a2", 0, 200, 80, 40, "A2", "rect")].map((image) => (image.id === "a2" ? { ...image, name: "a" } : image));
  assert.deepEqual(edgesOf(diagramsOf(sheet("Twice", [], { images: [...twice, marked("t", 200, 52, "承認", "a", "b")] }))), ["a>b", "c>d:承認"]);
  // a line that has its own text keeps it
  const own = boxes.map((image) => (image.id === "ab" ? { ...image, shape: { ...image.shape, text: "自分の文字" } } : image));
  assert.deepEqual(edgesOf(diagramsOf(sheet("Own", [], { images: [...own, marked("t", 200, 40, "承認", "a", "b")] }))), ["a>b:自分の文字", "c>d:承認"]);
});

test("the parts of a long text and of a long table each stand at their own rows", () => {
  const long = (n) => `${n} 番目の説明です。`.repeat(12);
  const lines = Array.from({ length: 12 }, (_, i) => [3 + i * 2, 1, long(i + 1)]);
  const records = Array.from({ length: 12 }, (_, i) => [`item-${i + 1}`, long(i + 1)]);
  const { units } = run(book(sheet("通信", [[1, 1, "3. 通信仕様"], ...lines, [30, 1, "一覧", BOLD], ...grid(31, ["項目", "説明"], ...records)])), { maxChars: 900 });
  const text = units.filter((u) => u.type === "section"), table = units.filter((u) => u.type === "table");
  assert.ok(text.length >= 2 && table.length >= 2);
  const rowsOf = (list) => list.map((u) => u.anchor.rows);
  assert.equal(rowsOf(text)[0][0], 1);                                        // the first part starts at the heading
  assert.equal(rowsOf(table)[0][0], 30);                                      // and the table's at its caption
  for (const list of [rowsOf(text), rowsOf(table)]) for (let i = 1; i < list.length; i++) assert.ok(list[i][0] > list[i - 1][1], JSON.stringify(list));
  assert.equal(rowsOf(table).at(-1)[1], 43);
  for (const part of coverageOf(book(sheet("通信", [[1, 1, "3. 通信仕様"], ...lines, [30, 1, "一覧", BOLD], ...grid(31, ["項目", "説明"], ...records)])), units)) {
    assert.deepEqual(part.missing, []); assert.equal(part.elsewhere, 0);
  }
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
