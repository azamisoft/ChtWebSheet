// node --test scripts/rag-diff.test.mjs
// Keys of units, the comparison of two exports, and the comparison of two commits of a file in a git folder.
import { test, after } from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { exportUnits, assignUnitKeys } from "../src/rag-export/units.js";
import { compareUnits } from "../src/rag-export/compare.js";
import { diffRevisions, unitsAt, commitOf, exporterId, kindOf } from "./rag-diff.mjs";

const SIDE = { style: "solid", width: 1 };
const BOX = { left: SIDE, right: SIDE, top: SIDE, bottom: SIDE };
function sheet(name, cells) {
  const map = {};
  for (const [row, col, raw, o = {}] of cells) map[`${row}:${col}`] = { row, col, raw, ...(o.box ? { borders: BOX } : {}), ...(o.css ? { css: o.css } : {}) };
  return { name, state: "visible", rowCount: 300, colCount: 40, cells: map, merges: [], rows: [], columns: [], images: [], defaultColumnWidth: 20, defaultRowHeight: 20 };
}
const book = (...sheets) => ({ version: 8, sourceName: "設計書.html", sheets });
const head = { box: true, css: { backgroundColor: "#DDEBF7", fontWeight: "700" } };
const table = (top, rows) => rows.flatMap((r, i) => r.map((v, j) => [top + i, 1 + j, v, i === 0 ? head : { box: true }]));
const long = (s) => s.repeat(12);
const overview = () => sheet("概要", [[1, 1, "1. 目的"], [2, 1, "お絵かきツールの設計を示す。"], [4, 1, "2. 範囲"], [5, 1, "画面と描画処理を対象とする。"]]);
const items = (...more) => sheet("項目", [[1, 1, "3. 項目一覧"], [2, 1, "画面の入力項目を示す。"],
  ...table(4, [["項目", "型", "説明"], ["太さ", "数値", long("線の太さを指定する。")], ["色", "文字列", long("線の色を指定する。")], ...more])]);
const appendix = () => sheet("付録", [[1, 1, "付録"], [2, 1, "用語の一覧。"]]);
const history = () => sheet("改訂履歴", [[1, 1, "改訂履歴"], [2, 1, "初版"]]);
// The first version, and the second: a sheet put in front, a row added to the table, the appendix taken out.
const first = () => book(overview(), items(), appendix());
const second = () => book(history(), overview(), items(["消しゴム", "真偽", long("消しゴムに切り替える。")]));
const units = (model) => exportUnits(model, { doc: "設計書" }).units;
const KEY = { overview: "概要 ＞ section ＞ 概要", items: "項目 ＞ 3. 項目一覧 ＞ section ＞ 3. 項目一覧", appendix: "付録 ＞ section ＞ 付録", history: "改訂履歴 ＞ section ＞ 改訂履歴" };

test("a unit's key is made of its names and stays when a sheet is put before it", () => {
  const a = units(first());
  const b = units(second());
  assert.deepEqual(a.map((u) => u.key), ["document", KEY.overview, KEY.items, KEY.appendix]);
  assert.deepEqual(b.map((u) => u.key), ["document", KEY.history, KEY.overview, KEY.items]);
  assert.deepEqual(a.map((u) => u.id), ["設計書#0:document:1", "設計書#1:section:1", "設計書#2:section:1", "設計書#3:section:1"]);
  assert.equal(b.find((u) => u.key === KEY.overview).id, "設計書#2:section:1");   // the id moved, the key did not
  for (const u of a) assert.deepEqual(Object.keys(u).slice(0, 2), ["id", "key"]);
});

test("units with the same names are told apart by their order, and a key given again is the same", () => {
  const unit = (title, more = {}) => ({ id: "x", type: "table", doc: "d", sheet: "S", path: ["1. A", " 1.1  B "], title, body: "", search: [], anchor: {}, meta: {}, ...more });
  const list = assignUnitKeys([unit("表"), unit("表"), unit("別"), unit("表"), unit("文書", { type: "document", sheet: "", path: [] })]);
  assert.deepEqual(list.map((u) => u.key), ["S ＞ 1. A ＞ 1.1 B ＞ table ＞ 表", "S ＞ 1. A ＞ 1.1 B ＞ table ＞ 表 #2", "S ＞ 1. A ＞ 1.1 B ＞ table ＞ 別", "S ＞ 1. A ＞ 1.1 B ＞ table ＞ 表 #3", "document"]);
  assert.deepEqual(assignUnitKeys(list.map((u) => ({ ...u, key: "stale" }))).map((u) => u.key), list.map((u) => u.key));
});

test("two exports are compared unit by unit", () => {
  const a = units(first());
  const b = units(second());
  const changes = compareUnits(a, b);
  assert.deepEqual(changes.added.map((u) => u.key), [KEY.history]);
  assert.deepEqual(changes.removed.map((u) => u.key), [KEY.appendix]);
  assert.deepEqual(changes.modified.map((c) => [c.key, c.changed]), [["document", ["body", "search"]], [KEY.items, ["body", "search"]]]);
  assert.ok(changes.modified[1].after.body.includes("消しゴム") && !changes.modified[1].before.body.includes("消しゴム"));
  // The overview says the same and stands one sheet further on: its numbers moved, the unit did not change.
  const [was, is] = [a, b].map((list) => list.find((u) => u.key === KEY.overview));
  assert.deepEqual([was.id, is.id, was.anchor.sheet_index, is.anchor.sheet_index], ["設計書#1:section:1", "設計書#2:section:1", 0, 1]);
  assert.deepEqual([changes.relocated, changes.unchanged], [[], 1]);
  // The same text three rows further down is the same unit at another place: nothing to index again.
  const moved = a.map((u) => (u.key === KEY.items ? { ...u, anchor: { ...u.anchor, rows: [4, 9], range: "A4:C9" } } : u));
  const lower = compareUnits(a, moved);
  assert.deepEqual([lower.added, lower.removed, lower.modified, lower.unchanged], [[], [], [], 3]);
  assert.deepEqual(lower.relocated.map((c) => [c.key, c.before.anchor.range, c.after.anchor.range]), [[KEY.items, "A1:C6", "A4:C9"]]);
  const noted = compareUnits(a, a.map((u) => (u.key === KEY.items ? { ...u, meta: { ...u.meta, revisions: 2 } } : u)));
  assert.deepEqual([noted.relocated.map((c) => c.key), noted.unchanged], [[KEY.items], 3]);
  assert.deepEqual(compareUnits(b, units(second())), { added: [], removed: [], modified: [], relocated: [], unchanged: 4 });
  assert.deepEqual(compareUnits([], a).added.map((u) => u.key), a.map((u) => u.key));
  assert.deepEqual(compareUnits(a, []).removed.map((u) => u.key), a.map((u) => u.key));
});

test("an export written before units had keys is compared the same way, and one key twice is refused", () => {
  const bare = (list) => list.map(({ key, ...unit }) => unit);
  const changes = compareUnits(bare(units(first())), units(second()));
  assert.deepEqual([changes.added.length, changes.removed.length, changes.modified.length, changes.relocated.length, changes.unchanged], [1, 1, 2, 0, 1]);
  const twice = units(first());
  twice[2] = { ...twice[2], key: twice[1].key };
  assert.throws(() => compareUnits(twice, twice), /two units have the key/);
});

// ---------------------------------------------------------------- two commits of a file

const repo = fs.mkdtempSync(path.join(os.tmpdir(), "rag-diff-test-"));
after(() => fs.rmSync(repo, { recursive: true, force: true }));
const FILE = "設計/設計書.html";
const git = (...args) => execFileSync("git", ["-C", repo, "-c", "user.name=Test", "-c", "user.email=test@example.invalid", "-c", "commit.gpgsign=false", ...args], { encoding: "utf8" });
const html = (model) => `<!-- edit <script id="websheet-model" type="application/json"> only --><html><body>\n<script id="websheet-model" type="application/json">${JSON.stringify(model)}</script></body></html>\n`;
function commit(model, message) {
  fs.mkdirSync(path.join(repo, path.dirname(FILE)), { recursive: true });
  fs.writeFileSync(path.join(repo, FILE), html(model));
  git("add", "-A");
  git("commit", "-q", "-m", message);
  return git("rev-parse", "HEAD").trim();
}
git("init", "-q");
fs.writeFileSync(path.join(repo, "README.md"), "knowledge\n");
git("add", "-A");
git("commit", "-q", "-m", "empty");
const c0 = git("rev-parse", "HEAD").trim();
const c1 = commit(first(), "first version");
const c2 = commit(second(), "second version");

test("two commits of a design book are compared as units read from git", () => {
  const result = diffRevisions({ repo, file: FILE, from: c1, to: c2 });
  assert.deepEqual(result.summary, { added: 1, removed: 1, modified: 2, relocated: 0, unchanged: 1 });
  assert.deepEqual([result.from, result.to, result.file, result.doc, result.language, result.uncommitted], [c1, c2, FILE, "設計書", "ja", false]);
  assert.deepEqual(result.added.map((u) => u.key), [KEY.history]);
  assert.deepEqual(result.removed.map((u) => u.key), [KEY.appendix]);
  assert.match(result.exporter, /^[0-9a-f]{64}$/);
  assert.equal(result.exporter, exporterId());
  // The units are the lines the export writes for that version.
  assert.deepEqual(unitsAt({ repo, file: FILE, commit: c2 }).map((u) => u.key), ["document", KEY.history, KEY.overview, KEY.items]);
  assert.equal(commitOf(repo, "HEAD"), c2);
  assert.equal(commitOf(repo, "HEAD~1"), c1);
});

test("a book that is not indexed yet, or was not in the older commit, is added whole; one that is gone is removed whole", () => {
  for (const from of [null, c0]) {
    const result = diffRevisions({ repo, file: FILE, from, to: c1 });
    assert.deepEqual(result.summary, { added: 4, removed: 0, modified: 0, relocated: 0, unchanged: 0 });
    assert.equal(result.from, from);
  }
  assert.deepEqual(diffRevisions({ repo, file: FILE, from: c2, to: c0 }).summary, { added: 0, removed: 4, modified: 0, relocated: 0, unchanged: 0 });
  assert.deepEqual(diffRevisions({ repo, file: FILE, from: c2, to: c2 }).summary, { added: 0, removed: 0, modified: 0, relocated: 0, unchanged: 4 });
  assert.throws(() => diffRevisions({ repo, file: "設計/ない.html", from: c1, to: c2 }), /is in neither commit/);
  assert.throws(() => diffRevisions({ repo, file: FILE, from: "no-such-rev", to: c2 }), /no-such-rev is not a commit/);
});

test("what is not committed is not part of a version", () => {
  const committed = diffRevisions({ repo, file: FILE, from: c1 });           // --to is HEAD
  assert.deepEqual([committed.to, committed.summary.added], [c2, 1]);
  fs.writeFileSync(path.join(repo, FILE), html(book(overview())));
  try {
    const result = diffRevisions({ repo, file: FILE, from: c1 });
    assert.equal(result.uncommitted, true);
    assert.deepEqual({ ...result, uncommitted: false }, committed);
    const script = path.join(path.dirname(fileURLToPath(import.meta.url)), "rag-diff.mjs");
    const printed = spawnSync(process.execPath, [script, "--repo", repo, "--file", FILE, "--from", c1], { encoding: "utf8" }).stdout.trim().split("\n");
    assert.equal(printed.at(-1), `note: ${FILE} has changes that are not committed; they are not part of this comparison`);
    assert.equal(printed[1], "added 1, removed 1, modified 2, relocated 0, unchanged 1");
  } finally { git("checkout", "-q", "--", FILE); }
  assert.equal(diffRevisions({ repo, file: FILE, from: c1 }).uncommitted, false);
});

test("the command prints the changes, or all of them as JSON", () => {
  const script = path.join(path.dirname(fileURLToPath(import.meta.url)), "rag-diff.mjs");
  const run = (...args) => spawnSync(process.execPath, [script, ...args], { encoding: "utf8" });
  const text = run("--repo", repo, "--file", FILE, "--from", c1, "--to", c2);
  assert.equal(text.status, 0, text.stderr);
  assert.deepEqual(text.stdout.trim().split("\n"), [
    `${FILE}  ${c1.slice(0, 7)} -> ${c2.slice(0, 7)}  exporter ${exporterId().slice(0, 12)}`,
    "added 1, removed 1, modified 2, relocated 0, unchanged 1",
    `+ ${KEY.history}`, `- ${KEY.appendix}`, "~ document  (body, search)", `~ ${KEY.items}  (body, search)`]);
  const json = run("--repo", repo, "--file", FILE, "--from", c1, "--to", c2, "--json");
  assert.deepEqual(JSON.parse(json.stdout), JSON.parse(JSON.stringify(diffRevisions({ repo, file: FILE, from: c1, to: c2 }))));
  const whole = run("--repo", repo, "--file", FILE).stdout.trim().split("\n");
  assert.equal(whole[0], `${FILE}  (not indexed) -> ${c2.slice(0, 7)}  exporter ${exporterId().slice(0, 12)}`);
  assert.equal(whole[1], "added 4, removed 0, modified 0, relocated 0, unchanged 0");
  assert.ok(!whole.some((line) => line.startsWith("note:")));
  const bad = run("--repo", repo, "--file", FILE, "--from", "no-such-rev");
  assert.equal(bad.status, 1);
  assert.match(bad.stderr, /no-such-rev is not a commit/);
  const short = run("--repo", repo);
  assert.equal(short.status, 1);
  assert.match(short.stderr, /^usage: rag-diff\.mjs /);
  const odd = run("--repo", repo, "--file", FILE, "--what");
  assert.equal(odd.status, 1);
  assert.match(odd.stderr, /unknown argument --what/);
});

// ---------------------------------------------------------------- a ChtWebDoc document

// Its units are made by ChtWebDoc's own export, in the folder beside this one; without that folder there is
// nothing to test here.
const cwdHome = process.env.CHTWEBDOC_HOME || path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "..", "ChtWebDoc");
const hasCwd = fs.existsSync(path.join(cwdHome, "scripts", "rag-units.mjs"));
const para = (text, attrs = {}) => ({ type: "paragraph", attrs, ...(text ? { content: [{ type: "text", text }] } : {}) });
const cells = (type, values) => ({ type: "table_row", content: values.map((v) => ({ type, content: [para(v)] })) });
const cwdDoc = (rows, tail = []) => ({ format: "CWD_JSON", schemaVersion: 1, id: "doc-1", metadata: { title: "本物らしさ", createdAt: "2026-12-26T00:00:00.000Z", updatedAt: "2026-12-26T00:00:00.000Z" },
  sections: [{ id: "s1", content: [para("水彩", { level: 1 }), para("滲みは紙の水分に比例して広がる。"),
    para("定数", { level: 2 }), { type: "table", content: [cells("table_header", ["定数", "値"]), ...rows.map((r) => cells("table_cell", r))] }, ...tail] }] });
const DOC = "設計/本物らしさ.html";
const cwdHtml = (model) => `<!doctype html>\n<html lang="ja" data-cwd-format="CWD_HTML" data-cwd-schema-version="1"><head><meta charset="utf-8"><meta name="cwd:format" content="CWD_HTML"><title>t</title></head><body><script id="webdoc-model" type="application/json">${JSON.stringify(model).replace(/</g, "\\u003c")}</script></body></html>\n`;

test("a file is told a ChtWebDoc document by what it holds", () => {
  assert.equal(kindOf("a.html", cwdHtml({})), "cwd");
  assert.equal(kindOf("a.html", html(first())), "cws");
  assert.equal(kindOf("a.cwd.json", "{}"), "cwd");
});

test("two commits of a ChtWebDoc document are compared as the units of its own export", { skip: hasCwd ? false : "ChtWebDoc is not beside this folder" }, () => {
  // The model is whatever ChtWebDoc itself writes: take an empty document from it and put the content in.
  const made = JSON.parse(execFileSync(process.execPath, ["--input-type=module", "-e",
    `import {createDocument} from ${JSON.stringify(path.join(cwdHome, "src", "model.js"))}; process.stdout.write(JSON.stringify(createDocument("本物らしさ")));`], { encoding: "utf8" }));
  const write = (rows, tail, message) => {
    const model = structuredClone(made);
    model.sections[0].content = cwdDoc(rows, tail).sections[0].content;
    fs.writeFileSync(path.join(repo, DOC), cwdHtml(model));
    git("add", "-A"); git("commit", "-q", "-m", message);
    return git("rev-parse", "HEAD").trim();
  };
  const d1 = write([["BLEED_RATE", "0.35"], ["DRY_TIME", "12 s"]], [], "a document");
  const d2 = write([["EDGE_DARKEN", "0.2"], ["BLEED_RATE", "0.40"], ["DRY_TIME", "12 s"]], [para("確かめ方", { level: 2 }), para("参照画像と並べて比べる。")], "a row in front, a value changed, a part added");
  const units = unitsAt({ repo, file: DOC, commit: d1 });
  assert.deepEqual(units.map((u) => u.key), ["document", "セクション 1 ＞ 水彩 ＞ section ＞ 水彩", "セクション 1 ＞ 水彩 ＞ 定数 ＞ table ＞ 表 1 ＞ BLEED_RATE", "セクション 1 ＞ 水彩 ＞ 定数 ＞ table ＞ 表 1 ＞ DRY_TIME"]);
  const result = diffRevisions({ repo, file: DOC, from: d1, to: d2 });
  assert.equal(result.exporter, exporterId("cwd"));
  assert.notEqual(result.exporter, exporterId());
  assert.deepEqual(result.added.map((u) => u.key), ["セクション 1 ＞ 水彩 ＞ 定数 ＞ table ＞ 表 1 ＞ EDGE_DARKEN", "セクション 1 ＞ 水彩 ＞ 確かめ方 ＞ section ＞ 確かめ方"]);
  assert.deepEqual(result.modified.map((c) => c.key), ["document", "セクション 1 ＞ 水彩 ＞ 定数 ＞ table ＞ 表 1 ＞ BLEED_RATE"]);
  // The row that only moved down is the same unit at another place.
  assert.deepEqual(result.relocated.map((c) => c.key), ["セクション 1 ＞ 水彩 ＞ 定数 ＞ table ＞ 表 1 ＞ DRY_TIME"]);
  assert.deepEqual(result.removed, []);
});
