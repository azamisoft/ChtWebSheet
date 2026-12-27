// node --test scripts/rag-sync.test.mjs
// The plan of what to change in an index, and a book brought into a stand-in for Dify from a git folder.
// The stand-in answers as Dify 1.21.0 was seen to: it keeps a chunk's text as given, makes the child chunks of a new
// chunk by cutting its text at the document's line mark, keeps them when the text is replaced, ignores keywords,
// and refuses a change while it says it is indexing.
import { test, after } from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawn } from "node:child_process";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { exportUnits } from "../src/rag-export/units.js";
import { compareUnits } from "../src/rag-export/compare.js";
import { linesOf, planLines, planSync } from "../src/rag-export/sync-plan.js";
import { exporterId } from "./rag-diff.mjs";
import { cardOf, projectOf, sameCard, titleOf } from "../src/rag-export/book-card.js";
import { CARD_FIELDS, DifyIndex, LINE_MARK, UNIT_MARK, VERSION_FIELDS } from "./rag-sync-dify.mjs";
import { syncBook, report, REPLACE_ABOVE } from "./rag-sync.mjs";

// ---------------------------------------------------------------- the plan

const unit = (key, body, search) => ({ key, body, search });
const record = (id, text, lines) => ({ id, text, lines: lines.map((line, i) => ({ id: `${id}.${i}`, text: line })) });

test("the lines of a unit are indexed without the spaces at their ends, and none empty", () => {
  assert.deepEqual(linesOf(unit("k", "b", [" a ", "", "  ", "b\n"])), ["a", "b"]);
  assert.deepEqual(linesOf({ key: "k", body: "b" }), []);
});

test("lines are compared as they are, each as often as it is wanted", () => {
  const have = [{ id: 1, text: "a" }, { id: 2, text: "b" }, { id: 3, text: "a" }, { id: 4, text: "a" }];
  assert.deepEqual(planLines(["a", "c", "a"], have), { add: ["c"], remove: [{ id: 2, text: "b" }, { id: 4, text: "a" }] });
  assert.deepEqual(planLines(["a", "a"], []), { add: ["a", "a"], remove: [] });
  assert.deepEqual(planLines([], have).remove.length, 4);
  assert.deepEqual(planLines(["a", "b", "a", "a"], have), { add: [], remove: [] });
});

test("a record is the unit whose body is its text; the rest is made, removed or given its lines", () => {
  const units = [unit("A", "body A", ["a1", "a2"]), unit("B", "body B", ["b1"]), unit("C", "body C", ["c1"])];
  const records = [record("r1", "body A", ["a1", "a2"]), record("r2", "body B", ["b1", "old"]), record("r3", "something else", ["x"])];
  const plan = planSync(units, records);
  assert.deepEqual([plan.keep, plan.create.map((u) => u.key), plan.update, plan.remove.map((r) => r.id), plan.drift], [1, ["C"], [], ["r3"], false]);
  assert.deepEqual(plan.lines.map((item) => [item.record.id, item.unit.key, item.add, item.remove.map((line) => line.text)]), [["r2", "B", [], ["old"]]]);
  // Two units with one body are two records.
  const twice = planSync([unit("A", "same", ["x"]), unit("A #2", "same", ["x"])], [record("r1", "same", ["x"])]);
  assert.deepEqual([twice.keep, twice.create.map((u) => u.key), twice.remove], [1, ["A #2"], []]);
  assert.deepEqual(planSync([], [record("r1", "t", [])]).remove.map((r) => r.id), ["r1"]);
});

test("of several records with a unit's text, the one with the unit's lines is the unit", () => {
  const unit = { key: "k", body: "本文", search: ["行 1", "行 2"] };
  const line = (text, i) => ({ id: `c${i}`, text });
  const old = { id: "old", text: "本文", lines: ["旧 1", "旧 2"].map(line) };
  const fresh = { id: "new", text: "本文", lines: ["行 1", "行 2"].map(line) };
  for (const records of [[old, fresh], [fresh, old]]) {
    const plan = planSync([unit], records);
    assert.deepEqual([plan.keep, plan.lines.length, plan.remove.map((r) => r.id), plan.create.length], [1, 0, ["old"], 0]);
  }
  // none has them: the nearest is corrected
  const half = { id: "half", text: "本文", lines: ["行 1", "旧 2"].map(line) };
  const plan = planSync([unit], [old, half]);
  assert.deepEqual([plan.lines.map((item) => [item.record.id, item.add, item.remove.map((l) => l.text)]), plan.remove.map((r) => r.id)], [[["half", ["行 2"], ["旧 2"]]], ["old"]]);
});

test("a record with the older body of a modified unit is changed in place", () => {
  const before = [unit("A", "body A", ["a1"]), unit("B", "old B", ["b1", "b2"]), unit("C", "body C", ["c1"]), unit("D", "body D", ["d1"])];
  const now = [unit("A", "body A", ["a1"]), unit("B", "new B", ["b1", "b3"]), unit("D", "body D", ["d1", "d2"]), unit("E", "body E", ["e1"])];
  const records = before.map((u, i) => record(`r${i}`, u.body, u.search));
  const plan = planSync(now, records, compareUnits(before, now));
  assert.deepEqual(plan.update.map((item) => [item.record.id, item.unit.key]), [["r1", "B"]]);
  assert.deepEqual([plan.create.map((u) => u.key), plan.remove.map((r) => r.id), plan.keep, plan.drift], [["E"], ["r2"], 1, false]);
  assert.deepEqual(plan.lines.map((item) => [item.record.id, item.add, item.remove.map((line) => line.text)]).sort(), [["r1", ["b3"], ["b2"]], ["r3", ["d2"], []]]);
  // Without the changes the same end is reached by removing and making.
  const blind = planSync(now, records);
  assert.deepEqual([blind.update, blind.create.map((u) => u.key), blind.remove.map((r) => r.id).sort(), blind.drift], [[], ["B", "E"], ["r1", "r2"], false]);
});

test("an index that does not hold what the changes start from is told, and still brought in line", () => {
  const before = [unit("A", "body A", ["a1"]), unit("B", "old B", ["b1"])];
  const now = [unit("A", "body A", ["a1"]), unit("B", "new B", ["b1"])];
  const changes = compareUnits(before, now);
  const cases = {
    "a record is missing": [record("r1", "old B", ["b1"])],
    "a record too many": [record("r0", "body A", ["a1"]), record("r1", "old B", ["b1"]), record("r9", "stray", [])],
    "another text": [record("r0", "body A", ["a1"]), record("r1", "edited by hand", ["b1"])],
    "other lines": [record("r0", "body A", ["a1", "stray"]), record("r1", "old B", ["b1"])],
    "other lines under the modified unit": [record("r0", "body A", ["a1"]), record("r1", "old B", ["b1", "stray"])],
  };
  for (const [name, records] of Object.entries(cases)) assert.equal(planSync(now, records, changes).drift, true, name);
  assert.equal(planSync(now, [record("r0", "body A", ["a1"]), record("r1", "old B", ["b1"])], changes).drift, false);
  // A unit that was taken out: its record already gone, or another record in its place.
  const fewer = compareUnits(before, [before[0]]);
  assert.equal(planSync([before[0]], [record("r0", "body A", ["a1"]), record("r1", "old B", ["b1"])], fewer).drift, false);
  assert.equal(planSync([before[0]], [record("r0", "body A", ["a1"])], fewer).drift, true);
  assert.equal(planSync([before[0]], [record("r0", "body A", ["a1"]), record("r9", "stray", ["b1"])], fewer).drift, true);
});

// ---------------------------------------------------------------- a stand-in for Dify

class FakeDify {
  constructor() { Object.assign(this, { datasets: [], n: 0, calls: [], busy: 0, failWrite: 0, cut: null, loseLines: false, alterText: null, key: "test-key", pageCap: 100 }); }
  id(kind) { return `${kind}-${++this.n}`; }
  writes() { return this.calls.filter((call) => call.method !== "GET"); }
  doc(name) { return this.datasets.flatMap((d) => d.documents).find((d) => d.name === name); }
  children(text, document) {
    let parts = text.split(document.lineMark);
    if (this.cut) parts = parts.flatMap(this.cut);
    return parts.map((content) => ({ id: this.id("child"), content, type: "automatic" }));
  }
  handle(method, url, body, auth) {
    const { pathname, searchParams } = new URL(url, "http://dify");
    const route = pathname.replace(/^\/v1/, "");
    this.calls.push({ method, route });
    if (this.failOn?.(method, route)) return [500, { code: "internal_server_error", message: "stopped by the test" }];
    if (auth !== `Bearer ${this.key}`) return [401, { code: "unauthorized", message: "Access token is invalid" }];
    const page = (list) => {
      const limit = Math.min(Number(searchParams.get("limit") || 20), this.pageCap), n = Number(searchParams.get("page") || 1);
      const keyword = searchParams.get("keyword");
      const all = keyword ? list.filter((item) => (item.name ?? item.content).includes(keyword)) : list;
      return { data: all.slice((n - 1) * limit, n * limit), total: all.length, has_more: n * limit < all.length, page: n, limit };
    };
    const parts = route.split("/").filter(Boolean);
    // A knowledge base that was given no retrieval setting shows Dify's listing default (2 lines; its search takes 4).
    const listed = ({ id, name, retrieval }) => ({ id, name, retrieval_model_dict: { search_method: "semantic_search", reranking_enable: false, reranking_mode: null, weights: null, top_k: 2, score_threshold_enabled: false, score_threshold: null, ...retrieval } });
    if (route === "/datasets" && method === "GET") return [200, page(this.datasets.map(listed))];
    if (route === "/datasets" && method === "POST") { const made = { id: this.id("ds"), name: body.name, documents: [], fields: [], retrieval: body.retrieval_model }; this.datasets.push(made); return [200, listed(made)]; }
    const dataset = this.datasets.find((item) => item.id === parts[1]);
    if (!dataset) return [404, { code: "not_found", message: "Dataset not found." }];
    if (parts.length === 2 && method === "PATCH") {
      const unknown = Object.keys(body).filter((key) => !["name", "description", "permission", "retrieval_model"].includes(key));
      const r = body.retrieval_model;
      if (unknown.length || (r && !(typeof r.search_method === "string" && typeof r.reranking_enable === "boolean" && Number.isInteger(r.top_k) && typeof r.score_threshold_enabled === "boolean"))) return [400, { code: "invalid_param", message: "Invalid request." }];
      if (r) dataset.retrieval = r;
      return [200, listed(dataset)];
    }
    const shown = (d) => ({ id: d.id, name: d.name, doc_form: d.form, doc_metadata: dataset.fields.filter((f) => f.id in d.values).map((f) => ({ id: f.id, name: f.name, type: f.type, value: d.values[f.id] })) });
    if (parts[2] === "metadata" && method === "GET") return [200, { doc_metadata: dataset.fields.map((f) => ({ ...f, count: 0 })), built_in_field_enabled: false }];
    if (parts[2] === "metadata" && method === "POST") {
      if (dataset.fields.some((f) => f.name === body.name)) return [400, { code: "invalid_param", message: "Metadata name already exists." }];
      const field = { id: this.id("field"), type: body.type, name: body.name }; dataset.fields.push(field); return [201, field];
    }
    if (parts[2] === "document" && parts[3] === "create-by-text") {
      const rules = body.process_rule.rules;
      const d = { id: this.id("doc"), name: body.name, form: body.doc_form, lineMark: rules.subchunk_segmentation.separator, values: {}, segments: [], batch: this.id("batch") };
      d.segments = body.text.split(rules.segmentation.separator).map((content) => ({ id: this.id("seg"), content, keywords: null, child_chunks: this.children(content, d) }));
      dataset.documents.push(d);
      return [200, { document: shown(d), batch: d.batch }];
    }
    if (parts[2] === "documents" && parts.length === 3) return [200, page(dataset.documents.map(shown))];
    if (parts[2] === "documents" && parts[3] === "metadata") {
      for (const op of body.operation_data) { const d = dataset.documents.find((item) => item.id === op.document_id); for (const m of op.metadata_list) d.values[m.id] = m.value; }
      return [200, { result: "success" }];
    }
    if (parts[2] === "documents" && parts[4] === "indexing-status") return [200, { data: [{ indexing_status: "completed" }] }];
    const d = dataset.documents.find((item) => item.id === parts[3]);
    if (!d) return [404, { code: "not_found", message: "Document not found." }];
    if (method !== "GET") {
      if (this.busy > 0) { this.busy -= 1; return [400, { code: "invalid_action", message: "Document is being indexed, please try again later" }]; }
      if (this.failWrite > 0 && --this.failWrite === 0) return [500, { code: "internal_server_error", message: "stopped" }];
    }
    if (parts.length === 4 && method === "DELETE") { dataset.documents.splice(dataset.documents.indexOf(d), 1); return [204, null]; }
    if (parts[4] !== "segments") return [404, { code: "not_found", message: "no such route" }];
    if (parts.length === 5 && method === "GET") return [200, { ...page(d.segments), doc_form: d.form }];
    if (parts.length === 5 && method === "POST") {
      const made = body.segments.map((item) => ({ id: this.id("seg"), content: item.content, keywords: null, child_chunks: this.children(item.content, d) }));
      d.segments.push(...made);
      return [200, { data: made, doc_form: d.form }];
    }
    const segment = d.segments.find((item) => item.id === parts[5]);
    if (!segment) return [404, { code: "not_found", message: "Segment not found." }];
    if (parts.length === 6 && method === "POST") {
      segment.content = this.alterText ? this.alterText(body.segment.content) : body.segment.content;
      if (body.segment.regenerate_child_chunks) segment.child_chunks = this.children(segment.content, d);
      return [200, { data: segment, doc_form: d.form }];
    }
    if (parts.length === 6 && method === "DELETE") { if (!this.keepRemoved) d.segments.splice(d.segments.indexOf(segment), 1); return [204, null]; }
    if (parts[6] === "child_chunks" && parts.length === 7 && method === "POST") { const child = { id: this.id("child"), content: body.content, type: "customized" }; if (!this.loseLines) segment.child_chunks.push(child); return [200, { data: child }]; }
    if (parts[6] === "child_chunks" && parts.length === 8 && method === "DELETE") { segment.child_chunks = segment.child_chunks.filter((child) => child.id !== parts[7]); return [204, null]; }
    return [404, { code: "not_found", message: "no such route" }];
  }
  fetch = async (url, init = {}) => {
    const [status, data] = this.handle(init.method || "GET", url, init.body ? JSON.parse(init.body) : undefined, init.headers?.Authorization);
    return { ok: status >= 200 && status < 300, status, text: async () => (data === null ? "" : JSON.stringify(data)) };
  };
  index(options = {}) { return new DifyIndex({ base: "http://dify/v1", key: this.key, fetch: this.fetch, wait: async () => {}, ...options }); }
  /** What the document holds, as texts: [[text, [line, …]], …] in the order of the texts. */
  held(name) { return this.doc(name).segments.map((s) => [s.content, s.child_chunks.map((c) => c.content).sort()]).sort((a, b) => (a[0] < b[0] ? -1 : 1)); }
  fields(name) { const d = this.doc(name); const ds = this.datasets.find((item) => item.documents.includes(d)); return Object.fromEntries(ds.fields.map((f) => [f.name, d.values[f.id]])); }
  version(name) { const all = this.fields(name); return Object.fromEntries(VERSION_FIELDS.filter((f) => f in all).map((f) => [f, all[f]])); }
  /** The book's card, as the document's metadata says it. */
  card(name) { const all = this.fields(name); return Object.fromEntries(CARD_FIELDS.filter((f) => all[f] !== undefined).map((f) => [f, all[f]])); }
}
const wanted = (units) => units.map((u) => [u.body, linesOf(u).sort()]).sort((a, b) => (a[0] < b[0] ? -1 : 1));

// ---------------------------------------------------------------- books in a git folder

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
const first = () => book(overview(), items(), appendix());
const second = () => book(history(), overview(), items(["消しゴム", "真偽", long("消しゴムに切り替える。")]));
const FILE = "設計/設計書.html";
const unitsOf = (model) => exportUnits(model, { doc: "設計書", language: "ja" }).units;
const html = (model) => `<html><body>\n<script id="websheet-model" type="application/json">${JSON.stringify(model)}</script></body></html>\n`;

const folders = [];
after(() => { for (const folder of folders) fs.rmSync(folder, { recursive: true, force: true }); });
function folder() {
  const repo = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "rag-sync-test-")), "books");
  folders.push(path.dirname(repo));
  fs.mkdirSync(repo);
  const git = (...args) => execFileSync("git", ["-C", repo, "-c", "user.name=Test", "-c", "user.email=test@example.invalid", "-c", "commit.gpgsign=false", ...args], { encoding: "utf8" });
  git("init", "-q");
  const commit = (model, message, file = FILE) => {
    fs.mkdirSync(path.join(repo, path.dirname(file)), { recursive: true });
    fs.writeFileSync(path.join(repo, file), typeof model === "string" ? model : html(model));
    git("add", "-A");
    git("commit", "-q", "-m", message);
    return git("rev-parse", "HEAD").trim();
  };
  return { repo, git, commit };
}
const sync = (repo, dify, more = {}) => syncBook({ repo, file: FILE, dataset: "books", index: dify.index(), ...more });

test("a book that is not in the index is put in whole: a chunk per unit, a child chunk per line, the version last", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  const result = await sync(repo, dify);
  assert.deepEqual([result.action, result.from, result.to, result.git, result.drift], ["added", null, c1, null, false]);
  assert.equal(result.compared, "the book is not in the index yet");
  assert.deepEqual(result.plan, { create: 4, update: 0, remove: 1, keep: 0, linesAdded: wanted(unitsOf(first())).reduce((n, u) => n + u[1].length, 0), linesRemoved: 0 });
  assert.deepEqual(result.verified, { units: 4, lines: result.plan.linesAdded });
  assert.deepEqual(dify.datasets.map((d) => d.name), ["books"]);
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(first())));
  assert.deepEqual(dify.version(FILE), { git_commit: c1, exporter: exporterId() });
  // With the version the book's card: the folder it lies in is its project, its path says which book, and its title is what its units begin with.
  assert.deepEqual([dify.card(FILE), result.card], [{ project: "設計", book: FILE, title: unitsOf(first())[0].doc }, "written"]);
  assert.ok(unitsOf(first()).every((unit) => unit.body.startsWith(dify.card(FILE).title)));
  assert.equal(dify.doc(FILE).form, "hierarchical_model");
  // The marks are in no text that stays, and the version is the last thing written.
  assert.ok(!JSON.stringify(dify.held(FILE)).includes(LINE_MARK) && !JSON.stringify(dify.held(FILE)).includes(UNIT_MARK));
  assert.match(dify.writes().at(-1).route, /\/documents\/metadata$/);
  // The lines of several units went in with one call, not one call a line.
  assert.equal(dify.writes().filter((call) => /\/child_chunks$/.test(call.route)).length, 0);
  assert.equal(dify.writes().filter((call) => call.method === "POST" && /\/segments$/.test(call.route)).length, 1);
});

test("when the index holds the book's commit nothing is read or written, whatever else is committed", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  commit("# notes\n", "another file", "README.md");
  dify.calls = [];
  const result = await sync(repo, dify);
  assert.deepEqual([result.action, result.from, result.to], ["current", c1, c1]);
  assert.deepEqual(dify.calls.map((call) => `${call.method} ${call.route.replace(/ds-\d+/, "DS")}`), ["GET /datasets", "GET /datasets/DS/documents"]);
  assert.match(report(result), /the index holds this version: nothing to do/);
  // The version written is the commit that changed the book, also when newer commits are there at the first sync.
  const late = new FakeDify();
  assert.deepEqual([(await sync(repo, late)).to, late.version(FILE).git_commit], [c1, c1]);
});

test("a book gets its card with its version; one put in before books had cards gets it on the next run, and no chunk is touched", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  const card = dify.card(FILE);
  // As it was before books had cards: the version is there, the card is not.
  const d = dify.doc(FILE), fields = dify.datasets[0].fields;
  for (const field of fields.filter((f) => CARD_FIELDS.includes(f.name))) delete d.values[field.id];
  dify.datasets[0].fields = fields.filter((f) => !CARD_FIELDS.includes(f.name));
  assert.deepEqual([dify.card(FILE), dify.version(FILE).git_commit], [{}, c1]);
  const before = JSON.stringify(d.segments);
  dify.calls = [];
  const planned = await sync(repo, dify, { dryRun: true });
  assert.deepEqual([planned.action, planned.card, dify.writes().length], ["current", "planned", 0]);
  assert.match(report(planned), /the index holds this version; its card \(project, book, title\) would be written, no chunk touched/);
  const result = await sync(repo, dify);
  assert.deepEqual([result.action, result.card, dify.card(FILE)], ["current", "written", card]);
  assert.match(report(result), /its card \(project, book, title\) was written, no chunk touched/);
  assert.equal(JSON.stringify(dify.doc(FILE).segments), before);
  assert.ok(dify.calls.every((call) => !/segments/.test(call.route)), "the chunks are not even read");
  assert.deepEqual(dify.writes().map((call) => call.route.replace(/ds-\d+/, "DS")), ["/datasets/DS/metadata", "/datasets/DS/metadata", "/datasets/DS/metadata", "/datasets/DS/documents/metadata"]);
  assert.deepEqual(dify.version(FILE), { git_commit: c1, exporter: exporterId() }, "the version stands");
  // Then it stands: the next run writes nothing.
  dify.calls = [];
  const again = await sync(repo, dify);
  assert.deepEqual([again.action, again.card, dify.writes().length], ["current", undefined, 0]);
  // A card that says another path (the book was moved by hand in the index) is put right the same way.
  d.values[dify.datasets[0].fields.find((f) => f.name === "book").id] = "elsewhere.html";
  assert.equal((await sync(repo, dify)).card, "written");
  assert.equal(dify.card(FILE).book, FILE);
  // A book at the top of the folder is of no project: nothing is written for it, and it is not written again every run.
  const top = folder(), alone = new FakeDify();
  top.commit(first(), "first", "設計書.html");
  const one = await syncBook({ repo: top.repo, file: "設計書.html", dataset: "books", index: alone.index() });
  assert.deepEqual([one.action, alone.card("設計書.html")], ["added", { book: "設計書.html", title: unitsOf(first())[0].doc }]);
  alone.calls = [];
  assert.deepEqual([(await syncBook({ repo: top.repo, file: "設計書.html", dataset: "books", index: alone.index() })).action, alone.writes().length], ["current", 0]);
  // The card itself.
  assert.deepEqual([projectOf("Padraw/sub/a.html"), projectOf("a.html"), titleOf([{ body: "Book ＞ 1\n\nx" }, { body: "Book ＞ 2\n\ny" }, { body: "Other\n\nz" }]), titleOf([])], ["Padraw", "", "Book", ""]);
  assert.deepEqual(cardOf("P/a.html", [{ doc: "A", body: "A ＞ 1\n\nx" }]), { project: "P", book: "P/a.html", title: "A" });
  assert.deepEqual([sameCard({ project: "P", book: "P/a.html", title: "A" }, "P/a.html"), sameCard({ project: "P", book: "P/a.html", title: "A" }, "P/a.html", "B"), sameCard({ book: "a.html", title: "A" }, "a.html", "A"),
    sameCard({ project: "P", book: "P/a.html" }, "P/a.html"), sameCard(null, "P/a.html")], [true, false, true, false, false]);
});

test("after a commit only the units that changed are written", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  const before = Object.fromEntries(dify.doc(FILE).segments.map((s) => [s.content, s.id]));
  const c2 = commit(second(), "second");
  dify.calls = [];
  const result = await sync(repo, dify);
  assert.deepEqual([result.action, result.from, result.to, result.compared, result.drift], ["updated", c1, c2, "", false]);
  assert.deepEqual(result.git, { added: 1, removed: 1, modified: 2, relocated: 0, unchanged: 1 });
  assert.deepEqual([result.plan.create, result.plan.update, result.plan.remove, result.plan.keep], [1, 2, 1, 1]);
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(second())));
  assert.deepEqual(dify.version(FILE), { git_commit: c2, exporter: exporterId() });
  // The unit that did not change is the chunk it was; the modified ones kept their chunks and got another text.
  const now = Object.fromEntries(dify.doc(FILE).segments.map((s) => [s.content, s.id]));
  const [a, b] = [unitsOf(first()), unitsOf(second())];
  const same = a.find((u) => u.key.startsWith("概要"));
  assert.equal(now[same.body], before[same.body]);
  for (const key of ["document", a.find((u) => u.key.startsWith("項目")).key]) assert.equal(now[b.find((u) => u.key === key).body], before[a.find((u) => u.key === key).body], key);
  // Writes: two texts replaced, one unit added, one removed, the lines that differ, the version. Nothing on the unchanged chunk.
  const writes = dify.writes().map((call) => `${call.method} ${call.route.replace(/(ds|doc|seg|child)-\d+/g, "$1")}`);
  const lineWrites = result.plan.linesAdded - linesOf(b.find((u) => u.key.startsWith("改訂履歴"))).length + result.plan.linesRemoved;
  const D = "/datasets/ds/documents";
  assert.equal(writes.filter((w) => w === `POST ${D}/doc/segments/seg`).length, 2 + 1);      // and the body of the unit that was added
  assert.equal(writes.filter((w) => w === `POST ${D}/doc/segments`).length, 1);
  assert.equal(writes.filter((w) => w === `DELETE ${D}/doc/segments/seg`).length, 1);
  assert.equal(writes.filter((w) => /child_chunks/.test(w)).length, lineWrites);
  assert.equal(writes.at(-1), `POST ${D}/metadata`);
  assert.equal(writes.length, 3 + 1 + 1 + lineWrites + 1);
  assert.ok(lineWrites > 0);
  assert.ok(!dify.calls.some((call) => call.route.includes(before[same.body])));
  const text = report(result);
  assert.match(text, new RegExp(`^${FILE}  ${c1.slice(0, 7)} -> ${c2.slice(0, 7)}  exporter ${exporterId().slice(0, 12)}  index books\\nby git: added 1, removed 1, modified 2, relocated 0, unchanged 1\\ndone in the index: created 1, updated 2, removed 1, kept 1; lines added \\d+, removed \\d+\\n`));
  assert.match(text, /\n\+ 改訂履歴 ＞ section ＞ 改訂履歴\n~ document\n~ 項目 ＞ 3\. 項目一覧 ＞ section ＞ 3\. 項目一覧\n- "設計書 ＞ 付録/);
  assert.match(text, new RegExp(`read back: 4 units, \\d+ lines; version ${c2.slice(0, 7)} written$`));
});

test("what is not committed does not reach the index", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  fs.writeFileSync(path.join(repo, FILE), html(second()));
  dify.calls = [];
  const result = await sync(repo, dify);
  assert.deepEqual([result.action, result.to, result.uncommitted, dify.writes().length], ["current", c1, true, 0]);
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(first())));
  assert.match(report(result), /note: .* has changes that are not committed; they are not part of this$/);
});

test("a run that stopped half-way leaves the old version written and is finished by running it again", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  const c2 = commit(second(), "second");
  for (const stopAt of [1, 2, 3, 4, 5]) {
    const copy = Object.assign(new FakeDify(), structuredClone({ datasets: dify.datasets, n: dify.n }));
    copy.failWrite = stopAt;
    await assert.rejects(sync(repo, copy), /Dify .*: 500 stopped/, `stop at write ${stopAt}`);
    assert.equal(copy.version(FILE).git_commit, c1, `stop at write ${stopAt}`);
    const again = await sync(repo, copy);
    assert.deepEqual([again.action, again.to], ["updated", c2], `stop at write ${stopAt}`);
    assert.deepEqual(copy.held(FILE), wanted(unitsOf(second())), `stop at write ${stopAt}`);
    assert.equal(copy.version(FILE).git_commit, c2);
  }
});

test("an index made by other export rules, or naming a commit git does not have, is compared by its contents", async () => {
  const { repo, commit } = folder();
  commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  const c2 = commit(second(), "second");
  for (const [field, reason] of [["exporter", /other export rules/], ["git_commit", /is not in this folder/]]) {
    const copy = Object.assign(new FakeDify(), structuredClone({ datasets: dify.datasets, n: dify.n }));
    const d = copy.doc(FILE);
    d.values[copy.datasets[0].fields.find((f) => f.name === field).id] = "0".repeat(40);
    const result = await sync(repo, copy);
    assert.deepEqual([result.action, result.git, result.drift], ["updated", null, false], field);
    assert.match(result.compared, reason);
    // Without the changes of git a modified unit is removed and made again; the unchanged one is still left alone.
    assert.deepEqual([result.plan.create, result.plan.update, result.plan.remove, result.plan.keep], [3, 0, 3, 1], field);
    assert.deepEqual(copy.held(FILE), wanted(unitsOf(second())), field);
    assert.deepEqual(copy.version(FILE), { git_commit: c2, exporter: exporterId() }, field);
    assert.match(report(result), /by git: not compared \(/);
  }
  // The same commit under other export rules is looked at too: nothing differs here, and the rules are written.
  const d = dify.doc(FILE);
  await sync(repo, dify);
  d.values[dify.datasets[0].fields.find((f) => f.name === "exporter").id] = "older rules";
  dify.calls = [];
  const same = await sync(repo, dify);
  assert.deepEqual([same.action, same.from, same.to, same.plan.keep, same.plan.create, same.plan.remove], ["updated", c2, c2, 4, 0, 0]);
  assert.deepEqual([dify.version(FILE).exporter, dify.writes().length], [exporterId(), 1]);
});

test("an index that was changed by hand is told and brought in line; --check looks even when the versions agree", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  const d = dify.doc(FILE);
  const chunkOf = (prefix) => d.segments.find((s) => s.content === unitsOf(first()).find((u) => u.key.startsWith(prefix)).body);
  chunkOf("付録").content += "\n手で足した行";
  chunkOf("概要").child_chunks.pop();
  assert.equal((await sync(repo, dify)).action, "current");
  const dry = await sync(repo, dify, { check: true, dryRun: true });
  assert.deepEqual([dry.action, dry.drift, dry.plan.create, dry.plan.remove, dry.plan.linesAdded], ["planned", true, 1, 1, 1 + linesOf(unitsOf(first()).find((u) => u.key.startsWith("付録"))).length]);
  assert.notDeepEqual(dify.held(FILE), wanted(unitsOf(first())));
  const result = await sync(repo, dify, { check: true });
  assert.deepEqual([result.action, result.from, result.to, result.drift], ["updated", c1, c1, true]);
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(first())));
  assert.match(report(result), /note: the index did not hold what its version says/);
  // A chunk lost while a newer commit waits is made again with the rest.
  const c2 = commit(second(), "second");
  d.segments.splice(d.segments.indexOf(chunkOf("概要")), 1);
  const next = await sync(repo, dify);
  assert.deepEqual([next.to, next.drift, next.plan.create], [c2, true, 2]);
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(second())));
});

test("a dry run writes nothing, and does not make the knowledge base", async () => {
  const { repo, commit } = folder();
  commit(first(), "first");
  const dify = new FakeDify();
  const result = await sync(repo, dify, { dryRun: true });
  assert.deepEqual([result.action, result.plan.create, dify.writes().length, dify.datasets.length], ["planned", 4, 0, 0]);
  assert.match(report(result), /\nto do in the index: created 4, updated 0, removed 0, kept 0; lines added \d+, removed 0\n\+ document\n/);
});

test("Dify refusing while it indexes is waited out; another failure is told", async () => {
  const { repo, commit } = folder();
  commit(first(), "first");
  const dify = new FakeDify();
  dify.busy = 5;
  assert.equal((await sync(repo, dify)).action, "added");
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(first())));
  commit(second(), "second");
  dify.busy = 1000;
  await assert.rejects(syncBook({ repo, file: FILE, dataset: "books", index: dify.index({ busyTries: 3 }) }), /400 Document is being indexed/);
  dify.busy = 0;
  dify.key = "another";
  await assert.rejects(sync(repo, Object.assign(dify, { index: () => new DifyIndex({ base: "http://dify/v1", key: "test-key", fetch: dify.fetch }) })), /Dify GET \/datasets: 401 Access token is invalid/);
  assert.throws(() => new DifyIndex({ base: "", key: "" }), /DIFY_API_BASE, DIFY_DATASET_API_KEY/);
});

test("child chunks that Dify cut another way are put right line by line", async () => {
  const { repo, commit } = folder();
  commit(first(), "first");
  const dify = new FakeDify();
  // Cuts a long line in two and puts spaces around a short one.
  dify.cut = (line) => (line.length > 40 ? [line.slice(0, 40), line.slice(40)] : [` ${line} `]);
  const result = await sync(repo, dify);
  assert.equal(result.action, "added");
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(first())));
  assert.ok(dify.writes().some((call) => /\/child_chunks$/.test(call.route)));
});

test("a unit most of whose lines differ is put in anew by the batch, not corrected a line at a time", async () => {
  // a table long enough to be a unit of its own, with a line per row; and a section of two lines
  const rows = ["太さ", "色", "濃さ", "にじみ", "紙", "筆", "水", "油", "下地", "乾き", "混色", "保存"].map((name) => [name, "数値", long(`${name}を指定する。`)]);
  const tools = () => book(overview(), sheet("道具", [[1, 1, "4. 道具一覧"], [2, 1, "道具の設定項目を示す。"], ...table(4, [["項目", "型", "説明"], ...rows])]));
  const units = unitsOf(tools());
  const unitOf = (type, prefix) => units.find((u) => u.type === type && u.key.startsWith(prefix));
  const prepare = async () => {
    const { repo, commit } = folder();
    const c1 = commit(tools(), "first");
    const dify = new FakeDify();
    await sync(repo, dify);
    const d = dify.doc(FILE);
    const chunkOf = (type, prefix) => d.segments.find((s) => s.content === unitOf(type, prefix).body);
    // as other export rules would have left it: every line of the table's unit reads otherwise, one line of another unit too
    const [big, small] = [chunkOf("table", "道具"), chunkOf("section", "概要")];
    for (const child of big.child_chunks) child.content = `旧 ${child.content}`;
    small.child_chunks[0].content = `旧 ${small.child_chunks[0].content}`;
    d.values[dify.datasets[0].fields.find((f) => f.name === "exporter").id] = "older rules";
    return { repo, c1, dify, d, chunkOf, big, small };
  };
  const { repo, c1, dify, d, chunkOf, big, small } = await prepare();
  const lines = big.child_chunks.length;
  assert.deepEqual([lines, lines * 2 > REPLACE_ABOVE, 2 <= REPLACE_ABOVE], [13, true, true]);
  dify.calls = [];
  const result = await sync(repo, dify);
  assert.deepEqual([result.action, result.from, result.to, result.drift], ["updated", c1, c1, false]);
  assert.deepEqual([result.plan.create, result.plan.update, result.plan.remove, result.plan.keep], [0, 0, 0, units.length - 2]);
  assert.deepEqual([result.plan.linesAdded, result.plan.linesRemoved], [lines + 1, lines + 1]);
  assert.deepEqual(result.replaced, [unitOf("table", "道具").key]);
  assert.deepEqual(dify.held(FILE), wanted(units));
  assert.deepEqual(dify.version(FILE).exporter, exporterId());
  // The table's unit: one batch call, its text put in place, and the old chunk taken out after the new one was in.
  // The other unit: its own chunk still, one line out and one in. 5 calls and the version, where line by line took 28.
  const writes = dify.writes().map((call) => `${call.method} ${call.route}`);
  const D = `/datasets/${dify.datasets[0].id}/documents/${d.id}/segments`;
  const made = chunkOf("table", "道具");
  assert.notEqual(made.id, big.id);
  assert.equal(chunkOf("section", "概要").id, small.id);
  assert.deepEqual(writes.slice(0, -1), [
    `POST ${D}`, `POST ${D}/${made.id}`,
    `DELETE ${D}/${small.id}/child_chunks/${writes[2].split("/").at(-1)}`, `POST ${D}/${small.id}/child_chunks`,
    `DELETE ${D}/${big.id}`,
  ]);
  assert.match(report(result), /\n1 of them had most of their lines changed: each was put in anew and its old chunk taken out\n/);
  // Dify takes removed chunks out of its search index later: said when they are many, so that a search right after is not misread
  assert.equal(result.note, "");
  assert.doesNotMatch(report(result), /note: Dify takes/);
  const note = dify.index().removalNote(103);
  assert.equal(dify.index().removalNote(9), "");
  assert.match(report({ ...result, note }), /written\nnote: Dify takes the 103 removed chunks out of its search index in the background \(minutes for a hundred\); until it has, a search returns fewer results$/);

  // Stopped after the new chunk went in and before the old one came out: both are there, the old version stays written,
  // and the next run takes the old one out.
  const twice = await prepare();
  twice.dify.failOn = (method, route) => method === "DELETE" && route.endsWith(`/segments/${twice.big.id}`);
  await assert.rejects(sync(twice.repo, twice.dify), /Dify DELETE .*: 500 stopped by the test/);
  assert.equal(twice.d.segments.filter((s) => s.content === unitOf("table", "道具").body).length, 2);
  assert.equal(twice.dify.version(FILE).exporter, "older rules");
  twice.dify.failOn = null;
  const again = await sync(twice.repo, twice.dify);
  assert.deepEqual([again.action, again.plan.remove, again.plan.keep, again.replaced], ["updated", 1, units.length, []]);
  assert.deepEqual(twice.dify.held(FILE), wanted(units));
});

test("a Dify that did not do what it answered is noticed, and the version is not written", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  commit(second(), "second");
  // A line that was answered as added is not there.
  const lost = Object.assign(new FakeDify(), structuredClone({ datasets: dify.datasets, n: dify.n }), { loseLines: true });
  await assert.rejects(sync(repo, lost), /after the sync the index does not hold the units of [0-9a-f]{7}: missing 0, extra 0, with other lines [1-9]\d*\. The version was not written; run it again\./);
  assert.equal(lost.version(FILE).git_commit, c1);
  lost.loseLines = false;
  assert.equal((await sync(repo, lost)).action, "updated");
  assert.deepEqual(lost.held(FILE), wanted(unitsOf(second())));
  // A chunk that was answered as removed is still there.
  const kept = Object.assign(new FakeDify(), structuredClone({ datasets: dify.datasets, n: dify.n }), { keepRemoved: true });
  await assert.rejects(sync(repo, kept), /does not hold the units of [0-9a-f]{7}: missing 0, extra 1, with other lines 0\./);
  assert.equal(kept.version(FILE).git_commit, c1);
  // A text that comes back other than given.
  const altered = Object.assign(new FakeDify(), structuredClone({ datasets: dify.datasets, n: dify.n }), { alterText: (text) => text.trim() + " " });
  await assert.rejects(sync(repo, altered), /Dify did not keep a chunk's text as given/);
  assert.equal(altered.version(FILE).git_commit, c1);
});

test("a knowledge base this tool makes gives 10 search lines to a search inside Dify; one that gives fewer is told, and set when asked", async () => {
  const { repo, commit } = folder();
  commit(first(), "first");
  const made = new FakeDify();
  const fresh = await sync(repo, made);
  assert.deepEqual([made.datasets[0].retrieval, fresh.searchLines], [{ search_method: "semantic_search", reranking_enable: false, top_k: 10, score_threshold_enabled: false }, { now: 10, set: false }]);
  assert.doesNotMatch(report(fresh), /search lines/);

  // One that was made without the setting, and one whose owner chose another way to search.
  const dify = new FakeDify();
  dify.datasets.push({ id: "ds-1", name: "books", fields: [], documents: [] });
  const told = await sync(repo, dify);
  assert.deepEqual([told.action, told.searchLines, dify.datasets[0].retrieval], ["added", { now: 2, set: false }, undefined]);
  assert.match(report(told), /\nnote: a search inside Dify \(a workflow, an MCP server\) takes only 2 to 4 search lines from this knowledge base, whatever Top K it names; --search-lines 10 sets it$/);
  const planned = await sync(repo, dify, { searchLines: 10, dryRun: true, check: true });
  assert.deepEqual([planned.searchLines, dify.writes().filter((call) => call.method === "PATCH").length], [{ now: 2, set: false }, 0]);
  const set = await sync(repo, dify, { searchLines: 10 });
  assert.deepEqual([set.action, set.searchLines, dify.datasets[0].retrieval], ["current", { now: 10, set: true }, { search_method: "semantic_search", reranking_enable: false, top_k: 10, score_threshold_enabled: false }]);
  assert.match(report(set), /\nthe knowledge base now gives 10 search lines to a search inside Dify$/);
  const before = dify.writes().length;
  const again = await sync(repo, dify, { searchLines: 10 });
  assert.deepEqual([again.searchLines, dify.writes().length - before], [{ now: 10, set: false }, 0]);

  dify.datasets[0].retrieval = { search_method: "hybrid_search", reranking_enable: true, reranking_mode: "weighted_score", weights: { vector_setting: { vector_weight: 0.7 } }, top_k: 6, score_threshold_enabled: true, score_threshold: 0.2 };
  const other = await sync(repo, dify, { searchLines: 12 });
  assert.deepEqual([other.searchLines, dify.datasets[0].retrieval], [{ now: 12, set: true }, { search_method: "hybrid_search", reranking_enable: true, reranking_mode: "weighted_score", weights: { vector_setting: { vector_weight: 0.7 } }, top_k: 12, score_threshold_enabled: true, score_threshold: 0.2 }]);
});

test("the knowledge base and the document are the ones of exactly that name", async () => {
  const { repo, commit } = folder();
  commit(first(), "first");
  const dify = new FakeDify();
  dify.datasets.push({ id: "ds-old", name: "books (old)", fields: [], documents: [{ id: "doc-old", name: `${FILE}.bak`, form: "text_model", values: {}, segments: [], lineMark: "\n" }] });
  dify.datasets.push({ id: "ds-real", name: "books", fields: [], documents: [{ id: "doc-bak", name: `${FILE}.bak`, form: "text_model", values: {}, segments: [], lineMark: "\n" }] });
  const result = await sync(repo, dify);
  assert.equal(result.action, "added");
  assert.deepEqual(dify.datasets.map((d) => [d.name, d.documents.map((x) => x.name)]), [["books (old)", [`${FILE}.bak`]], ["books", [`${FILE}.bak`, FILE]]]);
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(first())));
});

test("many units go in by batches, and a long listing is read to its end", async () => {
  const { repo, commit } = folder();
  const many = book(...Array.from({ length: 30 }, (_, i) => sheet(`表${i}`, [[1, 1, `${i}. 見出し`], [2, 1, long(`本文 ${i} です。`)]])));
  commit(many, "many");
  const dify = new FakeDify();
  dify.pageCap = 7;
  const result = await syncBook({ repo, file: FILE, dataset: "books", index: dify.index({ batchLines: 5 }) });
  assert.equal(result.verified.units, unitsOf(many).length);
  assert.deepEqual(dify.held(FILE), wanted(unitsOf(many)));
  assert.ok(dify.writes().filter((call) => call.method === "POST" && /\/segments$/.test(call.route)).length > 3);
  assert.equal((await syncBook({ repo, file: FILE, dataset: "books", index: dify.index(), check: true })).plan.keep, unitsOf(many).length);
});

test("a book taken out of the commit is taken out of the index; one that was never there is left", async () => {
  const { repo, git, commit } = folder();
  commit(first(), "first");
  const dify = new FakeDify();
  await sync(repo, dify);
  git("rm", "-q", FILE);
  git("commit", "-q", "-m", "gone");
  const dry = await sync(repo, dify, { dryRun: true });
  assert.deepEqual([dry.action, dry.removeDocument, Boolean(dify.doc(FILE))], ["planned", true, true]);
  const result = await sync(repo, dify);
  assert.deepEqual([result.action, result.to, dify.doc(FILE)], ["removed", null, undefined]);
  assert.match(report(result), /its document was taken out of the index/);
  assert.equal((await sync(repo, dify)).action, "absent");
  await assert.rejects(sync(repo, dify, { to: "no-such-rev" }), /no-such-rev is not a commit/);
});

test("a document of that name that this tool did not make is not touched", async () => {
  const { repo, commit } = folder();
  commit(first(), "first");
  const dify = new FakeDify();
  dify.datasets.push({ id: "ds-x", name: "books", fields: [], documents: [{ id: "doc-x", name: FILE, form: "text_model", values: {}, segments: [], lineMark: "\n" }] });
  await assert.rejects(sync(repo, dify), /was not made by this tool/);
  assert.equal(dify.writes().length, 0);
});

test("the command syncs through Dify's address and key, and says what it lacks", async () => {
  const { repo, commit } = folder();
  const c1 = commit(first(), "first");
  const dify = new FakeDify();
  const server = http.createServer((req, res) => {
    const chunks = [];
    req.on("data", (chunk) => chunks.push(chunk));
    req.on("end", () => {
      const raw = Buffer.concat(chunks).toString("utf8");
      const [status, data] = dify.handle(req.method, req.url, raw ? JSON.parse(raw) : undefined, req.headers.authorization);
      res.writeHead(status, { "content-type": "application/json" });
      res.end(data === null ? "" : JSON.stringify(data));
    });
  });
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  const script = path.join(path.dirname(fileURLToPath(import.meta.url)), "rag-sync.mjs");
  const run = (args, env = {}) => new Promise((resolve) => {
    const child = spawn(process.execPath, [script, ...args], { env: { PATH: process.env.PATH, HOME: process.env.HOME, ...env } });
    let out = "", err = "";
    child.stdout.on("data", (d) => { out += d; });
    child.stderr.on("data", (d) => { err += d; });
    child.on("close", (status) => resolve({ status, out, err }));
  });
  const env = { DIFY_API_BASE: `http://127.0.0.1:${server.address().port}/v1/`, DIFY_DATASET_API_KEY: "test-key" };
  try {
    const done = await run(["--repo", repo, "--file", FILE], env);
    assert.equal(done.status, 0, done.err);
    assert.match(done.out, new RegExp(`^${FILE}  \\(not indexed\\) -> ${c1.slice(0, 7)}  exporter [0-9a-f]{12}  index books\\n`));   // the folder's name
    assert.match(done.out, /read back: 4 units, \d+ lines; version [0-9a-f]{7} written\n$/);
    assert.deepEqual(dify.held(FILE), wanted(unitsOf(first())));
    const again = await run(["--repo", repo, "--file", FILE, "--dataset", "books", "--json"], env);
    assert.deepEqual([JSON.parse(again.out).action, JSON.parse(again.out).to], ["current", c1]);
    const other = await run(["--repo", repo, "--file", FILE, "--dataset", "elsewhere", "--dry-run", "--check", "--to", "HEAD"], env);
    assert.match(other.out, /index elsewhere\n.*\nto do in the index: created 4,/s);
    const noKey = await run(["--repo", repo, "--file", FILE], { DIFY_API_BASE: env.DIFY_API_BASE });
    assert.deepEqual([noKey.status, /DIFY_API_BASE, DIFY_DATASET_API_KEY/.test(noKey.err), noKey.err.includes("test-key")], [1, true, false]);
    const wrong = await run(["--repo", repo, "--file", FILE], { ...env, DIFY_DATASET_API_KEY: "wrong-key" });
    assert.deepEqual([wrong.status, /401 Access token is invalid/.test(wrong.err), wrong.err.includes("wrong-key")], [1, true, false]);
    const usage = await run(["--repo", repo], env);
    assert.deepEqual([usage.status, /^usage: rag-sync\.mjs /.test(usage.err)], [1, true]);
    const lines = await run(["--repo", repo, "--file", FILE, "--search-lines", "8"], env);
    assert.deepEqual([lines.status, /\nthe knowledge base now gives 8 search lines to a search inside Dify\n$/.test(lines.out), dify.datasets[0].retrieval.top_k], [0, true, 8]);
    const none = await run(["--repo", repo, "--file", FILE, "--search-lines", "0"], env);
    assert.deepEqual([none.status, /unknown argument --search-lines/.test(none.err)], [1, true]);
    const odd = await run(["--repo", repo, "--file", FILE, "--what"], env);
    assert.deepEqual([odd.status, /unknown argument --what/.test(odd.err)], [1, true]);
  } finally { server.close(); }
});
