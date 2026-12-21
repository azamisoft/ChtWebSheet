import test from "node:test";
import assert from "node:assert/strict";
import { sourcesFromFiles, sourcesFromDirectory, directoryDestination, nextRagZipName, runRagBatch } from "../src/rag-export/batch.js";
import { createRagArchive } from "../src/rag-export/export.js";
import JSZip from "jszip";

function directory(name, values = {}, writes = new Map()) {
  return { name, kind: "directory", async *entries() { yield* Object.entries(values); }, async getFileHandle(name, options) {
    if (values[name]?.kind === "directory") throw new DOMException("Directory", "TypeMismatchError");
    if (!values[name] && !options?.create) throw new DOMException("Not found", "NotFoundError");
    return values[name] ||= { name, kind: "file", async createWritable() { return { write: async (blob) => writes.set(name, await blob.arrayBuffer()), close: async () => {}, abort: async () => {} }; } };
  }, async removeEntry(name) { delete values[name]; writes.delete(name); } };
}
const source = (name, value = name) => ({ name, path: name, getFile: async () => ({ name, value }) });
const model = (file) => ({ version: 8, sourceName: file.name, sheets: [{ name: "Data", cells: { "1:1": { row: 1, col: 1, raw: file.value } } }] });
const archive = (inputs, opts) => createRagArchive(inputs, { ...opts.options, signal: opts.signal });

test("file/folder discovery includes supported formats, subfolders and excludes Excel lock files", async () => {
  const files = ["Root/a.html", "Root/sub/b.XLS", "Root/~$c.xlsx", "Root/c.zip", "Root/d.xlsm"].map((path) => ({ name: path.split("/").at(-1), webkitRelativePath: path }));
  assert.deepEqual(sourcesFromFiles(files).map((f) => f.name), ["a.html", "d.xlsm", "b.XLS"]);
  assert.deepEqual(sourcesFromFiles(files, { recursive: false }).map((f) => f.name), ["a.html", "d.xlsm"]);
  const file = { kind: "file", getFile: async () => ({}) };
  const root = directory("Root", { "a.html": file, sub: directory("sub", { "b.xls": file }), "skip.zip": file });
  assert.deepEqual((await sourcesFromDirectory(root)).map((s) => s.path), ["Root/a.html", "Root/sub/b.xls"]);
  assert.equal((await sourcesFromDirectory(root, { recursive: false })).length, 1);
});

test("each source gets its own ZIP, with duplicate and existing output names preserved", async () => {
  const writes = new Map(), existing = { "Report.rag.zip": { kind: "file" } };
  const destination = await directoryDestination(directory("out", existing, writes));
  const result = await runRagBatch([source("report.html", "FIRST"), source("report.xlsx", "SECOND")], { readModel: model, createArchive: archive, destination });
  assert.equal(result.exported, 2);
  assert.deepEqual([...writes.keys()], ["report (2).rag.zip", "report (3).rag.zip"]);
  for (const [index, buffer] of [...writes.values()].entries()) {
    const zip = await JSZip.loadAsync(buffer);
    assert.equal(Object.keys(zip.files).length, 2);
    const text = await Object.values(zip.files)[0].async("string");
    assert.match(text, new RegExp(index ? "SECOND" : "FIRST"));
    assert.doesNotMatch(text, new RegExp(index ? "FIRST" : "SECOND"));
  }
  assert.equal(writes.has("Report.rag.zip"), false);
});

test("one bad input is reported and subsequent inputs still export sequentially", async () => {
  const writes = new Map(), order = [];
  const result = await runRagBatch([source("bad.xls"), source("good.html")], { readModel: async (file) => { order.push(file.name); if (file.name === "bad.xls") throw Error("Corrupt file"); return model(file); }, createArchive: archive, destination: await directoryDestination(directory("out", {}, writes)) });
  assert.deepEqual(order, ["bad.xls", "good.html"]);
  assert.equal(result.failed, 1); assert.equal(result.exported, 1); assert.match(result.results[0].error, /Corrupt/);
});

test("Stop during import skips conversion and leaves later files unprocessed", async () => {
  const controller = new AbortController(), writes = new Map();
  const result = await runRagBatch([source("one.html"), source("two.html")], { signal: controller.signal, readModel: (file) => { controller.abort(); return model(file); }, createArchive: () => { throw Error("must not convert"); }, destination: await directoryDestination(directory("out", {}, writes)) });
  assert.equal(result.remaining, 2); assert.equal(result.stopped, true); assert.equal(writes.size, 0);
});

test("Stop during writing completes only the current ZIP", async () => {
  const controller = new AbortController(), written = [];
  const result = await runRagBatch([source("one.html"), source("two.html")], { signal: controller.signal, readModel: model, createArchive: archive,
    destination: { allocateName: (name) => nextRagZipName(name, new Set()), write: async (name) => { controller.abort(); written.push(name); } } });
  assert.equal(result.exported, 1); assert.equal(result.remaining, 1); assert.deepEqual(written, ["one.rag.zip"]);
});

test("output collisions appearing after enumeration never overwrite an existing file", async () => {
  const entries = {}, writes = new Map(), dest = await directoryDestination(directory("out", entries, writes));
  const name = dest.allocateName("same.html"); entries[name] = { kind: "file" };
  await assert.rejects(dest.write(name, new ArrayBuffer(1)), /already exists/);
  assert.equal(writes.size, 0);
});

test("failed writes abort and clean up only the newly created output", async () => {
  let aborted = false, removed = "", created = false;
  const dest = await directoryDestination({ async *entries() {}, async getFileHandle(name, opts) {
    if (!opts?.create) throw new DOMException("not found", "NotFoundError");
    created = true; return { async createWritable() { return { write: async () => { throw Error("disk full"); }, abort: async () => { aborted = true; } }; } };
  }, async removeEntry(name) { removed = name; } });
  await assert.rejects(dest.write("new.rag.zip", new ArrayBuffer(1)), /disk full/);
  assert.ok(created && aborted); assert.equal(removed, "new.rag.zip");
});

test("lost output permission stops the batch without reading the remaining files", async () => {
  let reads = 0;
  const result = await runRagBatch([source("a.html"), source("b.html")], { readModel: (file) => { reads++; return model(file); }, createArchive: archive,
    destination: { allocateName: (name) => nextRagZipName(name, new Set()), write: async () => { throw new DOMException("Permission revoked", "NotAllowedError"); } } });
  assert.equal(reads, 1); assert.equal(result.failed, 1); assert.equal(result.remaining, 1); assert.match(result.fatalError, /revoked/);
});
