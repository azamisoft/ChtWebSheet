#!/usr/bin/env node
// Brings the index (a Dify knowledge base) in line with a design book as it is committed in git.
//
//   DIFY_API_BASE=http://127.0.0.1:8180/v1 DIFY_DATASET_API_KEY=… \
//   node scripts/rag-sync.mjs --repo <git folder> --file <path in the repo> [--dataset <knowledge base>] [--to <rev>]
//                             [--language ja] [--dry-run] [--check] [--json]
//
// The index keeps one thing about a book: the commit its chunks were made from (and by which export rules). When
// that is the book's commit, there is nothing to do. When it is not, the two versions are read from git and compared
// unit by unit (scripts/rag-diff.mjs), and only the units that were added, removed or modified are written.
// Nothing else is kept anywhere: a chunk is found again by its text (src/rag-export/sync-plan.js).
//
// A change counts once it is committed: the book is read from git, never from the folder or a browser. The version
// is written last, after the index was read back and holds exactly the units of the commit; a run that stopped
// half-way is finished by running it again. --dataset defaults to the folder's name. --check compares the index with
// the commit even when the versions agree. A book that is no longer in the commit is taken out of the index.
import path from "node:path";
import { pathToFileURL } from "node:url";
import { compareUnits } from "../src/rag-export/compare.js";
import { linesOf, planLines, planSync } from "../src/rag-export/sync-plan.js";
import { commitOf, exporterId, fileAt, lastCommitOf, uncommitted, unitsAt } from "./rag-diff.mjs";
import { DifyIndex } from "./rag-sync-dify.mjs";

const LANGUAGES = { ja: "Japanese", zh: "Chinese", en: "English" };

function hasCommit(repo, rev) {
  try { commitOf(repo, rev); return true; } catch { return false; }
}

const counts = (changes) => ({ added: changes.added.length, removed: changes.removed.length, modified: changes.modified.length, relocated: changes.relocated.length, unchanged: changes.unchanged });

/**
 * One book. index: a DifyIndex (or anything with its methods). Returns what was found and done:
 * {file, dataset, from, to, exporter, action, git, compared, plan, drift, verified, uncommitted}
 * action: "current" (nothing to do), "added", "updated", "planned" (dry run), "removed", "absent".
 */
export async function syncBook({ repo, file, to = "HEAD", language = "ja", dataset: datasetName, index, dryRun = false, check = false }) {
  const name = file.split(path.sep).join("/");
  const exporter = exporterId();
  const present = fileAt(repo, name, commitOf(repo, to));
  const target = present ? lastCommitOf(repo, name, to) : null;
  const dataset = await index.dataset(datasetName, { create: present && !dryRun });
  let doc = dataset ? await index.document(dataset.id, name) : null;
  const result = { file: name, dataset: datasetName, from: doc?.version.commit || null, to: target, exporter, uncommitted: uncommitted(repo, name) };

  if (!present) {
    if (doc && !dryRun) await index.removeDocument(dataset.id, doc.id);
    return { ...result, action: doc ? (dryRun ? "planned" : "removed") : "absent", removeDocument: Boolean(doc) };
  }
  if (doc && doc.form !== "hierarchical_model") throw new Error(`the document ${name} in ${datasetName} was not made by this tool (its chunks are not parent-child)`);
  if (doc && doc.version.commit === target && doc.version.exporter === exporter && !check) return { ...result, action: "current" };

  const units = unitsAt({ repo, file: name, commit: target, language });
  // git says what changed only when the index names the commit it holds, these export rules made it, and git has it.
  let changes = null;
  let compared = "the book is not in the index yet";
  if (doc?.version.commit) {
    if (doc.version.exporter !== exporter) compared = "the index was made by other export rules; it is compared by its contents";
    else if (!hasCommit(repo, doc.version.commit)) compared = "the commit the index names is not in this folder; it is compared by its contents";
    else { changes = compareUnits(unitsAt({ repo, file: name, commit: doc.version.commit, language }) || [], units); compared = ""; }
  }
  const isNew = !doc;
  if (isNew && !dryRun) doc = await index.createDocument(dataset.id, name, { language: LANGUAGES[language] || "English" });
  const records = doc ? await index.records(dataset.id, doc.id) : [];
  const plan = planSync(units, records, changes);
  const lineCount = (list, side) => list.reduce((n, item) => n + item[side].length, 0);
  Object.assign(result, {
    git: changes ? counts(changes) : null, compared, drift: plan.drift,
    plan: { create: plan.create.length, update: plan.update.length, remove: plan.remove.length, keep: plan.keep,
      linesAdded: lineCount(plan.lines, "add") + plan.create.reduce((n, unit) => n + linesOf(unit).length, 0), linesRemoved: lineCount(plan.lines, "remove") },
    changed: { create: plan.create.map((unit) => unit.key), update: plan.update.map((item) => item.unit.key), lines: plan.lines.map((item) => item.unit.key), remove: plan.remove.map((record) => record.text.slice(0, 80)) },
  });
  if (dryRun) return { ...result, action: "planned" };

  for (const { record, unit } of plan.update) await index.setText(dataset.id, doc.id, record.id, unit.body);
  const fixes = [...plan.lines];
  for (const record of await index.addUnits(dataset.id, doc.id, plan.create, linesOf)) {
    const { add, remove } = planLines(linesOf(record.unit), record.lines);
    if (add.length || remove.length) fixes.push({ record, add, remove });
  }
  for (const { record, add, remove } of fixes) {
    for (const line of remove) await index.removeLine(dataset.id, doc.id, record.id, line.id);
    for (const text of add) await index.addLine(dataset.id, doc.id, record.id, text);
  }
  for (const record of plan.remove) await index.removeRecord(dataset.id, doc.id, record.id);

  // Read back: the index has to hold exactly the units of the commit before it is said to.
  const after = planSync(units, await index.records(dataset.id, doc.id));
  if (after.keep !== units.length || after.remove.length) {
    throw new Error(`after the sync the index does not hold the units of ${target.slice(0, 7)}: missing ${after.create.length}, extra ${after.remove.length}, with other lines ${after.lines.length}. The version was not written; run it again.`);
  }
  await index.setVersion(dataset.id, doc.id, { commit: target, exporter });
  return { ...result, action: isNew ? "added" : "updated", verified: { units: units.length, lines: units.reduce((n, unit) => n + linesOf(unit).length, 0) } };
}

function report(result) {
  const head = `${result.file}  ${result.from ? result.from.slice(0, 7) : "(not indexed)"} -> ${result.to ? result.to.slice(0, 7) : "(not in the commit)"}  exporter ${result.exporter.slice(0, 12)}  index ${result.dataset}`;
  const lines = [head];
  if (result.action === "current") lines.push("the index holds this version: nothing to do");
  else if (result.action === "absent") lines.push("the book is neither in the commit nor in the index");
  else if (result.action === "removed") lines.push("the book is not in the commit: its document was taken out of the index");
  else if (result.removeDocument) lines.push("the book is not in the commit: its document would be taken out of the index");
  else {
    lines.push(result.git ? `by git: added ${result.git.added}, removed ${result.git.removed}, modified ${result.git.modified}, relocated ${result.git.relocated}, unchanged ${result.git.unchanged}` : `by git: not compared (${result.compared})`);
    const p = result.plan;
    lines.push(`${result.action === "planned" ? "to do in" : "done in"} the index: created ${p.create}, updated ${p.update}, removed ${p.remove}, kept ${p.keep}; lines added ${p.linesAdded}, removed ${p.linesRemoved}`);
    lines.push(...result.changed.create.map((key) => `+ ${key}`), ...result.changed.update.map((key) => `~ ${key}`),
      ...result.changed.lines.filter((key) => !result.changed.update.includes(key)).map((key) => `~ ${key}  (lines)`), ...result.changed.remove.map((text) => `- ${JSON.stringify(text)}`));
    if (result.drift) lines.push("note: the index did not hold what its version says; it was compared by its contents and brought in line");
    if (result.verified) lines.push(`read back: ${result.verified.units} units, ${result.verified.lines} lines; version ${result.to.slice(0, 7)} written`);
  }
  if (result.uncommitted) lines.push(`note: ${result.file} has changes that are not committed; they are not part of this`);
  return lines.join("\n");
}

async function main(argv) {
  const options = {};
  for (let i = 0; i < argv.length; i++) {
    const name = argv[i].replace(/^--/, "");
    if (["json", "dry-run", "check"].includes(name)) options[name.replace("dry-run", "dryRun")] = true;
    else if (["repo", "file", "dataset", "to", "language"].includes(name) && argv[i + 1] !== undefined) options[name] = argv[++i];
    else throw new Error(`unknown argument ${argv[i]}`);
  }
  if (!options.repo || !options.file) throw new Error("usage: rag-sync.mjs --repo <git folder> --file <path in the repo> [--dataset <knowledge base>] [--to <rev>] [--language ja] [--dry-run] [--check] [--json]");
  const index = new DifyIndex({ base: process.env.DIFY_API_BASE, key: process.env.DIFY_DATASET_API_KEY });
  const { json, ...rest } = options;
  const result = await syncBook({ ...rest, dataset: options.dataset || path.basename(path.resolve(options.repo)), index });
  console.log(json ? JSON.stringify(result) : report(result));
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  main(process.argv.slice(2)).catch((error) => { console.error(error.message); process.exit(1); });
}

export { report };
