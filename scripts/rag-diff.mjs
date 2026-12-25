#!/usr/bin/env node
// What changed in a design book between two commits, as retrieval units.
//
//   node scripts/rag-diff.mjs --repo <git folder> --file <path in the repo> [--from <rev>] [--to <rev>] [--language ja] [--json]
//
// A change counts once it is committed: both versions are read from git, never from the folder or a browser.
// --to defaults to HEAD. Without --from (a book that is not indexed yet) every unit is added. git cannot say which
// units changed: a CWS file keeps its workbook as one line of JSON. So both versions are exported and their units
// compared (src/rag-export/compare.js): added, removed, modified (to be indexed again), relocated (the same text at
// another place). Only the units named there need to go to an index that holds the --from version.
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { modelFromHtml } from "../src/rag-export/units.js";
import { createRagExport, ragBaseName } from "../src/rag-export/export.js";
import { compareUnits } from "../src/rag-export/compare.js";

const git = (repo, args) => execFileSync("git", ["-C", repo, ...args], { encoding: "utf8", maxBuffer: 1 << 30, stdio: ["ignore", "pipe", "pipe"] });

/** The commit a revision names, as its full hash. */
export function commitOf(repo, rev) {
  try { return git(repo, ["rev-parse", "--verify", "--quiet", `${rev}^{commit}`]).trim(); }
  catch { throw new Error(`${rev} is not a commit of ${repo}`); }
}

/** The newest commit, at or before a revision, that changed the file: the version of the file there. Null when it never had the file. */
export function lastCommitOf(repo, file, rev = "HEAD") {
  const name = file.split(path.sep).join("/");
  return git(repo, ["log", "-1", "--format=%H", commitOf(repo, rev), "--", name]).trim() || null;
}

/** Whether the file is in a commit. */
export function fileAt(repo, file, commit) {
  try { git(repo, ["cat-file", "-e", `${commit}:${file.split(path.sep).join("/")}`]); return true; }
  catch { return false; }
}

/** Whether the file has changes that are not committed (they are not part of any version). */
export function uncommitted(repo, file) {
  return git(repo, ["status", "--porcelain", "--", file]).trim() !== "";
}

/**
 * What the export rules are, as one value: the hash of the files that make the units. Units of two versions can be
 * compared only when the same rules made both; an index that holds units of other rules has to be compared with
 * what it holds, not with an export of its commit made now.
 */
export function exporterId() {
  const dir = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "src", "rag-export");
  const hash = createHash("sha256");
  for (const name of ["units.js", "recognition.js", "messages.js", "export.js"]) hash.update(name).update("\0").update(fs.readFileSync(path.join(dir, name))).update("\0");
  return hash.digest("hex");
}

/** The units of the file as committed at a commit, as the export writes them; null when the commit has no such file. */
export function unitsAt({ repo, file, commit, language = "ja" }) {
  const name = file.split(path.sep).join("/");
  if (!fileAt(repo, name, commit)) return null;
  const model = modelFromHtml(git(repo, ["show", `${commit}:${name}`]));
  const exported = createRagExport(model, { baseName: ragBaseName(name), language });
  return exported.files[0].content.split("\n").filter(Boolean).map((line) => JSON.parse(line));
}

/** The changes of one file between two commits (from: null for a file that is not indexed yet). */
export function diffRevisions({ repo, file, from = null, to = "HEAD", language = "ja" }) {
  const toCommit = commitOf(repo, to);
  const fromCommit = from ? commitOf(repo, from) : null;
  const after = unitsAt({ repo, file, commit: toCommit, language });
  const before = fromCommit ? unitsAt({ repo, file, commit: fromCommit, language }) : null;
  if (!after && !before) throw new Error(`${file} is in neither commit`);
  const changes = compareUnits(before || [], after || []);
  return {
    file: file.split(path.sep).join("/"), doc: ragBaseName(file), language, exporter: exporterId(),
    from: fromCommit, to: toCommit, uncommitted: uncommitted(repo, file),
    summary: { added: changes.added.length, removed: changes.removed.length, modified: changes.modified.length, relocated: changes.relocated.length, unchanged: changes.unchanged },
    ...changes,
  };
}

function report(result) {
  const s = result.summary;
  const lines = [
    `${result.file}  ${result.from ? result.from.slice(0, 7) : "(not indexed)"} -> ${result.to.slice(0, 7)}  exporter ${result.exporter.slice(0, 12)}`,
    `added ${s.added}, removed ${s.removed}, modified ${s.modified}, relocated ${s.relocated}, unchanged ${s.unchanged}`,
    ...result.added.map((unit) => `+ ${unit.key}`),
    ...result.removed.map((unit) => `- ${unit.key}`),
    ...result.modified.map((change) => `~ ${change.key}  (${change.changed.join(", ")})`),
  ];
  if (result.uncommitted) lines.push(`note: ${result.file} has changes that are not committed; they are not part of this comparison`);
  return lines.join("\n");
}

function main(argv) {
  const options = {};
  for (let i = 0; i < argv.length; i++) {
    const name = argv[i].replace(/^--/, "");
    if (name === "json") options.json = true;
    else if (["repo", "file", "from", "to", "language"].includes(name) && argv[i + 1] !== undefined) options[name] = argv[++i];
    else throw new Error(`unknown argument ${argv[i]}`);
  }
  if (!options.repo || !options.file) throw new Error("usage: rag-diff.mjs --repo <git folder> --file <path in the repo> [--from <rev>] [--to <rev>] [--language ja] [--json]");
  const result = diffRevisions(options);
  console.log(options.json ? JSON.stringify(result) : report(result));
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  try { main(process.argv.slice(2)); }
  catch (error) { console.error(error.message); process.exit(1); }
}
