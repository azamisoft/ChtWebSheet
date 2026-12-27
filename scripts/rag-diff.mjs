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
//
// The file may also be a ChtWebDoc document (a CWD HTML or CWD JSON): it is told by what it holds, and its units are
// made by ChtWebDoc's own export (its scripts/rag-units.mjs, in the folder CHTWEBDOC_HOME names, by default the
// folder ChtWebDoc beside this one). Units of either product have a key, a body and search lines; everything after
// the export is the same for both.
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

const here = path.dirname(fileURLToPath(import.meta.url));

/** Which product wrote a file: "cwd" for a ChtWebDoc document (CWD HTML or CWD JSON), "cws" for a ChtWebSheet workbook. */
export function kindOf(name, content) {
  if (/data-cwd-format="CWD_HTML"|<meta name="cwd:format" content="CWD_HTML">/.test(String(content).slice(0, 8192))) return "cwd";
  return /\.cwd(\.json)?$/i.test(name) ? "cwd" : "cws";
}

/** The kind of the file as committed at a commit; null when the commit has no such file. */
export function kindAt(repo, file, commit) {
  const name = file.split(path.sep).join("/");
  return fileAt(repo, name, commit) ? kindOf(name, git(repo, ["show", `${commit}:${name}`])) : null;
}

/** ChtWebDoc's command that makes the units of a document. */
function cwdUnits(args, input) {
  const home = process.env.CHTWEBDOC_HOME || path.join(here, "..", "..", "ChtWebDoc");
  const script = path.join(home, "scripts", "rag-units.mjs");
  if (!fs.existsSync(script)) throw new Error(`a ChtWebDoc document needs ChtWebDoc's export: ${script} is not there (CHTWEBDOC_HOME names the ChtWebDoc folder)`);
  try { return execFileSync(process.execPath, [script, ...args], { input: input ?? "", encoding: "utf8", maxBuffer: 1 << 30, stdio: ["pipe", "pipe", "pipe"] }); }
  catch (error) { throw new Error(`ChtWebDoc's export failed: ${String(error.stderr || error.message).trim().split("\n").pop()}`); }
}

const exporters = new Map();

/**
 * What the export rules are, as one value: the hash of the files that make the units. Units of two versions can be
 * compared only when the same rules made both; an index that holds units of other rules has to be compared with
 * what it holds, not with an export of its commit made now. kind: "cws" (a workbook) or "cwd" (a document).
 */
export function exporterId(kind = "cws") {
  if (exporters.has(kind)) return exporters.get(kind);
  let id;
  if (kind === "cwd") id = cwdUnits(["--id"]).trim();
  else {
    const dir = path.join(here, "..", "src", "rag-export");
    const hash = createHash("sha256");
    for (const name of ["units.js", "recognition.js", "messages.js", "export.js"]) hash.update(name).update("\0").update(fs.readFileSync(path.join(dir, name))).update("\0");
    id = hash.digest("hex");
  }
  exporters.set(kind, id);
  return id;
}

/** The units of the file as committed at a commit, as the export writes them; null when the commit has no such file. */
export function unitsAt({ repo, file, commit, language = "ja" }) {
  const name = file.split(path.sep).join("/");
  if (!fileAt(repo, name, commit)) return null;
  const content = git(repo, ["show", `${commit}:${name}`]);
  const lines = kindOf(name, content) === "cwd"
    ? cwdUnits(["--name", name, "--language", language], content)
    : createRagExport(modelFromHtml(content), { baseName: ragBaseName(name), language }).files[0].content;
  // A unit with nothing to search for (a picture nothing describes) cannot be found, and is not indexed.
  return lines.split("\n").filter(Boolean).map((line) => JSON.parse(line)).filter((unit) => (unit.search || []).some((line) => String(line).trim()));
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
    file: file.split(path.sep).join("/"), doc: ragBaseName(file), language, exporter: exporterId(kindAt(repo, file, after ? toCommit : fromCommit)),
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
