// Checks that cws-agent/dist/api, the tree that is deployed, is the current
// source and nothing else:
//   1. every file under cws-agent/api is in the build, byte for byte;
//   2. the build holds nothing else, apart from the access rules that the build
//      writes (.htaccess), and those are exactly the rules of the build script;
//   3. the build holds only files and directories (no links);
//   4. the build holds no test file;
//   5. no built PHP file contains code that serves tests rather than requests;
//   6. no cws_* function is defined in two files: the second would stand in
//      for the first, depending on which file is loaded first.
// A source tree that is missing or empty fails: nothing can be compared with it.
// Usage: node scripts/check-cws-api-build.mjs [sourceApiDir builtApiDir]
// With the same directory given twice, only that tree is scanned (4 to 6).
import { readdir, readFile } from 'node:fs/promises';
import { resolve, relative, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { apiAccessRules } from '../cws-agent/scripts/api-access-rules.mjs';
const root = fileURLToPath(new URL('../', import.meta.url));
const [sourceArg, builtArg] = process.argv.slice(2);
const source = resolve(sourceArg ?? resolve(root, 'cws-agent/api'));
const built = resolve(builtArg ?? resolve(root, 'cws-agent/dist/api'));
const scanOnly = source === built;

// A path with a part named test or tests ("test/", "_test_seams.php",
// "login.test.php"), or one of the endpoint test helpers.
const testFileName = /(^|[\/_.-])tests?([\/_.-]|$)|(^|\/)endpoint-(child|runner)\.php$/i;
// Code that only a test can use: settings and helpers named for tests, a
// request body taken from standard input, an injected database or mail outbox,
// and anything that loads the test helpers.
const testOnlyCode = [
  [/\bCWS_TEST_\w*/, 'test-only setting'],
  [/\bcws_test_\w*/, 'test helper'],
  [/php:\/\/stdin|\bSTDIN\b/, 'input taken from standard input'],
  [/\$testDatabase\b|\bcws_mail_test_outbox\b|\bcws_request_body_source\b/, 'test seam'],
  [/\btest\/helpers\b|\bendpoint-(?:child|runner)\.php/, 'test helper file'],
];
// Not a failure, but worth seeing: a branch taken only from the command line never runs on the server.
const commandLineBranch = /PHP_SAPI\s*={2,3}\s*['"]cli['"]|php_sapi_name\(\)\s*={2,3}\s*['"]cli['"]/;
const functionDefinition = /\bfunction\s+&?\s*(cws_\w+)\s*\(/gi;
const typeBody = /\b(?:class|interface|trait|enum)\s+\w+[^{;]*\{/gi;
const phpFile = /\.(?:php\d?|phtml|inc)$/i;
// The Finder's folder metadata. The build does not copy it and the uploader does not send it.
const ignored = name => name.split('/').pop() === '.DS_Store';

// Every entry below dir: files by relative path, and whatever is neither a
// file nor a directory (a link, a socket), which can stand for anything.
async function entriesUnder(dir, base = dir, found = { files: [], other: [] }) {
  for (const entry of await readdir(dir, { withFileTypes: true })) {
    const path = join(dir, entry.name);
    const name = relative(base, path).split('\\').join('/');
    if (entry.isDirectory()) await entriesUnder(path, base, found);
    else if (entry.isFile()) found.files.push(name);
    else found.other.push(name);
  }
  return found;
}
// PHP source with the content of comments, strings and heredocs blanked, so
// that only code is searched. Line breaks stay where they were.
function codeOnly(text) {
  const blank = part => part.replace(/[^\n]/g, ' ');
  let out = '';
  for (let at = 0; at < text.length;) {
    const rest = text.slice(at);
    const heredoc = rest.match(/^<<<[ \t]*(['"]?)([A-Za-z_]\w*)\1\n/);
    if (heredoc) {
      const end = rest.slice(heredoc[0].length - 1).match(new RegExp('\\n[ \\t]*' + heredoc[2] + '\\b'));
      const length = end ? heredoc[0].length - 1 + end.index + end[0].length : rest.length;
      out += blank(rest.slice(0, length)); at += length;
    } else if (rest.startsWith('/*')) {
      const end = rest.indexOf('*/', 2); const length = end < 0 ? rest.length : end + 2;
      out += blank(rest.slice(0, length)); at += length;
    } else if (rest.startsWith('//') || (rest[0] === '#' && rest[1] !== '[')) {
      const end = rest.indexOf('\n'); const length = end < 0 ? rest.length : end;
      out += blank(rest.slice(0, length)); at += length;
    } else if (rest[0] === "'" || rest[0] === '"') {
      let end = 1;
      while (end < rest.length && rest[end] !== rest[0]) end += rest[end] === '\\' ? 2 : 1;
      const length = Math.min(rest.length, end + 1);
      out += rest[0] + blank(rest.slice(1, length - 1)) + (length > 1 ? rest[length - 1] : ''); at += length;
    } else { out += rest[0]; at += 1; }
  }
  return out;
}
// The functions a PHP file defines outside classes: [name, line].
function definedFunctions(text) {
  const code = codeOnly(text.replace(/\r\n?/g, '\n'));
  const inside = [];
  for (const match of code.matchAll(typeBody)) {
    let depth = 1, at = match.index + match[0].length;
    for (; at < code.length && depth > 0; at++) depth += code[at] === '{' ? 1 : code[at] === '}' ? -1 : 0;
    inside.push([match.index, at]);
  }
  return [...code.matchAll(functionDefinition)].filter(match => !inside.some(([from, to]) => match.index > from && match.index < to))
    .map(match => [match[1].toLowerCase(), code.slice(0, match.index).split('\n').length]);
}
const digest = data => createHash('sha256').update(data).digest('hex');
const same = async (left, right) => {
  try { return digest(await readFile(left)) === digest(await readFile(right)); } catch { return false; }
};

const sourceTree = await entriesUnder(source).catch(() => null) ?? { files: [], other: [], unreadable: true };
const builtTree = await entriesUnder(built).catch(() => ({ files: [], other: [] }));
const sourceFiles = sourceTree.files.filter(name => !ignored(name));
const builtFiles = builtTree.files.filter(name => !ignored(name));

const mismatches = [];
const extra = [];
const rules = [];
if (!scanOnly) {
  for (const name of sourceFiles) {
    if (!await same(join(source, name), join(built, name))) mismatches.push(name);
  }
  const fromSource = new Set(sourceFiles);
  for (const name of builtFiles) {
    if (!fromSource.has(name) && name !== '.htaccess') extra.push(name);
  }
  // A source file of that name would be overwritten by the build, so the
  // built file is always the generated one.
  if (!builtFiles.includes('.htaccess')) rules.push('.htaccess is missing: library files and dot-directories would be served.');
  else if (await readFile(join(built, '.htaccess'), 'utf8') !== apiAccessRules()) rules.push('.htaccess differs from the rules the build writes.');
}

const testFiles = [];
const testCode = [];
const commandLine = [];
const definitions = new Map();
for (const name of builtFiles) {
  if (testFileName.test(name)) testFiles.push(name);
  if (!phpFile.test(name)) continue;
  const text = await readFile(join(built, name), 'utf8');
  text.split(/\r\n?|\n/).forEach((line, index) => {
    for (const [pattern, label] of testOnlyCode) {
      const match = line.match(pattern);
      if (match) testCode.push(`${name}:${index + 1}: ${label} (${match[0]})`);
    }
    if (commandLineBranch.test(line)) commandLine.push(`${name}:${index + 1}`);
  });
  // One place per file: alternatives inside one file are that file's own business.
  const first = new Map(definedFunctions(text).reverse());
  for (const [defined, line] of first) definitions.set(defined, [...(definitions.get(defined) || []), `${name}:${line}`]);
}
const duplicates = [...definitions].filter(([, places]) => places.length > 1).map(([name, places]) => `${name}: ${places.join(', ')}`);
const noSource = sourceTree.unreadable || !sourceFiles.length ? [source] : [];
const links = builtTree.other;

const failures = [
  [noSource, 'CWS API source not found or empty: there is nothing to compare the build with.'],
  [mismatches, `CWS API build is stale (${mismatches.length} files). Run npm --prefix cws-agent run build before deployment.`],
  [extra, `CWS API build contains files the source does not have (${extra.length}). Run npm --prefix cws-agent run build before deployment.`],
  [rules, 'CWS API build does not carry the access rules of the build script.'],
  [links, `CWS API build contains entries that are neither files nor directories (${links.length}). They must not be deployed.`],
  [testFiles, `CWS API build contains test files (${testFiles.length}). They must not be deployed.`],
  [testCode, `CWS API build contains test-only code (${testCode.length} lines). Keep it under cws-agent/test.`],
  [duplicates, `CWS API build defines functions in more than one file (${duplicates.length}). One definition would silently replace the other.`],
].filter(([found]) => found.length);
for (const [found, message] of failures) console.error(`${message}\n${found.join('\n')}`);

if (failures.length) process.exitCode = 1;
else {
  console.log(`CWS API build matches all ${sourceFiles.length} source files and contains no test files or test-only code.`);
  if (commandLine.length) console.log(`Note: command-line-only branches in the build (never taken on the server): ${commandLine.join(', ')}`);
}
