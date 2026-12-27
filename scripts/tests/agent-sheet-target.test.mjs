// The sheet an Agent operation is applied to. The server validates, reviews and
// records operations by sheet name, so the host must resolve a target the same
// way: when an operation carries both a name and an index, the name decides.
// Runs the real resolvers of src/modules/agent/normalization.js (no browser).
import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const source = readFileSync(new URL("../../src/modules/agent/normalization.js", import.meta.url), "utf8");
function fn(name) {
  const match = new RegExp(`^function ${name}\\(`, "m").exec(source);
  assert.ok(match, name);
  const rest = source.slice(match.index + 10);
  const end = /^(?:async function |function |export )/m.exec(rest);
  return source.slice(match.index, end ? match.index + 10 + end.index : source.length);
}
const REAL = [
  "cwsAgentNamedSheetIndex", "cwsAgentSheetIndexForOp", "cwsAgentTargetSheetIndexForOp",
  "cwsAgentSheetVisibilityTargetIndexForOp", "cwsAgentSheetIndexByName", "cwsAgentSheetNameText", "cwsAgentInteger",
];

function host(names, activeSheetIndex = 0) {
  const context = { state: { model: { sheets: names.map((name) => ({ name })) }, activeSheetIndex } };
  vm.createContext(context);
  vm.runInContext(`${REAL.map(fn).join("\n")}\nthis.api = { ${REAL.join(", ")} };`, context);
  return context.api;
}

test("a sheet name wins over a conflicting index", () => {
  const api = host(["Summary", "Data", "Archive"]);
  assert.equal(api.cwsAgentSheetIndexForOp({ sheetName: "Data", sheetIndex: 2 }), 1);
  assert.equal(api.cwsAgentSheetIndexForOp({ sheetIndex: 2 }, "Data"), 1, "a sheet-qualified address names the target too");
  assert.equal(api.cwsAgentTargetSheetIndexForOp({ sheetName: "Data", sheetIndex: 0 }), 1);
  assert.equal(api.cwsAgentTargetSheetIndexForOp({ targetSheetName: "Archive", sheetIndex: 0 }), 2);
  assert.equal(api.cwsAgentSheetVisibilityTargetIndexForOp({ name: "Archive", sheetIndex: 0 }, false), 2);
});

test("the index still decides when no sheet has the name, or no name is given", () => {
  const api = host(["Summary", "Data", "Archive"], 1);
  assert.equal(api.cwsAgentSheetIndexForOp({ sheetIndex: 2 }), 2);
  assert.equal(api.cwsAgentSheetIndexForOp({ sheetName: "Renamed since", sheetIndex: 2 }), 2);
  assert.equal(api.cwsAgentTargetSheetIndexForOp({ sheetName: "Sheet1", sheetIndex: 0 }), 0, "first sheet of a new workbook, whatever it is called");
  assert.equal(api.cwsAgentSheetVisibilityTargetIndexForOp({ sheetIndex: 2 }, false), 2);
});

test("an operation without a usable target keeps the documented fallbacks", () => {
  const api = host(["Summary", "Data"], 1);
  assert.equal(api.cwsAgentSheetIndexForOp({}), 1, "content operations default to the active sheet");
  assert.equal(api.cwsAgentSheetIndexForOp({ sheetName: "Missing" }), -1, "a sheet that is named and not there never becomes a write into the active one");
  assert.equal(api.cwsAgentTargetSheetIndexForOp({ sheetName: "Missing" }), -1, "a structure operation never guesses a sheet");
  assert.equal(api.cwsAgentTargetSheetIndexForOp({}), 1);
  assert.equal(api.cwsAgentSheetVisibilityTargetIndexForOp({}, false), -1);
  assert.equal(api.cwsAgentSheetVisibilityTargetIndexForOp({}, true), 1);
});

test("an index and a name of different key families are not paired", () => {
  const api = host(["Summary", "Data", "Archive"]);
  // The helper itself only ever sees one family; an empty name leaves the index alone.
  assert.equal(api.cwsAgentNamedSheetIndex(2, ""), 2);
  assert.equal(api.cwsAgentNamedSheetIndex(null, ""), null);
  assert.equal(api.cwsAgentNamedSheetIndex(2, "Data"), 1);
  assert.equal(api.cwsAgentNamedSheetIndex(2, { not: "a name" }), 2);
});
