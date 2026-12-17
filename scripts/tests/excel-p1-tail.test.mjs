import assert from "node:assert/strict";
import { test } from "node:test";
import { cycleComponents } from "../../src/modules/formula/iterations.js";
import { dataExpression } from "../../src/modules/data/query-expressions.js";
import { projectModel, restoreRelationships } from "../../src/modules/workbook/pivot-model.js";
import { rangePermitted, changeRangeGrant } from "../../src/modules/workbook/excel-permissions.js";

test("A 40000-cell dependency graph preserves cycles in dependency order without JS recursion", () => {
  const nodes = Array.from({ length: 40000 }, (_, i) => ({ i, deps: new Set() }));
  for (let i = 1; i < nodes.length; i++) nodes[i].deps.add(nodes[i - 1]);
  nodes[0].deps.add(nodes[1]);
  nodes.at(-1).deps.add(nodes.at(-1));
  const start = performance.now();
  const result = cycleComponents(new Map(nodes.entries()));
  assert.deepEqual(
    result.map((g) => g.map((n) => n.i).sort()),
    [[0, 1], [39999]],
  );
  console.log("SCC 40k ms", Math.round(performance.now() - start));
});
test("Edit grants support disjoint whole rows and columns, invalidate on changes, reject invalid unions and unresolved directory ACLs", () => {
  const r = { ref: "$B:$D $6:$7 K14:J12", lock: { password: "FF" } },
    s = { excelEditRanges: [r] };
  const can = (i, j) => rangePermitted(s, i, j);
  assert.equal(can(1, 2), false);
  changeRangeGrant(s, r);
  assert.deepEqual(
    [can(500, 3), can(6, 20), can(13, 10), can(6, 16385), can(8, 10)],
    [true, true, true, false, false],
  );
  r.ref = "C1:D2";
  assert.equal(can(2, 3), false);
  changeRangeGrant(s, r);
  assert.equal(can(2, 3), true);
  r.lock = { securityDescriptor: "domain" };
  changeRangeGrant(s, r);
  assert.equal(can(2, 3), false);
  r.lock = {};
  r.ref = "B2 A1:B1:C1";
  assert.equal(can(2, 2), false);
});
test("Linked dimensions track column identity through reorder, additions, duplicate keys and relationship removal", () => {
  const range = { top: 1, left: 1, right: 3, bottom: 3 };
  const model = {
    sheets: [
      {
        rowCount: 10,
        colCount: 8,
        tables: [
          { name: "Orders", range },
          { name: "Lookup", range },
        ],
      },
    ],
  };
  const edge = {
    source: "Orders",
    target: "Lookup",
    sourceColumn: "Product",
    targetColumn: "Code",
    labels: ["Code", "Name"],
  };
  restoreRelationships(model, [edge]);
  const source = [
    ["Name", "Extra", "Code"],
    ["a", 1, 42],
    ["b", 2, 99],
  ];
  const run = () => {
    const fields = ["Product"],
      rows = [[99], [42], [15]];
    const edges = projectModel(
      model,
      { sourceTable: "Orders", modelEdges: [edge] },
      fields,
      rows,
      (_, r, c) => source[r - 1][c - 1],
    );
    return { fields, rows, edges };
  };
  assert.deepEqual(run().rows, [
    [99, 99, "b"],
    [42, 42, "a"],
    [15, null, null],
  ]);
  source[2][2] = 42;
  assert.equal(run().edges, null);
  source[2][2] = 99;
  model.relationships[0].active = false;
  restoreRelationships(model, [edge]);
  assert.equal(model.relationships.length, 1);
  assert.equal(run().edges, null);
});
test("M joins, expansion, unpivot and DAX measures with group-local variables re-evaluate on refresh", () => {
  const t = {
    columns: ["City", "Year", "Qty"],
    rows: [
      ["A", 24, 2],
      ["B", 25, 4],
      ["A", 25, 3],
    ],
  };
  const lookup = {
    columns: ["City", "Year", "Name"],
    rows: [
      ["A", 24, "first"],
      ["A", 24, "extra"],
      ["A", 25, "last"],
      ["C", 27, "other"],
    ],
  };
  const run = (expression, language = "M") =>
    dataExpression({ language, expression }, t, (k) => (k === "L" ? lookup : t)).rows;
  const keys = 'Source,{"City","Year"},L,{"City","Year"}';
  const base =
    "let J = Table.NestedJoin(" +
    keys +
    ',"refs",JoinKind.LeftOuter) in Table.ExpandTableColumn(J,"refs",{"Name"},{"Label"})';
  assert.deepEqual(run(base), [
    ["A", 24, 2, "first"],
    ["A", 24, 2, "extra"],
    ["B", 25, 4, null],
    ["A", 25, 3, "last"],
  ]);
  assert.deepEqual(run("Table.Join(" + keys + ",JoinKind.FullOuter)").at(-1), ["C", 27, null, "other"]);
  assert.deepEqual(run('Table.UnpivotOtherColumns(Source,{"City"},"Key","Value")').slice(-2), [
    ["A", "Year", 25],
    ["A", "Qty", 3],
  ]);
  const dax =
    'DEFINE MEASURE T[Sales] = SUM(T[Qty]) EVALUATE SUMMARIZECOLUMNS(T[City], "Total", VAR q = [Sales] RETURN q*2, "Period", SELECTEDVALUE(T[Year],0))';
  assert.deepEqual(run(dax, "DAX"), [
    ["A", 10, 0],
    ["B", 8, 25],
  ]);
  t.rows[0][2] = 8;
  assert.deepEqual(run(dax, "DAX")[0], ["A", 22, 0]);
  assert.throws(() => run('Table.Join(Source,{"City"},L,{"Year","Name"})'));
});

import * as XLSX from "@e965/xlsx";
import JSZip from "jszip";
import { patchBinary } from "../../src/modules/workbook/binary-records.js";
test("XLSB scalar patch preserves a native formula record and unrelated package data or declines the entire patch", async () => {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([[2], [42]]), "Facts");
  const z = await JSZip.loadAsync(XLSX.write(book, { bookType: "xlsb", type: "buffer" }));
  const part = "xl/worksheets/sheet1.bin";
  const original = await z.file(part).async("nodebuffer");
  // Replace A2's RK record with an actual BrtFmlaNum, a PtgInt(42) and its cached value.
  const rk = Buffer.from("020c0000000000000000aa000000", "hex"),
    at = original.indexOf(rk);
  assert.ok(at >= 0);
  const formula = Buffer.from("091d000000000000000000000000000045400000030000001e2a0000000000", "hex");
  z.file(part, Buffer.concat([original.subarray(0, at), formula, original.subarray(at + rk.length)]));
  z.file("customXml/opaque.bin", new Uint8Array([9, 2, 3]));
  const blob = new Blob([await z.generateAsync({ type: "nodebuffer" })]);
  const model = { sheets: [{ name: "Facts" }] },
    changes = [new Map([["1:1", { before: 2, after: 9.25 }]])];
  const result = await patchBinary(XLSX, blob, "xlsb", model, changes);
  assert.ok(result);
  const output = XLSX.read(result, { type: "array" }).Sheets.Facts;
  assert.equal(output.A1.v, 9.25);
  assert.equal(String(output.A2.f), "42");
  const copy = await JSZip.loadAsync(result);
  assert.ok((await copy.file(part).async("nodebuffer")).includes(formula));
  assert.deepEqual(await copy.file("customXml/opaque.bin").async("nodebuffer"), Buffer.from([9, 2, 3]));
  changes[0].set("2:1", { before: 42, after: 43 });
  assert.equal(await patchBinary(XLSX, blob, "xlsb", model, changes), undefined);
});
