import assert from "node:assert/strict";
import { test, before, after } from "node:test";
import { JSDOM } from "jsdom";
const originalParser = globalThis.DOMParser;
before(() => {
  globalThis.DOMParser = new JSDOM("").window.DOMParser;
});
after(() => {
  if (originalParser) globalThis.DOMParser = originalParser;
  else delete globalThis.DOMParser;
});
import { imageWork } from "../../src/modules/workbook/image-work.js";
import { cycleComponents, connectIterationRanges } from "../../src/modules/formula/iterations.js";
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
  assert.deepEqual(run("Table.Join(" + keys + ",JoinKind.RightAnti)"), [["C", 27, "other"]]);
  assert.deepEqual(run("Table.Join(" + keys + ",7)"), lookup.rows.slice(0, 3));
  assert.deepEqual(run("Table.ReverseRows(Table.LastN(Source,2))"), t.rows.slice(1).reverse());
  assert.deepEqual(run("EVALUATE TOPN(1,T,T[Year],DESC)", "DAX"), t.rows.slice(1));
  assert.deepEqual(run("EVALUATE TOPN(1,T,T[Year],DESC,T[Qty],ASC)", "DAX"), [t.rows[2]]);
  assert.deepEqual(run("EVALUATE EXCEPT(UNION(T,T),FILTER(T,T[Qty]>2))", "DAX"), [t.rows[0], t.rows[0]]);
  assert.deepEqual(run("Table.RemoveLastN(Source,2)"), t.rows.slice(0, 1));
  assert.deepEqual(run("Table.LastN(Source,0)"), []);
  assert.deepEqual(run("EVALUATE TOPN(0,T,T[Year])", "DAX"), []);
  assert.deepEqual(run("EVALUATE INTERSECT(UNION(T,T),FILTER(T,T[Qty]=4))", "DAX"), [t.rows[1], t.rows[1]]);
  assert.throws(() => run("EVALUATE TOPN(1,T,T[Qty],2)", "DAX"));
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

test("Composite relationship keys keep grain, typed blanks and pinned labels after reorder", () => {
  const range = { top: 1, left: 1, bottom: 4, right: 3 };
  const model = {
    sheets: [
      { rowCount: 12, colCount: 12, tables: ["Orders", "Price", "Dept"].map((name) => ({ name, range })) },
    ],
  };
  const rel = (sourceColumn, targetColumn) => ({
    source: "Orders",
    target: "Price",
    sourceColumn,
    targetColumn,
  });
  restoreRelationships(model, [rel("Code", "ID"), rel("Area", "Region")]);
  const grid = [
    ["Region", "ID", "Unit"],
    ["A", 1, 22],
    ["B", 1, 31],
    ["B", "1", 42],
  ];
  const run = (modelEdges) => {
    const headers = ["Code", "Area"],
      rows = [
        [1, "b"],
        [1, "A"],
        ["1", "B"],
        [1, null],
      ];
    const edges = projectModel(
      model,
      { sourceTable: "Orders", modelEdges },
      headers,
      rows,
      (_, r, c) => grid[r - 1][c - 1],
    );
    return { headers, rows, edges };
  };
  const joined = run();
  assert.deepEqual(
    joined.rows.map((r) => r.at(-1)),
    [31, 22, 42, null],
  );
  assert.equal(joined.headers.length, 5);
  for (const r of grid) [r[0], r[2]] = [r[2], r[0]];
  assert.deepEqual(run(joined.edges), joined);
  model.relationships[1].active = false;
  const failed = run(joined.edges);
  assert.equal(failed.edges, null);
  assert.equal(failed.headers.length, 2);
  assert.ok(failed.rows.every((r) => r.length === 2));
});

test("Whole columns and overlapping ranges connect only cycle candidates within each sheet", () => {
  const nodes = new Map();
  for (let row = 0; row < 5000; row++)
    for (const sheet of [1, 2]) {
      const at = { sheet, row: row * 200, col: row % 2 };
      nodes.set([sheet, at.row, at.col].join(":"), { at, deps: new Set() });
    }
  const ref = { start: { sheet: 1, row: 0, col: 1 }, end: { sheet: 1, row: 1048575, col: 1 } };
  connectIterationRanges(nodes, (at) => (at.row === 0 ? [ref, ref] : []));
  for (const n of nodes.values()) assert.equal(n.deps.size, n.at.row === 0 ? 2500 : 0);
});

for (const kind of ["xls", "xlsb"])
  for (const bookSST of [false, true]) {
    test(kind + " preserves other sheets and shared strings across mixed edits, SST=" + bookSST, async () => {
      const book = XLSX.utils.book_new(),
        model = { sheets: [{ name: "First" }, { name: "Second" }] };
      for (const sheet of model.sheets)
        XLSX.utils.book_append_sheet(
          book,
          XLSX.utils.aoa_to_sheet([
            ["品名", "東京", 2],
            ["共有", "大阪", 6],
          ]),
          sheet.name,
        );
      const original = XLSX.write(book, { bookType: kind, type: "buffer", bookSST });
      const blob = new Blob([original]);
      const text = kind === "xls" ? (bookSST ? "大阪" : "京都") : "横浜と東京".repeat(50);
      const input = [
        [
          ["1:2", { before: "東京", after: text }],
          ["2:3", { before: 6, after: 7.5 }],
        ],
        [],
      ].map((a) => new Map(a));
      const result = await patchBinary(XLSX, blob, kind, model, input);
      assert.ok(result);
      const output = XLSX.read(result, { type: "array" });
      assert.equal(output.Sheets.First.B1.v, text);
      assert.equal(output.Sheets.Second.B1.v, "東京");
      assert.equal(output.Sheets.First.B2.v, "大阪");
      assert.equal(output.Sheets.First.C2.v, 7.5);
      if (kind === "xls" && bookSST) {
        input[0].set("1:2", { before: "東京", after: "上野" });
        assert.equal(await patchBinary(XLSX, blob, kind, model, input), undefined);
      }
      assert.ok(Buffer.from(await blob.arrayBuffer()).equals(original));
    });
  }

test("Image reuse distinguishes raster size, retries failed work and expires per save", async () => {
  const cache = new Map();
  let count = 0;
  const get = (map, w) => imageWork(map, "img", { width: w, height: 10 }, async () => ++count);
  assert.deepEqual(await Promise.all([get(cache, 5), get(cache, 5), get(cache, 6)]), [1, 1, 2]);
  assert.equal(await get(new Map(), 5), 3);
  await assert.rejects(
    imageWork(cache, "img", { width: 7, height: 10 }, async () => {
      throw Error("decode failed");
    }),
  );
  assert.equal(await get(cache, 7), 4);
});

test("XLSB follows worksheet relationship IDs when file numbers differ from visible tab order", async () => {
  const book = XLSX.utils.book_new();
  for (const [i, name] of ["Main", "Sheet 2"].entries())
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([[i + 1], ["共有"]]), name);
  const zip = await JSZip.loadAsync(XLSX.write(book, { bookType: "xlsb", type: "buffer", bookSST: true }));
  const path = "xl/_rels/workbook.bin.rels";
  zip.file(
    path,
    (await zip.file(path).async("text")).replace(/sheet([12])\.bin/g, (_, n) => "sheet" + (3 - n) + ".bin"),
  );
  const original = await zip.file("xl/worksheets/sheet1.bin").async("nodebuffer");
  const model = { sheets: book.SheetNames.map((name) => ({ name })) };
  const changes = [
    new Map([
      ["1:1", { before: 2, after: 33 }],
      ["2:1", { before: "共有", after: "変更" }],
    ]),
    new Map(),
  ];
  const result = await patchBinary(
    XLSX,
    new Blob([await zip.generateAsync({ type: "nodebuffer" })]),
    "xlsb",
    model,
    changes,
  );
  assert.ok(result);
  const edited = XLSX.read(result, { type: "array" });
  assert.equal(edited.Sheets.Main.A1.v, 33);
  assert.equal(edited.Sheets.Main.A2.v, "変更");
  assert.equal(edited.Sheets["Sheet 2"].A1.v, 1);
  assert.equal(edited.Sheets["Sheet 2"].A2.v, "共有");
  assert.deepEqual(
    await (await JSZip.loadAsync(result)).file("xl/worksheets/sheet1.bin").async("nodebuffer"),
    original,
  );
});
test("BIFF8 edits follow fragmented FAT chains without repacking the other sectors", async () => {
  const book = XLSX.utils.book_new();
  const data = Array.from({ length: 200 }, (_, i) => [i + 1, "item-" + i]);
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(data), "Data");
  const bytes = Buffer.from(XLSX.write(book, { bookType: "xls", type: "buffer" }));
  const stream = XLSX.CFB.find(XLSX.CFB.read(bytes, { type: "buffer" }), "/Workbook");
  const fat = (bytes.readUInt32LE(76) + 1) * 512;
  const a = stream.start,
    b = bytes.readUInt32LE(fat + 4 * a),
    c = bytes.readUInt32LE(fat + 4 * b),
    d = bytes.readUInt32LE(fat + 4 * c);
  const block = (i) => bytes.subarray((i + 1) * 512, (i + 2) * 512);
  const original = Buffer.from(block(b));
  block(b).set(block(c));
  block(c).set(original);
  bytes.writeUInt32LE(c, fat + 4 * a);
  bytes.writeUInt32LE(b, fat + 4 * c);
  bytes.writeUInt32LE(d, fat + 4 * b);
  assert.equal(XLSX.read(bytes, { type: "buffer" }).Sheets.Data.A25.v, 25);
  const result = await patchBinary(XLSX, new Blob([bytes]), "xls", { sheets: [{ name: "Data" }] }, [
    new Map([["25:1", { before: 25, after: 72 }]]),
  ]);
  assert.ok(result);
  const output = XLSX.read(result, { type: "array" }).Sheets.Data;
  assert.equal(output.A25.v, 72);
  assert.equal(output.B200.v, "item-199");
  assert.equal(result.length, bytes.length);
  assert.ok(result.filter((v, j) => v !== bytes[j]).length <= 8);
});
