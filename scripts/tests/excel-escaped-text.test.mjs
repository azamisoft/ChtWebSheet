import assert from "node:assert/strict";
import test from "node:test";
import Excel from "exceljs";
import JSZip from "jszip";
import { openEditor, saved } from "./helpers/excel-editor.mjs";
import { recalculate } from "./helpers/excel-recalculate.mjs";
import {
  decodeCellText,
  encodeCellText,
  readerSharedStrings,
} from "../../src/modules/workbook/excel-cell-text.js";
import { clipboardField, clipboardRows } from "../../src/modules/editing/clipboard-text.js";

test("Escaped text / character boundaries, overlapping escapes and TSV records", () => {
  const controls = Array.from({ length: 32 }, (_, i) => String.fromCharCode(i)).concat(
    "\x7f",
    "\ufffe",
    "\uffff",
  );
  const pieces = [
    ...controls,
    "_x000d_",
    "_x005F_",
    "_x000D",
    "_x005F",
    "x000D_",
    "_",
    "_x005F_x000D_",
    "x000b_",
    "😄",
    " ",
  ];
  for (const x of pieces)
    for (const y of pieces) {
      const s = x + y,
        raw = encodeCellText(s);
      assert.equal(decodeCellText(raw), s);
      assert.doesNotMatch(raw, /[\x00-\x08\x0b-\x1f\x7f\ufffe\uffff]/);
    }
  assert.equal(encodeCellText("\t\r\n_x000D_"), "\t_x000D_\n_x005F_x000D_");
  assert.equal(encodeCellText("_x0001_x000a_"), "_x005F_x0001_x005F_x000a_");
  assert.equal(
    readerSharedStrings('<t id="_x000d_">_x005f_x000d_ _x000d_</t>'),
    '<t id="_x000d_">_x005F_x000d_ _x000D_</t>',
  );
  const row = ['a"\rb', "\r\na\nb", "\t", "_x000B_", ""];
  const line = row.map(clipboardField).join("\t");
  for (const end of ["\r\n", "\n", "\r"])
    assert.deepEqual(clipboardRows(line + end + line + end), [row, row]);
});

// Stored XML text after entity decoding, and the independent spreadsheet value.
const data = [
  ["甲_x000D_乙", "甲\r乙"],
  ["甲\n乙", "甲\n乙"],
  ["甲_x000D_\n乙", "甲\r\n乙"],
  ["甲_x005F_x000D_乙", "甲_x000D_乙"],
  ["_x005F_x0041_", "_x0041_"],
  ["_x005F_x005F_x000D_", "_x005F\r"],
  ["tab\tX", "tab\tX"],
  ["A_x0001_B", "A\x01B"],
  ["A_x000B_B", "A\x0bB"],
  ["&lt;", "&lt;"],
  ["内_x000D_联", "内\r联"],
  ["太_x000D_字", "太\r字"],
  ["P_x005F_x000D_", "P_x000D_"],
  ["A_x000D_B", "A\rB"],
  ["A_x005F_x000D_B", "A_x000D_B"],
];
const expressions = [
  "LEN(A@)",
  "IFERROR(FIND(CHAR(13),A@),0)",
  "IFERROR(FIND(CHAR(10),A@),0)",
  "CLEAN(A@)",
  'A@&"!"',
  'SUBSTITUTE(A@,CHAR(13),"")',
  "MID(A@,2,1)",
];
async function sample() {
  const book = new Excel.Workbook(),
    sheet = book.addWorksheet("Sales");
  data.forEach((_, i) => {
    const n = i + 1,
      token = "marker" + n + "end";
    sheet.getCell("A" + n).value =
      n === 12
        ? {
            richText: [
              { text: "太", font: { bold: true } },
              { text: token, font: { italic: true } },
            ],
          }
        : n === 13
          ? { text: token, hyperlink: "https://example.org" }
          : n === 14
            ? { formula: '"A"&CHAR(13)&"B"' }
            : n === 15
              ? { formula: '"A_x000D_B"' }
              : token;
    expressions.forEach(
      (f, j) => (sheet.getCell("BCDEFGH"[j] + n).value = { formula: f.replaceAll("@", n) }),
    );
  });
  const z = await JSZip.loadAsync(await book.xlsx.writeBuffer());
  const st = "xl/sharedStrings.xml",
    sh = "xl/worksheets/sheet1.xml";
  z.file(
    st,
    (await z.file(st).async("string")).replace(/marker(\d+)end/g, (_, n) =>
      +n === 12 ? "_x000D_字" : +n === 9 ? "A_x000b_B" : data[n - 1][0].replaceAll("&", "&amp;"),
    ),
  );
  z.file(
    sh,
    (await z.file(sh).async("string")).replace(
      /<c r="A11"[^>]*>.*?<\/c>/,
      '<c r="A11" t="inlineStr"><is><t>内_x000d_联</t></is></c>',
    ),
  );
  return z.generateAsync({ type: "nodebuffer" });
}

function expected(rows) {
  const grid = {},
    stored = {};
  const visible = (s) => (typeof s === "string" ? s.replace(/\r\n?/g, "\n") : s);
  rows.forEach(([raw, v], i) => {
    const n = i + 1;
    grid["A" + n] = visible(v);
    stored["A" + n] = raw;
    const clean = v.replace(/[\x00-\x1f]/g, "");
    const second = { "\n": "\n", "\r": "_x000D_", "\x01": "_x0001_", "\x0b": "_x000B_" }[v[1]] ?? v[1];
    const fields = [
      v.length,
      v.indexOf("\r") + 1,
      v.indexOf("\n") + 1,
      clean,
      v + "!",
      v.replaceAll("\r", ""),
      v[1],
    ];
    const caches = [
      ...fields.slice(0, 3),
      v === clean ? raw : clean,
      raw + "!",
      v.includes("\r") ? fields[5] : raw,
      second,
    ];
    fields.forEach((value, j) => {
      const k = "BCDEFGH"[j] + n;
      grid[k] = visible(value);
      stored[k] = caches[j];
    });
  });
  return { grid, stored };
}

test("Escaped text / shared, inline, formatted and linked values, formula text, edits and two round trips", async (t) => {
  const e = await openEditor(t, sample, "escaped-text");
  const runs = [];
  for (const edit of [false, true]) {
    const rows = data.slice();
    if (edit) {
      await e.edit("A1", "手写_x000D_");
      rows[0] = ["手写_x005F_x000D_", "手写_x000D_"];
    }
    const { grid, stored } = expected(rows);
    await e.cycle(grid, async (cells, { zip, xml }) => {
      for (const [k, v] of Object.entries(stored)) saved(cells, k, v, k[0] !== "A" || +k.slice(1) >= 14);
      assert.equal(cells.A15.f, '"A_x000D_B"');
      const st = await xml("sharedStrings");
      const rich = [...st.querySelectorAll("si")].find((si) => si.textContent === "太_x000D_字");
      assert.ok(rich.querySelector("r:first-child b") && rich.querySelector("r:last-child i"));
      assert.ok((await xml("worksheets/sheet1")).querySelector('hyperlink[ref="A13"]'));
      // Calc drops line breaks on some imported multiline precedents.
      // Check those against the exact XML and CHAR positions above. Force
      // recalc of literals, controls and formula-created CR independently.
      const values = {};
      for (const n of [4, 5, 7, 8, 9, 10, 13, 14, 15]) for (const c of "BCDE") values[c + n] = stored[c + n];
      runs.push({ zip, values });
    });
  }
  await recalculate(runs);
});

test("Escaped text / quoted TSV, copy, HTML and XLSX share the same underlying values", async (t) => {
  const e = await openEditor(t, sample, "escaped-paste");
  await e.external("A1", '"X\r\nY"\r\n"X\rY"\r\n"X\nY"\r\n_x000D_\r\n');
  await e.paste("A1", "A5", "ordinary", undefined, "A4");
  const grid = {},
    values = ["X_x000D_\nY", "X_x000D_Y", "X\nY", "_x005F_x000D_"];
  for (const i of [1, 5])
    for (const j of [0, 1, 2, 3]) {
      const n = i + j;
      grid["A" + n] = j === 3 ? "_x000D_" : "X\nY";
      grid["B" + n] = [4, 3, 3, 7][j];
      grid["C" + n] = [2, 2, 0, 0][j];
      grid["D" + n] = [3, 0, 2, 0][j];
    }
  await e.display(grid);
  await e.open("escaped-paste.html", await e.save("html"));
  await e.cycle(grid, (cells) => {
    for (const [k, v] of Object.entries(grid))
      if (k[0] === "A") saved(cells, k, values[(+k.slice(1) - 1) % 4], false);
      else saved(cells, k, v);
  });
});

test("Escaped text / manual formula caches keep CR, escaped tokens and literal XML entities", async (t) => {
  const b = new Excel.Workbook(),
    s = b.addWorksheet("Sales");
  const values = ["X_x000D_Y", "_x005F_x000D_", "&lt;", "A_x000b_B"];
  values.forEach((result, i) => (s.getCell("A" + (i + 1)).value = { formula: '"fresh"', result }));
  const z = await JSZip.loadAsync(await b.xlsx.writeBuffer());
  const path = "xl/workbook.xml";
  z.file(
    path,
    (await z.file(path).async("text")).replace("<calcPr ", '<calcPr calcMode="manual" calcOnSave="0" '),
  );
  const e = await openEditor(t, () => z.generateAsync({ type: "nodebuffer" }), "manual-text-cache");
  await e.cycle({ A1: "X\nY", A2: "_x000D_", A3: "&lt;", A4: "A\x0bB" }, (cells) => {
    values.forEach((v, i) => saved(cells, "A" + (i + 1), v.replace("000b", "000B")));
  });
  await e.p.click('[data-ribbon-tab="formula"]');
  await e.p.click('[data-ribbon-command="formula-calculate-now"]');
  await e.cycle({ A1: "fresh", A2: "fresh", A3: "fresh", A4: "fresh" }, (cells) =>
    values.forEach((_, i) => saved(cells, "A" + (i + 1), "fresh")),
  );
});

test("Escaped text / detect CR changed to LF even if the rendered cell looks identical", async (t) => {
  const e = await openEditor(t, sample, "escaped-loss");
  await e.p.evaluate(() => {
    const original = DOMParser.prototype.parseFromString;
    window.undoFault = () => {
      DOMParser.prototype.parseFromString = original;
    };
    DOMParser.prototype.parseFromString = function (text, type) {
      const doc = original.call(this, text, type);
      for (const node of doc.querySelectorAll('si t, c[r="F1"] v')) {
        if (["甲_x000D_乙", "甲_x000D_乙!", "_x000D_字"].includes(node.textContent))
          node.textContent = node.textContent.replace("_x000D_", "\n");
      }
      return doc;
    };
  });
  await e.save("xlsx", false);
  assert.equal(e.downloads.length, 0);
  const message = e.prompts.shift();
  for (const pattern of [/Sales!A1.*literal/, /Sales!F1.*formula cache/, /Sales!A12.*rich text/])
    assert.match(message, pattern);
  await e.p.evaluate(() => window.undoFault());
  await e.cycle(expected(data).grid, (cells) => saved(cells, "F1", "甲_x000D_乙!"));
});

test("Escaped text / spill results, formatting boundaries and phonetic offsets", async (t) => {
  const w = new Excel.Workbook(),
    sheet = w.addWorksheet("Sales");
  sheet.getCell("A1").value = "山_x000D_田";
  sheet.getCell("A2").value = "_x005F_x000D_";
  sheet.getCell("A3").value = {
    richText: [
      { text: "_x00", font: { italic: true } },
      { text: "0D_", font: { bold: true } },
    ],
  };
  sheet.getCell("B1").value = { formula: "VALUETOTEXT(A1:A3,0)" };
  sheet.getCell("C1").value = { formula: "LEN(B1)" };
  sheet.getCell("C2").value = { formula: "LEN(B2)" };
  sheet.getCell("C3").value = { formula: "LEN(B3)" };
  const zip = await JSZip.loadAsync(await w.xlsx.writeBuffer()),
    path = "xl/sharedStrings.xml";
  zip.file(
    path,
    (await zip.file(path).async("text")).replace(
      "山_x000D_田</t>",
      "山_x000D_田</t>" + '<rPh sb="2" eb="3"><t>ダ_x005F_x000D_</t></rPh><phoneticPr fontId="0"/>',
    ),
  );
  const e = await openEditor(t, () => zip.generateAsync({ type: "nodebuffer" }), "escaped-spill");
  for (let i = 0; i < 2; i++) {
    await e.cycle(
      { B1: "山\n田", B2: "_x000D_", B3: "_x000D_", C1: 3, C2: 7, C3: 7 },
      async (cells, { xml }) => {
        assert.equal(cells.B1.ref, "B1:B3");
        saved(cells, "B1", "山_x000D_田");
        saved(cells, "B2", "_x005F_x000D_", false);
        saved(cells, "B3", "_x005F_x000D_", false);
        const guide = (await xml("sharedStrings")).querySelector("rPh");
        assert.equal(guide?.textContent, "ダ_x005F_x000D_");
        assert.equal(guide.getAttribute("sb"), "2");
        assert.equal(guide.getAttribute("eb"), "3");
      },
    );
  }
});
