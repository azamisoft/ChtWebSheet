import { test } from "node:test";
import assert from "node:assert/strict";
import { writeFile } from "node:fs/promises";
import { join } from "node:path";
import ExcelJS from "exceljs";
import JSZip from "jszip";
import { JSDOM } from "jsdom";
import { session } from "./excel-session.mjs";

// Each probe has an Excel expression, a typed initial cache and, when it
// changes, the expected result after a single edit to a precedent.
export function checkWorkbook(name, rows, cases, editCell, editTo, opts = {}) {
  const keys = Object.keys(cases);
  const visible = keys.concat(Object.keys(opts.followers || {}));
  test((opts.suite || "Calculation boundaries") + " / " + name, async (t) => {
    const { open, p, save, edit, errors, prompts } = await session(t);
    const book = new ExcelJS.Workbook(),
      sheet = book.addWorksheet("Sales");
    sheet.addRows(rows);
    for (const table of opts.tables || []) sheet.addTable(table);
    if (opts.mac) book.properties.date1904 = true;
    if (opts.other) book.addWorksheet(opts.otherName || "Other Sheet").addRows(opts.other);
    for (const [address, [formula, result]] of Object.entries(cases))
      sheet.getCell(address).value = { formula, result: opts.seeds?.[address] ?? result };
    for (const [address, fmt] of Object.entries(opts.fmt || {})) sheet.getCell(address).numFmt = fmt;
    for (let i = 1; i <= sheet.columnCount; i++) sheet.getColumn(i).width = 16;
    const differences = [];
    function compare(address, phase, actual, want) {
      if (!Object.is(actual, want)) differences.push([address, phase, actual, want]);
    }
    function expected(address, edited) {
      const [, initial, changed = initial] = cases[address] ?? opts.followers[address];
      return edited ? changed : initial;
    }
    async function grid(phase, edited) {
      const values = await p.evaluate(
        (list) =>
          list.map((addr) => document.querySelector('.sheet-cell[data-address="' + addr + '"]')?.textContent),
        visible,
      );
      visible.forEach((k, i) => {
        const v = expected(k, edited);
        // Virtualized empty cells have no text node after a spill shrinks.
        if (v === null && opts.followers?.[k]) {
          compare(k, phase, values[i] ?? "", "");
          return;
        }
        let text = typeof v === "boolean" ? String(v).toUpperCase() : String(v?.error ?? v);
        if (opts.fmt?.[k] === "yyyy-mm-dd")
          text = new Date(Date.UTC(1904, 0, 1) + v * 86400000).toISOString().slice(0, 10);
        else if (typeof v === "number" && values[i]?.trim()) {
          const numeric = Number(values[i].replaceAll(",", ""));
          compare(k, phase, Number.isNaN(numeric) ? values[i] : numeric, v);
          return;
        }
        compare(k, phase, values[i], text);
      });
    }
    await open(name + ".xlsx", await book.xlsx.writeBuffer());
    for (const edited of [false, true]) {
      const phase = edited ? "changed" : "initial";
      if (edited) await edit(editCell, editTo);
      await grid(phase, edited);
      const data = await save();
      const zip = await JSZip.loadAsync(data);
      const xml = await zip.file("xl/worksheets/sheet1.xml").async("string");
      const win = new JSDOM(xml, { contentType: "application/xml" }).window;
      for (const k of keys) {
        const cell = win.document.querySelector('c[r="' + k + '"]');
        const v = expected(k, edited);
        const kind = v?.error ? "e" : typeof v === "boolean" ? "b" : typeof v === "string" ? "str" : "n";
        const cached = cell?.querySelector("v")?.textContent;
        compare(
          k,
          phase + " formula",
          cell?.querySelector("f")?.textContent.replace(/_xlfn\.(?:_xlws\.)?/g, ""),
          cases[k][0]
            .replace(/_xlfn\.(?:_xlws\.)?/g, "")
            .replace(/"(?:[^"]|"")*"|(\$?[A-Z]{1,3}\$?\d+)#/g, (m, ref) => ref ? "ANCHORARRAY(" + ref + ")" : m),
        );
        compare(k, phase + " type", cell?.getAttribute("t") || "n", kind);
        compare(
          k,
          phase + " cache",
          kind === "n" && cached ? Number(cached) : cached,
          kind === "b" ? String(Number(v)) : (v?.error ?? v),
        );
      }
      win.close();
      const file = (opts.nativePrefix || "boundary") + "-" + name + "-" + phase + ".xlsx";
      if (!opts.extra && process.env.CWS_NATIVE_FIXTURE_DIR)
        await writeFile(join(process.env.CWS_NATIVE_FIXTURE_DIR, file), data);
      await open(file, data);
      await grid(phase + " reopen", edited);
    }
    if (differences.length) {
      const examples = new Map();
      for (const [address, ...details] of differences)
        if (!examples.has(address)) examples.set(address, details);
      assert.fail(name + " " + examples.size + " mismatches " + JSON.stringify(Object.fromEntries(examples)));
    }
    assert.deepEqual({ errors, prompts }, { errors: [], prompts: [] });
  });
}
