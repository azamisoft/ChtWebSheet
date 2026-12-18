import test from "node:test";
import assert from "node:assert/strict";
import { JSDOM } from "jsdom";
import JSZip from "jszip";
import { session } from "./excel-session.mjs";

const sheetPath = "xl/worksheets/sheet1.xml";
const xml = async (z, path) =>
  new JSDOM(await z.file(path).async("string"), { contentType: "text/xml" }).window.document;
const readSheet = async (bytes) => xml(await JSZip.loadAsync(bytes), sheetPath);
const find = (sheet, addr) => sheet.querySelector('c[r="' + addr + '"]');
function matches(number, target, formula) {
  if (typeof target !== "number") return number === target;
  if (!Number.isFinite(number)) return false;
  // RATE is an iterative solver. Check its residual separately from exact zeros.
  if (formula.startsWith("RATE(")) return Math.abs(number - target) < 1e-9;
  return target === 0 ? number === 0 : Math.abs(number - target) <= Math.abs(target) * 1e-12;
}
function onScreen(text, want, formula) {
  if (typeof want === "number") return !!text && matches(Number(text.replaceAll(",", "")), want, formula);
  return text === (typeof want === "boolean" ? String(want).toUpperCase() : want);
}
export function assertWorkbookCases({ expected, changes, fixture, emit, prefix }) {
  for (const [name, cases] of Object.entries(expected))
    test(prefix + " / " + name, async (t) => {
      const { open, edit, save, p, errors, prompts } = await session(t);
      const grid = () =>
        p.evaluate(
          (keys) =>
            keys.map(
              (a) => document.querySelector('.sheet-cell[data-address="' + a + '"] .cell-content')?.textContent,
            ),
          Object.keys(cases),
        );
      const failures = [];
      await open(name + ".xlsx", await fixture(name + ".xlsx"));
      for (let phase = 0; phase <= (changes[name] ? 1 : 0); phase++) {
        if (phase) await edit(...changes[name]);
        const label = name + "-" + phase;
        const initial = await grid(),
          file = await save(),
          doc = await readSheet(file);
        await emit(label, file);
        await open("result-" + label + ".xlsx", file);
        const reopened = await grid();
        // The archived bad exports can contain stale typed values or omitted caches.
        await open("legacy-" + label + ".xlsx", await fixture(label + ".xlsx"));
        const old = await grid();
        for (const [i, [a, [formula, ...answers]]] of Object.entries(cases).entries()) {
          const want = answers[phase];
          assert.notEqual(want, undefined);
          const c = find(doc, a),
            v = c?.querySelector("v")?.textContent,
            type = c?.getAttribute("t") || "n";
          const kind =
            typeof want === "number"
              ? "n"
              : typeof want === "boolean"
                ? "b"
                : want.startsWith("#")
                  ? "e"
                  : "str";
          const got = type === "n" && v != null ? Number(v) : type === "b" ? v === "1" : v;
          const shown = [initial[i], reopened[i], old[i]];
          if (
            type !== kind ||
            v == null ||
            !matches(got, want, formula) ||
            !shown.every((s) => onScreen(s, want, formula)) ||
            c?.querySelector("f")?.textContent !== formula
          )
            failures.push([phase, a, formula, want, got, type, shown, c?.querySelector("f")?.textContent]);
        }
      }
      assert.equal(failures.length, 0, JSON.stringify(failures));
      assert.deepEqual([...errors, ...prompts], []);
    });
}
