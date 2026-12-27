import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { parseClock, roundedClock } from "../../src/modules/formula/calendar.js";
import { openEditor, saved } from "./helpers/excel-editor.mjs";

test("Clock formatting preserves every minute without rounding up a real fraction", () => {
  const pad = (n) => String(n).padStart(2, "0");
  for (let i = 0; i < 1440; i++) {
    const text = pad(Math.floor(i / 60)) + ":" + pad(i % 60);
    const value = parseClock(text);
    assert.equal(value, i / 1440);
    for (const day of [0, 1, 60, 45000, 2958465]) {
      const expected = day * 86400 + i * 60;
      assert.equal(roundedClock(day + value, "hh:mm").seconds, expected, text);
      const h = Math.floor(i / 60) / 24, m = (i % 60) / 1440;
      assert.equal(roundedClock(day + (h + m), "hh:mm").seconds, expected, text);
      assert.equal(roundedClock(day + h + m, "hh:mm").seconds, expected, text);
      if (i > 0) assert.equal(roundedClock(day + value - 0.001 / 86400, "hh:mm").seconds, expected - 1, text);
    }
  }
  assert.equal(roundedClock(1 - Number.EPSILON, "hh:mm").seconds, 86399);
  assert.equal(roundedClock(49 / 1440 - 0.001 / 86400, "hh:mm:ss.000").ms, 999);
});

test("Clock shortcut at 00:49 agrees with the serial before and after XLSX reload", async (t) => {
  const book = new Excel.Workbook();
  const sheet = book.addWorksheet("Sales");
  sheet.getCell("B2").value = "clock";
  sheet.getColumn(1).width = 20;
  const e = await openEditor(t, () => book.xlsx.writeBuffer(), "clock", { timezoneId: "UTC" });
  await e.p.clock.setFixedTime(new Date("2026-12-20T00:49:10Z"));
  await e.sel("A1");
  await e.p.keyboard.press("Control+Shift+;");
  await e.p.keyboard.press("Enter");
  await e.cycle({ A1: "00:49" }, async (cells) => saved(cells, "A1", 49 / 1440, false));
});
