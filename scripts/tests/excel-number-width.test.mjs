import test from "node:test";
import assert from "node:assert/strict";
import Excel from "exceljs";
import { session } from "./helpers/excel-session.mjs";
import { inspect, saved } from "./helpers/excel-editor.mjs";
import { fitGeneralNumber } from "../../src/modules/rendering/general-numbers.js";

test("General width / round to fit without cutting the sign, integer part or exponent", () => {
  const width = (s) => s.length;
  assert.equal(fitGeneralNumber("1234.56789", 1234.56789, 7, width), "1234.57");
  assert.equal(fitGeneralNumber("-1234.56789", -1234.56789, 7, width), "-1234.6");
  assert.equal(fitGeneralNumber("0.000000000001", 1e-12, 6, width), "1E-12");
  assert.equal(fitGeneralNumber("12345678901234", 12345678901234, 8, width), "1.23E+13");
  assert.equal(fitGeneralNumber("-123456789", -123456789, 4, width), "####");
  assert.equal(fitGeneralNumber("001234567", "001234567", 5, width), "001234567");
  assert.equal(fitGeneralNumber("3,000", 3000, 8, width), "3,000");
});

function sample(frozen) {
  const wb = new Excel.Workbook();
  const s = wb.addWorksheet("Sales");
  if (frozen) s.views = [{ state: "frozen", xSplit: 1 }];
  [9, 12, 24, 4].forEach((v, i) => (s.getColumn(i + 1).width = v));
  for (const [a, v] of Object.entries({
    A1: "=10/3",
    A2: -12345.678912321,
    A3: "=12345678901234",
    A4: "=1/100000000000",
    A5: "000123456789",
    A6: '="0033333333333"',
    B1: "=10/3",
    C1: "=10/3",
    C2: "=A1*3",
    C3: "=A3+1",
    D1: 9876543210123,
    D2: "=1/100000000000",
    B2: 0.12894,
    B3: "=1/7",
    A7: "=10/3",
  }))
    s.getCell(a).value = typeof v === "string" && v.startsWith("=") ? { formula: v.slice(1) } : v;
  s.getCell("B2").numFmt = "0.00%";
  s.getCell("B3").alignment = { shrinkToFit: true };
  s.mergeCells("A7:C7");
  return wb.xlsx.writeBuffer();
}

for (const frozen of [false, true]) {
  test(
    "General width / " + (frozen ? "frozen pane" : "canvas") + " and print keep the full workbook value",
    async (t) => {
      const { p, open, save, errors, prompts } = await session(t);
      await p.evaluate(() => {
        const proto = CanvasRenderingContext2D.prototype,
          fill = proto.fillText;
        window.numbers = [];
        proto.fillText = function (text, ...args) {
          if (typeof text === "string" && /^[-+#\d]/.test(text))
            window.numbers.push({ text, width: this.measureText(text).width });
          return fill.call(this, text, ...args);
        };
      });
      await open("width.xlsx", await sample(frozen));
      const label = async () => {
        await p.waitForFunction(() => window.numbers.some((v) => /^3\.3+/.test(v.text)));
        if (frozen) {
          const cell = p.locator('.sheet-cell.is-frozen-pane[data-address="A1"] .cell-content');
          await cell.waitFor();
          assert.ok(await cell.evaluate((el) => el.scrollWidth <= el.clientWidth));
          return cell.textContent();
        }
        const painted = await p.evaluate(() => window.numbers);
        const width = await p
          .locator('.sheet-cell[data-address="A1"]')
          .evaluate((el) => el.getBoundingClientRect().width);
        const decimal = painted.find((v) => /^3\.3+$/.test(v.text) && v.width < width - 5);
        assert.ok(decimal, "numeric label must fit inside A1");
        for (const pattern of [/^-12345\.\d+$/, /^1(\.\d+)?E\+13$/, /^1E-11$/]) {
          assert.ok(
            painted.some((v) => pattern.test(v.text) && v.width < width - 5),
            String(pattern),
          );
        }
        assert.ok(painted.some((v) => /^#+$/.test(v.text)));
        assert.ok(painted.some((v) => v.text === "000123456789"));
        assert.ok(painted.some((v) => v.text === "0033333333333"));
        return decimal.text;
      };
      const first = await label();
      assert.match(first, /^3\.3{2,8}$/);
      await p.locator('.sheet-cell[data-address="A1"]').click();
      assert.equal(await p.locator("#formulaInput").inputValue(), "=10/3");
      const bytes = await save();
      const { cells } = await inspect(bytes);
      assert.equal(cells.A1.f, "10/3");
      saved(cells, "A1", 10 / 3);
      saved(cells, "A2", -12345.678912321, false);
      saved(cells, "A3", 12345678901234);
      saved(cells, "C2", 10);
      saved(cells, "C3", 12345678901235);
      assert.equal(+cells.A4.v, 1e-11);
      assert.equal(cells.A5.v, "000123456789");
      assert.equal(cells.A6.v, "0033333333333");
      await p.evaluate(() => (window.numbers.length = 0));
      await open("width-reopen.xlsx", bytes);
      assert.equal(await label(), first);
      await p.keyboard.press("Control+p");
      await p.waitForSelector(".print-dialog-preview-paper");
      const labels = await p
        .locator(".workbook-print-cell-text")
        .evaluateAll((nodes) =>
          nodes
            .filter((el) => el.textContent)
            .map((el) => ({ text: el.textContent, fits: el.scrollWidth <= el.clientWidth + 1 })),
        );
      const decimals = labels.filter((v) => /^3\.3+$/.test(v.text));
      assert.ok(decimals.length >= 4);
      assert.ok(decimals[0].text.length < decimals[1].text.length);
      assert.ok(decimals[1].text.length < decimals[2].text.length);
      assert.ok(decimals.every((v) => v.fits));
      for (const pattern of [/^#+$/, /^1E-11$/, /^1(\.\d+)?E\+13$/, /^12\.89%$/, /^0\.14285714285714/])
        assert.ok(
          labels.some((v) => pattern.test(v.text) && v.fits),
          String(pattern),
        );
      assert.deepEqual([...errors, ...prompts], []);
    },
  );
}
