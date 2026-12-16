# Excel round-trip checks

Run `npm ci` on a fresh checkout and install Chromium with `npx playwright install chromium`. Then run the following command from the repository root.

```sh
npm run test:excel-roundtrip
```

The command builds the app, checks source sizes and runs the browser and module tests in `scripts/tests`. It requires no private workbooks, API keys, Agent server, or installed copy of Microsoft Excel. The Playwright cases interact with a local preview. Downloads are checked as OOXML packages after saving and again after reopening. The test for image cropping also checks the actual bytes reached through the rewritten media relationship.

The independent XlsxWriter sample in `scripts/tests/fixtures/excel-native-source.xlsx` has synthetic data. Keep it independent of the CWS exporter. The tests add examples of previously unsupported formulas, partial page breaks, new diagrams, pen strokes and embedded PNGs in memory.

## Where to look

| Behavior | Workbook module | Regression checks |
| --- | --- | --- |
| Formula caches | `excel-compatibility.js` | Change a precedent, check the displayed result and the saved value. Also check unqualified totals on inactive tabs. Omit unverifiable caches and allow cancellation. |
| Drawing objects | `excel-drawings.js`, `excel-xml.js` | Check connector endpoints, arrowheads, editable text and freeforms, unique IDs, crop settings and media references. |
| Charts | `excel-charts.js` | Compare an untouched chart part byte for byte. Change source cells and verify linked data and refreshed caches. |
| Conditional formatting | `excel-conditions.js` | Check a repaint after a value edit, rule types, differential style references and persistence through HTML. |
| Printing | `excel-print.js`, `excel-compatibility.js` | Check header and footer fields, implicit fit dimensions, repeating titles, print area, preserved partial breaks and intentional removal. |
| Loss warnings | `excel-compatibility.js`, `saving-and-export.js` | Verify that dismissal prevents a download and confirmation retains the formula without republishing a stale cache. |

## Preservation rules

Keep source objects and editable workbook data separate. Compare object properties, excluding generated previews and data caches. Reuse unchanged source XML where its relationships can be rebound. Restore each object independently so an unrelated cell edit does not replace a chart or drawing with a picture. Respect explicit deletions and changed print settings.

Complex grouped drawings, unusual chart types, conditional-format extensions, external connections and embedded objects can still lose detail. Retain an original workbook and use the warning dialog to cancel if those details matter. Excel and a browser can render fonts, icon sets and printer-specific layouts differently. The automated checks do not launch desktop Excel.
