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

## Additional compatibility checks

`scripts/tests/excel-p1.test.mjs` runs the text and array functions through the formula engine, the editor, HTML storage and Excel export. It checks changes to source cells, formulas that read an array result, a blocked spill and recovery after the blocking cell is cleared.

| Area | Current behavior and limits |
| --- | --- |
| Japanese text | `ASC`, `JIS` and `DBCS` convert Roman and kana character widths. `PHONETIC` reads existing guides from the upper-left cell and keeps uncovered text. It cannot infer readings for names without guides. |
| Japanese byte offsets | `LENB`, `LEFTB`, `RIGHTB`, `MIDB`, `FINDB`, `SEARCHB` and `REPLACEB` use single bytes for ASCII and half-width kana. Splitting a two-byte character yields a space. These are Japanese conventions. Other locale-specific code pages can differ. |
| Regular expressions | `REGEXTEST`, `REGEXEXTRACT` and `REGEXREPLACE` use the embedded PCRE2 WebAssembly module. Invalid patterns and backtracking or nesting limits produce an error. Extraction covers first match, all matches and the first match's groups. No network is needed. |
| Dynamic arrays | `TRIMRANGE` and `RANDARRAY` support common rectangular ranges. The generated random matrix is reused within one calculation. `GROUPBY` and `PIVOTBY` support multiple value columns, header and depth options, field sort vectors, expression filters and aggregations supplied individually or horizontally or vertically via `HSTACK` or `VSTACK`. Reducers include SUM, COUNT, COUNTA, AVERAGE, MAX, MIN, MEDIAN, PRODUCT, PERCENTOF and one- or two-parameter lambdas within the existing evaluator's supported expression set. |
| Dimensions | Preserve imported fractional column widths and row heights on each unmodified column and row. Recover the original font name when the fallback family has not changed. The suite checks shrink-to-fit and indent attributes in the exported file. |

`scripts/tests/excel-pivots.test.mjs` creates a summary from the Insert ribbon and inspects the PivotTable, its worksheet source and the record cache. The test adds synthetic slicer parts with nonsequential relationship IDs. After an unrelated edit it checks the original parts, relationship destinations and drawing offsets through an HTML save and a second Excel open.

- CWS can export a native pivot from a local range with a text group field and a numeric measure when the summary still matches the source counts and sums. Other CWS summaries keep their cells and use the ordinary table fallback with a compatibility warning.
- For an imported local pivot, keep the cache, report, associated slicers and supported timeline parts together. Changing a source value requests an Excel refresh on opening and triggers the save warning. External or unresolved sources keep the warning. Preserve a copy of the original workbook.
- A local native count-and-sum report is editable when its worksheet source and current results match the supported layout. Reports with native slicer bindings, external data or unsupported settings are preserved where possible. Desktop Excel interactivity requires separate testing.

### Interactive reports

Insert a PivotTable from a range with a header row. Drag fields into Rows, Columns, Values or Slicers. Alternatively, select a field and click the destination heading. Move assigned chips to change their order, or change a measure's aggregation in its list. A source column may play more than one role.

Selecting several values in one slicer includes their union. Different slicers intersect. Clear a slicer to restore all its values. CWS links reports that use the same source sheet and cell rectangle. The report layouts remain independent. After editing a source value, use Refresh. A protected report, a manual edit in generated cells or a collision at a destination blocks the linked operation. Undo and redo apply to the whole update.

HTML retains the report configuration. For layouts that require the Excel table fallback, the workbook contains the visible table and a worksheet extension for CWS. The save warning allows cancellation before download. Other spreadsheet applications may remove that extension. In that case only the visible table is available to CWS. Keep the HTML if further editing in CWS is important.

- `scripts/tests/excel-pivot-interactions.test.mjs` drives the ribbon, field panel, multi-select filters, undo, redo, source refresh and failure cases. It checks unchanged native report XML, repeated Excel saves, duplicate measures, column captions and continued filtering after HTML and XLSX reopen.
- `scripts/tests/excel-group-arguments.test.mjs` covers signed totals, flat and hierarchical sorting, relative denominators, vector reducers, omitted arguments, lambda expressions, invalid filters and recalculation when the output shrinks.

Reference cases come from Microsoft’s [PHONETIC](https://support.microsoft.com/ja-jp/excel/functions/phonetic-function), [REGEXEXTRACT](https://support.microsoft.com/en-us/excel/functions/regexextract-function), [GROUPBY](https://support.microsoft.com/en-us/excel/functions/groupby-function) and [PIVOTBY](https://support.microsoft.com/en-us/excel/functions/pivotby-function) documentation.

## Preservation rules

Keep source objects and editable workbook data separate. Compare object properties, excluding generated previews and data caches. Reuse unchanged source XML where its relationships can be rebound. Restore each object independently so an unrelated cell edit does not replace a chart or drawing with a picture. Respect explicit deletions and changed print settings.

Complex grouped drawings, unusual chart types, conditional-format extensions, external connections and embedded objects can still lose detail. Retain an original workbook and use the warning dialog to cancel if those details matter. Excel and a browser can render fonts, icon sets and printer-specific layouts differently. The automated checks do not launch desktop Excel.
