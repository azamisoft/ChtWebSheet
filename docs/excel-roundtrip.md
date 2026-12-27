# Excel round-trip checks

Run `npm ci` on a fresh checkout and install Chromium with `npx playwright install chromium`. Install LibreOffice Calc for the independent recalculation cases. Put `soffice` on PATH or set `SOFFICE` to the executable path. On macOS the test also checks `/Applications/LibreOffice.app/Contents/MacOS/soffice`. Then run the following command from the repository root.

```sh
npm run test:excel-roundtrip
```

The command builds the app, checks source sizes and runs the browser and module tests in `scripts/tests`. It requires no private workbooks, API keys, Agent server, or installed copy of Microsoft Excel. The Playwright cases interact with a local preview. Downloads are checked as OOXML packages after saving and again after reopening. The test for image cropping also checks the actual bytes reached through the rewritten media relationship.

The independent XlsxWriter sample in `scripts/tests/fixtures/excel-native-source.xlsx` has synthetic data. Keep it independent of the CWS exporter. The tests add examples of previously unsupported formulas, partial page breaks, new diagrams, pen strokes and embedded PNGs in memory.

## Computed inputs to scalar formulas

After building, run `node --test scripts/tests/excel-{array-operands,array-context}.test.mjs`. The operand tests cover 2,560 arithmetic and text cases plus 1,440 lookup and related calculations. Each of the 25 workbooks combines ten input forms with sixteen readers.

- Check the displayed result, native formula, typed cache, reopened result and independent recalculation. For example, with −1, 2, −3 and 4 in B2:B5, `SUM(INDEX(ABS(B2:B5),0,1))` must return 10 even after removing all cached values.
- Preserve array evaluation for scalar functions mapped over a range, including a range in a later parameter. A scalar row number, offset or fallback must not affect the other arguments. Test LET in both lookup and return arrays.
- Keep the original formula in the exported file. On the tested Calc build, 16 nested LET expressions failed even with array metadata. Check all 4,000 original results in CWS. Independently recalculate 3,984 original formulas and use two sequential bindings in a separate copy for the 16 remaining results. Confirm the original nested expressions in desktop Excel before closing that difference.
- Shrink and regrow horizontal and vertical spills, undo and redo changes, then save and reopen. Verify that the native spill references follow their anchors and that single-cell results own no neighbors. Remove array metadata in the save audit, cancel the download and retry with intact metadata.

## Changing arrays inside conditional expressions

After building, run `node --test scripts/tests/excel-branch-arrays.test.mjs`. The 25 fixed fixtures contain 2,860 formulas and 510 spill followers. Additional tests exercise edits, obstructions and nested INDEX.

- Start with numbers, #N/A and #DIV/0! in the same column. Compare [IFERROR](https://support.microsoft.com/en-us/excel/functions/iferror-function) with [IFNA](https://support.microsoft.com/en-us/excel/functions/ifna-function) across scalar and range fallbacks. Check replacements by position, error propagation and arithmetic on both sides of a branch. Read the results directly, through a spill and through nested INDEX.
- Check computed addresses that have no literal colon. Verify that a selected result can shrink to one cell. Switch to a constant and confirm that an unused range does not create a spill. Save and reopen each size. Undo and redo the selector edit.
- Put an occupied cell inside the intended output. Check #SPILL!, the save warning and missing cache, then clear the obstruction, change the source and switch worksheets. Keep invalid references distinct from arrays without addresses.
- Recalculate all 25 exports with LibreOffice Calc after removing formula caches on both sheets and the 510 saved spill followers. Keep the 2,010 original formulas without spill syntax. For the 850 readers of `anchor#`, check the native spelling and range in CWS, then substitute the verified master range in the disposable Calc copy only.
- Check the exact CWS error on every mixed-error SUM. In the Calc comparison, require a source error for each of the 70 sums containing both #N/A and #DIV/0!. Remove each source error in turn and assert the remaining code independently. The original mixed cases differed in 52 positions on the tested Calc build. Excel desktop error priority still needs confirmation.
- Preserve [array evaluation](https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2) for a computed input even when the result is one cell. The earlier export lost this information in 296 nested INDEX, 42 ROWS or COLUMNS and 23 SUMPRODUCT calculations. Check unmodified source spelling, calculations after changing range sizes, and the save warning when the array type or bounds are removed. Ordinary selector arithmetic and explicit intersection must stay scalar.

## Selected references and conditional dependencies

Run `node --test scripts/tests/excel-branch-references.test.mjs` after building. Fourteen fixtures cover 2,240 formulas across ten paths and sixteen consumers. Verify the displayed result, native formula spelling, cached value and type, then reopen. These checks include value-only controls and do not establish desktop Excel parity.

- Follow the [CHOOSE rules](https://support.microsoft.com/en-us/excel/functions/choose-function) for fractional indexes, invalid positions and range results. Compare a scalar choice to the operand itself, including error cells, numeric text, remote references, LET and named LAMBDA calls. An array of indexes produces values by position.
- Switch between worksheets, replace a formula with the same numeric constant, undo, redo, shrink and regrow the spill. Check metadata, OFFSET, range endpoints, SUMIF and XLOOKUP separately. Verify that an unused range cannot inflate a scalar result.
- Keep [IFERROR](https://support.microsoft.com/en-us/excel/functions/iferror-function) and IFNA as element-wise value controls. The 48 coordinate and metadata results that differ from a bare reference need a separate Microsoft 365 comparison. Do not use Calc as the authority on those addresses.
- Check inactive direct and indirect back edges (see the [published Excel for Mac cases](https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/dynrefs.tsv)). Activate a cycle, require a save warning and an absent cache for the affected formula, then break the cycle and repeat the round trip. Only the private evaluator may contain deferred reads.
- Disable nested branches inside SUM, LEN and a spill, then replace a source formula with an equal constant. Confirm that the save audit drops inactive reads and the remaining active reader sees the new identity. Reactivate the branches and reopen.
- Remove cached results before recalculating 234 controls in Calc. These use direct operands, CHOOSE and IF. The matrix also tests address strings and formula metadata in CWS separately.

## References passed through LET and LAMBDA

Run `node --test scripts/tests/excel-lexical-references.test.mjs` after building. Each of 16 inputs passes through 10 direct, local, named and nested paths to 16 consumers. The 2,560 checks compare grid text and typed XML results, check Excel function spelling and reopen the file. They cover numeric cells, ranges, cross-sheet addresses, singletons, text, errors, blanks, logical values and calculated scalars.

- Check that identity functions preserve the source of a reference. Arithmetic removes its address. Compare ISREF and ROW with the [published Excel for Mac samples](https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/lambda_calls.tsv).
- Check [OFFSET](https://support.microsoft.com/en-us/excel/functions/offset-function) separately for a non-reference base, an invalid input reference, a failed expression and a valid reference shifted beyond the grid.
- Run 160 more single-error range cases. [ROWS](https://support.microsoft.com/en-us/excel/functions/rows-function) and COLUMNS report the range dimensions. A range containing an error can match its error text. An error used as a scalar criterion propagates. Calc independently recalculates 70 of the direct and computed checks after removing cached results.
- Change an imported INDIRECT array from a three-cell range to one cell containing a division error, then to an invalid address and back. A failed formula retains its XLSX array master. ROW and COLUMN can still locate that master. ROWS and COLUMNS cannot read live spill dimensions until the address resolves again.
- Replace a formula with its own numeric result, undo, redo, retarget INDIRECT across sheets and change an INDEX selector. Check spill ranges and their consumers after reopening. Block a spill, confirm its warning and missing cache, then clear the obstruction and save again.

## LAMBDA parameters and result types

Run `node --test scripts/tests/excel-lambda-arguments.test.mjs` after building. The fixtures cover 64 direct expressions and 80 optional, named and nested cases. They compare the grid with the typed XLSX caches before and after reopening. Editing a named function's precedent must update calls through other names and through MAP. Undo and redo must update the same cells.

- Compare omitted arguments, blank references, zero, empty strings, logical values and errors. Check both missing required arguments and explicit empty slots. See [ISOMITTED](https://support.microsoft.com/en-us/excel/functions/isomitted-function).
- Inspect the XML directly. A declaration such as `[rate]` uses `_xlop.rate`. Its references use `_xlpm.rate`. Structured column names and quoted text must survive. See the [published Excel for Mac samples](https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/lambda_calls.tsv).
- Exercise scalar and array conditions, callbacks and spills. An uncalled [LAMBDA](https://support.microsoft.com/en-gb/excel/functions/lambda-function) returned to a cell produces `#CALC!`. Invalid argument counts produce `#VALUE!`.
- After clearing the caches, use Calc to check the arithmetic controls for BYROW, MAP, REDUCE and explicitly converted comparisons. Calc builds without LAMBDA support cannot validate the original callbacks. Keep the uncoerced Boolean SUM as a separate CWS assertion.

## ROW and COLUMN across reference types

After building, run `node --test scripts/tests/excel-axis-arrays.test.mjs`.

- A rectangle spanning B2:C4 yields the row numbers **2, 3, 4** down the sheet and the column numbers **2, 3** across it. The same values spilled into E2:F4 have column numbers **5, 6**. The suite checks 68 expressions over 12 equivalent data sources, including table selectors, names, INDIRECT, spill references and quoted worksheet names.
- A fixed address depends on sheet structure. A runtime address also depends on its selectors. The coordinate functions can read the location of an error cell or their own address without evaluating the contents. A missing reference still propagates its error.
- Bare ROW and COLUMN formulas imported as ordinary scalar records retain implicit intersection. Explicit SINGLE, array records and newly entered formulas exercise distinct evaluation paths. Only a live array owns followers. Resize, block, cancel export, reopen, clear, undo and redo all check the displayed result against the saved worksheet. Off-grid destinations are rejected before building the vector.
- LibreOffice recalculates a subset of 49 compatible formula cells after removing cached answers. These include 18 calculations where a table field feeds a numeric expression inside a reduction. A single current-row field remains scalar. Name checks distinguish workbook and worksheet bindings, including a local variable that shadows an array name. The browser and XML assertions cover Excel-specific spill syntax. Desktop Excel remains a separate check.

See Microsoft's [ROW](https://support.microsoft.com/en-us/excel/functions/row-function), [COLUMN](https://support.microsoft.com/en-us/excel/functions/column-function) and [implicit intersection](https://support.microsoft.com/en-us/excel/excel-functions-that-return-ranges-or-arrays) documentation.

## INDIRECT with table fields and repeated sheet qualifiers

After building, run `node --test scripts/tests/excel-indirect-tables.test.mjs`.

- Compare 28 text selectors in cells and string literals. Check SUM, ROWS, COLUMNS, ISREF and COUNTA, including headers, data, column intervals, fields containing punctuation and repeated qualifiers on both endpoints. For a dynamic table example, see [Exceljet](https://exceljet.net/formulas/dynamic-reference-to-table).
- Change the selected column, undo and redo, edit its values and grow the source table. Rename a field, verify direct references follow the new name and check that text remains unchanged until edited. Verify invalidation and recovery of all spill cells and their consumers after each save and reopen.
- Keep header, data and total ranges distinct. Reject partial references, missing endpoints, mixed owners, closed books and formula text. Block an expanding spill and confirm cancellation prevents download. On explicit save, inspect the missing stale cache and preserve the blocker. Then remove it, undo, redo and reopen.
- Clear caches before independent Calc checks. The selector matrix and eight edit stages compare 144 and 161 values respectively. Use CWS display, source, cached type and value, and reopen assertions for the full set. Calc can differ on Excel spill syntax, local names in strings, explicit sheet qualifiers on table names, escaped fields, R1C1 mode and invalid-reference errors.

## Moving local names across worksheets

After building, run `node --test scripts/tests/excel-moved-names.test.mjs`.

- Cut formulas, their inputs, or both between sheets that define the same names with different values. Check edits, undo, redo, worksheet copies, renames, deletion and recreation in the grid and in exported and reopened workbooks.
- An unqualified name bound to the source sheet must keep its original binding when its formula moves. If a destination name would shadow a workbook name, stop before clearing either range. Exercise parameters, quoted strings, explicit qualifiers and text passed to INDIRECT separately.
- Compare fifteen endpoint expressions before and after a rename. Distinguish two explicitly qualified endpoints from a true 3D span, including absolute addresses and sheet names containing apostrophes.
- Run independent cache-free Calc checks for moving formulas, editing inputs, moving inputs, moving both, copying and renaming. Include LET parameter shadowing in the 204 assertions. Check textual sheet-qualified INDIRECT separately in CWS and OOXML because Calc resolves this expression differently.

## Worksheet functions and parameter scope

After building, run `node --test scripts/tests/excel-{moved-names,lambda-arrays}.test.mjs`.

- Define LAMBDA functions with identical names and different local inputs on three worksheets. Check local calls, explicitly qualified calls, nested calls, MAP callbacks, Japanese identifiers and outer LET names. Bind a function body in its definition sheet and arguments in the caller. Check that a cut preserves those bindings or stops before a workbook function would be shadowed.
- Edit the source after a cut. Check undo, redo, copy, rename and deletion followed by reuse of the old sheet name. A deleted function call must become one reference error. Arguments containing parentheses or other calls must not corrupt the surrounding formula.
- Inspect the grid, the actual XLSX formulas and caches, and the reopened workbook. Save a second time to detect doubled parameter prefixes. Remove a LET parameter marker during the save audit and verify cancellation prevents a download and retry succeeds.
- The independent Calc check compares LET variables and original names with formula caches removed. The native LAMBDA checks in this suite verify CWS and OOXML. Desktop Excel recalculation remains a separate acceptance step.

## Deleted references in computed names and range expressions

After building, run `node --test scripts/tests/excel-deleted-references.test.mjs`.

- Twelve workbooks cover a baseline, row or column insertions and deletions, partial shifts, moving a selector, renaming a sheet with an apostrophe and deleting it. Check local and workbook names, cross-sheet readers, spill results, undo, redo, saved definitions, cache types and reopened cells. Keep literal addresses inside INDIRECT unchanged on rename.
- Combine 55 damaged expressions with six readers (330 formulas). Start with deliberately stale caches. Check the error, IFERROR recovery, an unused branch, ISERROR, ISREF and the original expression as quoted text. Include broken names, nested ranges, whole rows and columns, and either endpoint of a computed range. Explicitly check that a reference to a cell containing an error still counts as a reference.
- Force a second calculation with LibreOffice Calc after removing caches. Compare the four guard and predicate results for all 55 cases. The exact error code of a bare deleted endpoint remains a desktop Excel check. Calc may convert a literal `#REF!` within a formula to `#NAME?`, so the CWS test checks the original formula and its typed error cache directly.

## Computed Excel names and text-selected ranges

After building, run `node --test scripts/tests/excel-computed-names.test.mjs`.

- Compare nine ranges as defined names, inline formulas and text selected by `INDIRECT`. Include a table column, an Excel spill anchor, an alias chain, `OFFSET`, an `INDEX` endpoint and a text-built address. Change the height from three to one to five, edit a source value and shrink back to three. Check display, original definitions and formulas, typed caches, retired followers, single-cell spill identity and reopened values at each step. Put the named range on either side of an operator and compare with a scalar reduction.
- Change two independent selectors in a single formula. Switch sheets and sources, select an unknown name or an expression supplied as text, and recover. Distinguish references from scalar consumers even when the latter contain `INDIRECT`. Cover same-spelling local names, shadowing, cycles and identifiers starting with OFFSET.
- Block a spill with an existing value. Cancel the warning, explicitly save without an invalid cache, reopen, remove the obstacle and undo/redo. Check nine aggregation and size results with LibreOffice Calc after removing the formula caches. This independent subset does not cover spill semantics or desktop Excel.

## Resolved names, table fields and range endpoints

After building, run `node --test scripts/tests/excel-{resolved-arrays,named-finance,table-references,spill-boundaries}.test.mjs`.

- Ten groups compare 100 expressions and 300 readers. Each expression has a spill sum, a fixed-range sum and a spill row count. Check the grid, formula spelling, cache types, array bounds and reopened values. Cover direct addresses, names, table data, computed endpoints on either side of a colon, operators and scalar controls.
- Use different values for local cells, a name on another sheet and a table on that sheet. Change the local source after a save and reopen. Verify both subsequent values and the independence of the other sources. Include horizontal ranges, typed errors and the name pair `First:Last`, which must never be expanded as whole columns.
- Resize ten calculated ranges through 3, 1, 5, 2, 1 and 3 rows. Check undo, redo and every XLSX round trip. Test blocked targets with saved literal values, cancel a save, confirm the warning on another save, reopen and clear the blockers. Check that ordinary scalar results still reject the spill operator.
- For the independent check, remove cached formula results and all array followers, then recalculate eight three-row formulas and their combined total in LibreOffice. This check uses the original Excel names, table column and calculated endpoints. Spill-operator consumers are checked separately in CWS.

## Spill obstructions and recovery

After building, run `node --test scripts/tests/excel-{spill-boundaries,spill-references,table-intent}.test.mjs`.

- Check the [Excel spill rules](https://support.microsoft.com/en-us/office/how-to-correct-a-spill-error-ffe0f555-b479-4a17-a6e2-ef9cc9ad4023) at worksheet limits, merged ranges and Excel tables. Test the entire proposed rectangle, including overlaps where the merged cell starts outside it. A formatted blank is available. Stored text of length zero, zero, false and formulas occupy their cells.
- Enlarge a saved one-row array into a merge. Verify the anchor shows `#SPILL!`, the spill reference returns `#REF!` and no previous followers enter totals. Cancel the save, undo and redo the resize, then accept the recalculation warning. Inspect the original formula, a one-cell array reference, dynamic metadata and the absence of a cached value. Inject a stale cache and a false extent to exercise the audit.
- Reopen, unmerge and check immediate recovery, undo, redo and another XLSX cycle. Shrink a competing array using its input cell. Check that record operations protect the blocked anchor and users can still clear obstructions.
- Remove caches and followers from a successful spill beside a merge and recalculate independently in LibreOffice. Desktop Excel confirmation remains separate, especially for spills entering blank table fields and the recovery of an uncached master.

## Elementwise formulas and spill visibility

After building, run `node --test scripts/tests/excel-{p1,mapped-arrays,array-context,conditional-arrays,index-arrays}.test.mjs`. Verify the displayed cells, native formula text, array bounds, typed caches and reopened results independently. A correct total can hide missing followers.

- Use the registered scalar parameter types to detect [elementwise evaluation](https://exceljet.net/glossary/lifting), including date parts, rounding, type predicates and text transformations. Range consumers and non-vectorized arguments keep their declared behavior.
- Keep functions that already publish their own results, such as REGEXEXTRACT, out of the generic result wrapper. Run the mixed worksheet through two save and reopen cycles and check the captured groups alongside ordinary formula results.
- Exercise unary and binary expressions, one-cell results, occupied destinations and [explicit intersection](https://support.microsoft.com/en-us/office/implicit-intersection-operator-ce3be07b-0101-4450-a24e-c1c999be2b34). Check that an actual spill can shrink and grow without losing its readers. A scalar calculation must not acquire a spill range.
- Check direct ranges separately from materialized values for EDATE, EOMONTH, ISEVEN and ISODD. The test expectations follow [examples of legacy Excel range behavior](https://exceljet.net/articles/why-some-excel-functions-wont-spill). The same range preceded by unary plus supplies values. Keep the original expression in the file.
- Two permanent independent recalculation fixtures remove all cached results and check 50 positions. Confirm dynamic references, boolean types and the legacy range cases in Microsoft 365 separately. Fixed-range comparisons do not verify [spill resizing](https://support.microsoft.com/en-us/excel/dynamic-array-formulas-and-spilled-array-behavior).

## Conditional arrays and scalar totals

After building, run `node --test scripts/tests/excel-{conditional-arrays,index-arrays,array-context}.test.mjs`. The fixtures check native formulas and typed results on screen, in worksheet XML and on reopen.

- In [SUMIFS](https://support.microsoft.com/en-us/excel/functions/sumifs-function) and related functions, keep every data range intact. Only the criteria determine the result dimensions. Pair aligned criteria and repeat singleton axes. Check for missing pairs, different data-range sizes and empty matches separately.
- [IFS](https://support.microsoft.com/en-us/excel/functions/ifs-function) and [SWITCH](https://support.microsoft.com/en-us/excel/functions/switch-function) select individual results. Later matches can widen prior rows. Check unselected errors, occupied cells and the combined output size before accepting an expansion.
- Shrink the result to one position, reopen, then expand it on each axis. A one-cell spill still supports `D1#`. A scalar criterion leaves no spill. A reduction such as `SUM(INDEX(B1:B5,XMATCH({15;11;14},A1:A5)))` must retain array evaluation in the Excel file without reserving neighboring cells.
- The permanent Calc checks remove cached results from disposable copies and verify 53 conditional and lookup results independently. Check `_xlfn.ANCHORARRAY` and error codes for unequal criterion lengths separately in Microsoft 365. Substituting a fixed range can help diagnose engine differences but cannot verify subsequent spill resizing.

## INDEX with multiple row and column positions

After building, run `node --test scripts/tests/excel-index-arrays.test.mjs`. Check the displayed rectangle, native formula, typed caches, array bounds and reopened results together.

- Keep the [INDEX source](https://support.microsoft.com/en-us/excel/functions/index-function) intact. Scalar zero can select a whole axis. Pair selectors along matching axes and expand singleton axes, including [multiple XMATCH positions](https://exceljet.net/formulas/index-and-match-with-variable-columns). For [zero alongside an array of positions](https://learn.microsoft.com/en-us/answers/questions/5176603/index-function-with-zero-row-or-column-reference), the test expects one value per position.
- Change a key, a selected amount and the requested dimensions. Check repeated keys, invalid positions, stale followers, undo, redo, occupied destinations and recovery. Damaging the selector or a follower cache must prevent export.
- The independent Calc checks strip formula caches and remove spill followers from disposable copies of four fixtures. Recompute all 85 values. The conditional array controls also force a recalculation of the nested aggregate from the keys fixture. Verify spill references and unmatched selector positions such as `Sales!F9` in the faults fixture separately in Microsoft 365.

## Sorting, filtering and deduplicating arrays

Run `node --test scripts/tests/excel-array-records.test.mjs` after building. The fixtures compare the live grid with typed OOXML caches, native formulas, spill bounds and reopened values.

- [SORT](https://support.microsoft.com/en-us/excel/functions/sort-function) and [SORTBY](https://support.microsoft.com/en-us/excel/functions/sortby-function) preserve omitted arguments. Validate every field, order and key orientation before applying a single permutation to the full records. Test [multiple sort fields](https://www.myonlinetraininghub.com/excel-functions/excel-sort-function) with conflicting directions and ties. The [Excel sort order](https://support.microsoft.com/en-gb/excel/sort-data-in-a-range-or-table-in-excel) keeps numbers, text, logical values and errors distinct and puts blank keys last in either direction.
- [FILTER](https://support.microsoft.com/en-us/excel/functions/filter-function) propagates errors in the include vector. Check that an invalid mask cannot publish a partial list or activate the empty-result branch. The tests cover logical and numeric masks, text, actual empty cells and array-valued fallbacks.
- [UNIQUE](https://support.microsoft.com/en-us/excel/functions/unique-function) uses typed row or column identities. Include separators inside text, repeated composite keys, literal error-like strings and distinct error codes.
- Save and reopen each step while changing source data, filter flags and sort directions. Verify direct references, spill consumers, undo, recovery, blocked spills and export rejection with damaged formula or follower data. Recalculate the 15 scalar controls in a separate Calc process with caches removed. Check mixed types, text mask coercion and dynamic references separately in desktop Excel.

## Reshaping dynamic arrays

Run `node --test scripts/tests/excel-reshape.test.mjs` after building. Compare rendered values, types, stored array bounds and dependent formulas on both sides of each save.

- [WRAPROWS](https://support.microsoft.com/en-us/excel/functions/wraprows-function) and [WRAPCOLS](https://support.microsoft.com/en-us/excel/functions/wrapcols-function) accept vectors. A two-dimensional block returns `#VALUE!` and a count below one returns `#NUM!`. The count caps each group. An oversized count leaves a single group without padding. Check for occupied cells inside and just outside the resulting range.
- Preserve omitted row and column arguments in [TAKE](https://support.microsoft.com/en-us/excel/functions/take-function), [DROP](https://support.microsoft.com/en-us/excel/functions/drop-function) and [EXPAND](https://support.microsoft.com/en-us/excel/functions/expand-function). Check explicit zero separately, including `TAKE(A1:A4,0)` and the same zero supplied by a blank reference. Test negative offsets, oversized dimensions and missing cells with typed padding.
- Resize both orientations, invalidate the count, undo, redo and restore. Stale followers must disappear. Reject corrupted array bounds, formulas and follower values at export.
- Independently recalculate the nested scalar formulas in Calc with their caches cleared. Two additional width and height checks use the documented Excel result. Calc 26.8 alpha pads oversized groups in those cases. Recheck those dimensions in desktop Excel together with error-valued sources and padding.

## LAMBDA results and array ownership

Run `node --test scripts/tests/excel-lambda-arrays.test.mjs` after building. Open the exported workbook again after every edit. Compare the result types, formula text, cached values and array references with the live worksheet.

- [REDUCE](https://support.microsoft.com/en-us/excel/functions/reduce-function) can accumulate either a scalar or a rectangular block. Test [stacking split records](https://exceljet.net/formulas/split-comma-separated-values-to-multiple-columns) with VSTACK and TEXTSPLIT, including missing fields, leading zeros, a header row and DROP. Check both the direct result and an equivalent LET expression.
- [SCAN](https://support.microsoft.com/en-us/excel/functions/scan-function) retains each step. With an omitted initial argument the first item seeds the operation. Cover zero and empty-string seeds separately. Check [single-result restrictions](https://support.microsoft.com/en-us/excel/functions/byrow-function) for row and column functions, MAP, MAKEARRAY and SCAN. A nested matrix must never reach a worksheet cell as a JavaScript object.
- Confirm that a one-cell SCAN remains addressable through `#`. When REDUCE returns a scalar after a multi-cell result, discard the old followers and preserve the imported one-cell master on disk. Verify actual losses by removing a reference and corrupting the cache in the audit.
- Preserve [Excel's LAMBDA parameter prefix](https://xlsxwriter.readthedocs.io/working_with_formulas.html#the-excel-365-lambda-function) on declarations and uses, including nested scopes. Apply the parameter marker once to LET declarations and bound uses. Keep initializers in their enclosing scope and leave quoted text, qualified names and table fields alone.
- The independent Calc pass clears caches before recalculating 46 equivalent formulas. Builds that return `#NAME?` for native LAMBDA calls cannot verify those calls directly. Recalculate the native formulas separately in desktop Excel, particularly omitted SCAN seeds, unmatched MAP dimensions and recovery from an error in the accumulator.

## Splitting a range of records

Run `node --test scripts/tests/excel-split-arrays.test.mjs` after building. Keep [single-text splitting](https://support.microsoft.com/en-us/excel/functions/textsplit-function) distinct from [splitting a range](https://exceljet.net/functions/textsplit-function). A scalar can spill all fields, including a padded rectangular result. For an array, keep the input dimensions and return each element's first retained field. Cover [a one-element array from CHOOSECOLS](https://stackoverflow.com/questions/75467794/textsplit-inside-choosecols-inside-another-textsplt-isnt-working-as-expected) alongside a scalar from INDEX.

- The browser fixtures verify 199 positions across source ranges, matrices, error cases and scalar controls. Another 100 positions cover resize, failure and recovery. Check the displayed result, the saved cell type, formula, spill extent and the reopened grid.
- Exercise edits, undo, redo, downstream spills and occupied destinations. Remove a complete result cell from a serialized worksheet. Independently corrupt the master range and a cached value during export, then cancel and verify a clean save.
- The 33-position control file includes 12 independent row formulas. Clear every formula cache and all derived fields before the Calc pass. Assert the row controls and single-text spills. Some Calc builds repeat the first result down a range, so retain the original array formula for separate desktop Excel verification.

## Text extraction from arrays

Run `node --test scripts/tests/excel-text-vectors.test.mjs` after building. The fixtures check 84 list results, 49 mixed range and dependency results and 72 scalar type checks before and after saving. Compare the grid, master coordinates, typed XML values and reopened grid.

- Map the source, occurrence, case mode and boundary option across both axes. Expand singleton dimensions and return `#N/A` for missing positions along a shorter nonsingleton axis. Consume delimiter lists as a single search set. Evaluate a fallback only on a miss and select the matching row and column.
- Resize through 4, 2, 1, 5, 0 and 4 rows. Check undo, redo, occupied destinations and errors in individual input rows. A one-cell result supports `B1#`. A failed array retains its master on disk without giving dependents a live range. Damage the saved reference and error value to confirm that cancelling the save prevents a download.
- Remove formula caches and derived cells before the independent Calc pass. Some builds repeat the first text match across the range. Check both anchors and all 24 row controls using LEFT, MID and FIND. Keep direct array evaluation in Microsoft 365 desktop Excel on the separate interoperability checklist.

## Delimiter searches and split recovery

Run `node --test scripts/tests/excel-text-delimiters.test.mjs` after building. Two browser fixtures check the display, formula spelling, XML type, cached value and reopened result for 180 formulas. The Calc pass clears every formula cache and asserts a common subset of 98 results. Keep the complete browser expectations for directional boundary matches, overlapping delimiters, empty inputs, typed fallback values and errors used as padding. These behaviors can differ between engines.

- [TEXTBEFORE](https://support.microsoft.com/en-us/excel/functions/textbefore-function) and [TEXTAFTER](https://support.microsoft.com/en-us/excel/functions/textafter-function) scan from the right for negative occurrences. With `match_end`, count one extra boundary only after all real delimiters in that direction. For instance, `TEXTAFTER("a-b-c","-",-1,0,1)` returns `c`. An omitted occurrence defaults to 1. A supplied zero must raise a value error.
- [TEXTSPLIT](https://support.microsoft.com/en-us/excel/functions/textsplit-function) takes independent row and column delimiters. Remove empty records before measuring the rectangular result when `ignore_empty` is enabled. Preserve errors in delimiters and options even inside ROWS, COLUMNS and TEXTJOIN. A padding error affects only missing cells.
- Verify resizing, undo, redo, blocking, recovery and saving after an input error. A failed matrix formula retains an XLSX array master with a one-cell reference and a typed error cache. Dependents must see the failure and obsolete spill followers must disappear. The loss check must still detect missing array metadata, changed formulas and incorrect cached errors. Test each file in Microsoft 365 desktop Excel separately when available.

## Excel text escapes and multiline cells

Run `node --test scripts/tests/excel-{escaped-text,external-references}.test.mjs` after building. The browser tests open shared and inline strings, edit and paste text, refresh external values, save and reopen files. They also check spill results, manual calculation, rich text boundaries, phonetic offsets and HTML persistence. A simulated CR to LF change in a literal, a run and a formula cache must trigger the loss warning. Cancelling must prevent the download.

The editor keeps ordinary Unicode text. At the Excel boundary, follow [Microsoft’s ST_Xstring rules](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/d34ae755-c53f-4a44-a363-c6dd3ee018a4). A carriage return is stored as `_x000D_`. The literal seven-character string is stored as `_x005F_x000D_`. Apply this encoding once per text node. Formula source and hyperlink targets keep their own syntax. ExcelJS already decodes uppercase escapes in shared strings. Its reader copy canonicalizes lowercase hex digits without changing protected literal text.

Use exact stored values and the positions of CHAR(13) and CHAR(10) to check line endings. A rendered line break alone cannot distinguish CR, LF and CRLF. The independent Calc test clears formula caches and checks compatible precedents including formula-generated CR. LibreOfficeDev 26.8 alpha omitted line breaks in calculations on some imported multiline literals even when the text survived in shared strings. Keep the direct position and cache assertions for these cases and verify them separately in desktop Excel.

## Character positions and compatibility versions

Run `node --test scripts/tests/excel-character-positions.test.mjs` after building. The fixtures open identical data with compatibility version 2, version 1 and no version marker. Each mode checks 105 formulas before and after editing, including displayed results, typed caches and reopened values. Other cases exercise the File menu, CWS HTML, Excel, manual calculation, arrays, a damaged version marker and cancellation.

New blank CWS books use version 2. Existing unmarked files keep their UTF-16 unit positions. Version 2 counts Unicode code points and retains separate positions for combining marks, joiners and variation selectors. Byte-based functions keep their own rules. See [Microsoft's compatibility versions](https://support.microsoft.com/en-us/excel/compatibility-versions), [LEFT](https://support.microsoft.com/en-us/excel/functions/left-function), [RIGHT](https://support.microsoft.com/en-us/excel/functions/right-function) and the [OOXML version attributes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/294f537a-8085-415a-82ad-979e2912c316).

A legacy formula can deliberately select half a UTF-16 pair. That result may feed another expression, but the isolated unit cannot be represented in XML. The save warning permits cancellation. Continuing keeps the formula and omits its malformed cached value. A normal legacy file that never splits a pair should save without this warning. Independent recalculation checks 94 shared version 2 cases in each phase. Calc uses different rules for some line breaks, invalid Unicode inputs and boundary positions.

## Text formulas and typed results

Run `node --test scripts/tests/excel-text-results.test.mjs` after building. The fixtures exercise row-major delimiter cycles, skipped and retained blanks, full columns, typed conversions, replacements, repetitions and the 32,767-character boundary. Overflow must be catchable inside a formula before saving. Size checks apply to generated text and leave the source cells intact.

The suite checks the screen and saved XML separately. An error converted by VALUETOTEXT can have the same label as a live error while its type, IFERROR result and downstream joins differ. Tests also obstruct a spill, clear the obstruction, edit a source, and verify the array range and follower values after reopening. A fault injection checks that changing a text cache into an error triggers a cancellable save warning.

Independent recalculation uses cells with shared behavior. Some Calc versions convert logical values to numbers during joining, accept longer strings or lack the Excel conversion functions. Check these separately against the Excel expectations in the fixtures.

## Logical values and manual calculation

Run `node --test scripts/tests/excel-logical-values.test.mjs` after building. The fixtures distinguish logical TRUE and FALSE from text with the same spelling, including quoted input, text formatting, F2 confirmation and clipboard operations. The tests check visible labels and the saved cell type separately.

The manual calculation fixtures retain the old result across an edit and a save with `calcOnSave="0"`. Explicit calculation updates it. They cover both date systems, date styles on nonnumeric results, empty strings, errors, and fractional days below millisecond precision. A fault injection changes a saved logical result to a number and checks that cancelling the warning prevents the download.

The independent Calc run clears formula caches and switches manual calculation to automatic in a temporary copy. It checks shared behavior only. Calc can treat a logical reference as a number depending on its format, so the browser and the exported XML have separate assertions for those cells.

## General format in narrow columns

Run `node --test scripts/tests/excel-number-width.test.mjs` after building. Check the painted text, frozen cells and print preview with the actual font and column width. Narrow columns reduce displayed precision or use scientific notation. A column too narrow for a meaningful result shows hashes. Numeric text, explicit formats, wrapped cells and shrink-to-fit retain their own display rules. Verify that widening the column restores precision and that export and reopen preserve the underlying values and formulas.

## Cached external workbook references

After building, run `node --test scripts/tests/excel-external-references.test.mjs`. The fixtures use synthetic link parts and local files. CWS never opens their target URLs.

- Check numeric text, logical values, numbers and errors in direct references, aggregates and references returned by INDEX and OFFSET. Check the grid, saved formula, typed cache and reopened grid. Verify that a product with no numeric operands differs from a product of one.
- Keep workbook order independent of relationship names. Use two files with the same basename, a local sheet with the same name, mixed case addresses and an escaped apostrophe. Ambiguous names, stale caches and unavailable values must never borrow local data. A valid address still has coordinates when the value is unavailable.
- Select a replacement file with an uncached formula after several valid cells. Check that refresh fails atomically. Then refresh with a valid file, undo, redo, save and reopen. Exercise cancellation on link reordering and missing content types. Check for cache and target changes even when worksheet formula text is intact.
- The independent Calc run clears worksheet formula caches and keeps the embedded external source data. It asserts 52 typed results across text and numeric cases and compares three CELL contents by value. Calc can import external logical values as numbers and serialize numeric CELL contents as text. Keep the CWS type checks for all of these cases. Desktop Excel remains a separate verification step.

### Blank cells and local source refresh

The same suite runs 140 formulas in three states, at import, after refreshing from values and after refreshing from a source with an empty formula string. Each state checks the grid, typed Excel results, formulas and reopened grid. Calc independently recalculates the blank, zero and number columns after removing worksheet formula results.

- Distinguish an explicitly blank external cell from an unlisted coordinate. A known blank displays as zero in a direct reference. It stays empty for ISBLANK and aggregation. Unlisted addresses remain unavailable. A string result with an empty value counts for both COUNTA and COUNTBLANK. A numeric zero counts for COUNT and contributes to the average.
- Treat a referenced error as occupied in COUNTBLANK, including single cells selected by INDEX and OFFSET. Invalid references still propagate an error.
- Refresh only addresses listed in the link. Resolve the selected file's worksheet and shared string parts through their internal relationships. Preserve numeric serials, including sub-millisecond fractions, and read ISO dates using the source epoch. Exclude phonetic guides from cell text.
- Exercise the last requested address with six malformed inputs. A missing formula result, duplicate address or value, invalid boolean, malformed number or bad shared string index must abort the entire refresh. Save and reopen to verify the previous cache and target are intact.

## Spill ranges as references

After building, run `node --test scripts/tests/excel-spill-references.test.mjs`. Four workbooks cover 692 formula checks across 16 states. Additional tests cover blocked output, cancelled saves, undo and redo, quoting and closed external workbooks.

- Follow [Microsoft's spilled range operator example](https://support.microsoft.com/en-us/excel/spilled-range-operator). Change the number of rows and columns without changing the top-left value. Verify the worksheet, address, dimensions, conditional totals and endpoints after each edit.
- Test `B4#+1` and `1+B4#` together with multiplication, negation, a direct copy, and totals. All readers must leave B4 and its followers untouched. Verify typed caches, formula text, array extents, cleared followers and reopened values.
- Replace the source formula with a scalar of equal value. Save and reopen twice, then restore the source. Confirm the old tail stays empty while invalid. Test a blocker separately and require the compatibility warning before export.
- The Calc control copies use explicit fixture ranges for valid ANCHORARRAY calls. They clear formula and follower caches before recalculation. The native exports are checked separately. Verify original `#` expressions, text references, formula metadata, invalid anchors and cross-sheet cases again in desktop Excel.

## INDEX references and changing areas

Run `node --test scripts/tests/excel-index-references.test.mjs` after building. Six scenarios check 498 formulas and 114 spill-related cell states. Each state is checked on screen, in exported XML and again after reopening.

- Verify the [Microsoft INDEX examples](https://support.microsoft.com/en-us/excel/functions/index-function) for whole axes, non-adjacent areas and range endpoints. Change the area through a cell. An omitted selector chooses the first area. A group spanning multiple worksheets must return `#VALUE!` regardless of the selection.
- Use OFFSET, INDIRECT, another INDEX and XLOOKUP to select the source. Check the location, formula text and dependent aggregates. Compare against a literal array, which has values but no cell address.
- Select the last valid row and column on a sparse sheet. Change a valid area to an invalid one, save and reopen twice, then restore a valid area. Verify array metadata, old follower removal and refreshed `#` references.
- The independent engine recalculates exports with cleared caches. Check cross-sheet unions, area zero, computed unions and lookup value arrays separately in desktop Excel. Calc lacks ANCHORARRAY, so the test also uses a separate copy with the expected ranges for valid spill aggregates. The original files retain the Excel expressions.

## Reference-valued XLOOKUP

After building, run `node --test scripts/tests/excel-lookup-references.test.mjs`. The eight scenarios check 432 formulas across 14 workbook states. They verify grid values, saved formulas and typed caches, then reopen each export. The independent engine recalculates each file without cached values. Check twelve differences separately in desktop Excel, covering referenced logicals, endpoints on different sheets, a cross-sheet CELL address and error codes for missing sources.

- Start with [Microsoft's example 6](https://support.microsoft.com/en-us/excel/functions/xlookup-function) and use the two matched locations as endpoints of a SUM. Reverse the endpoints and move both keys. Include a result spanning several rows or columns and a range inside a lookup argument.
- Check that OFFSET and SUMIF follow the selected location, including edits outside the initial return vector. Replacing a number with a formula of equal value must update ISFORMULA and FORMULATEXT. Save and reopen between edits.
- A reference to an empty cell, an error cell, a scalar fallback and a failed lookup have different meanings. Test them independently in ISREF, COUNTBLANK and numeric aggregates. [AVERAGE](https://support.microsoft.com/en-us/excel/functions/average-function) and [COUNT](https://support.microsoft.com/en-gb/excel/functions/count-function) ignore referenced logicals.

## Lookup keys, computed tables and spill recovery

Build the app and run `node --test scripts/tests/excel-lookup.test.mjs`. Every editor case inspects the displayed values, the exported formula and its typed cache, then reopens the workbook. Portable controls also run in a separate spreadsheet engine with the formula caches removed.

- Exercise 532 lookup checks across blank, zero, empty text, logical, text and error keys, including a second save after filling a blank. An [omitted XLOOKUP key](https://support.microsoft.com/en-us/excel/functions/xlookup-function) searches for an empty cell. Check forward and reverse searches, lazy fallbacks, error propagation, and the logical ends of whole axes.
- Exercise 28 additional formulas before and after writing on both sides of a row and column boundary. Growing the viewport must leave local and cross-sheet bounds intact. Check the underlying formula cache and warning list before reopening. Legacy exact searches must return the same record for a range, inline table and transposed table.
- The independent engine is a control for shared semantics. Verify mixed-type, character-width, and unsorted binary search behavior separately in desktop Excel. A difference alone does not establish which result Excel would return.
- The 20 original MATCH and XMATCH cases distinguish a two-dimensional range, numeric text, and wildcard mode. In seven cases the independent engine uses a different error code, converts text to a number, or treats a literal asterisk as a wildcard. Preserve these as explicit expectations. See [MATCH](https://support.microsoft.com/en-us/excel/functions/match-function) and [XMATCH](https://support.microsoft.com/en-us/excel/functions/xmatch-function).
- Check [LOOKUP](https://support.microsoft.com/en-us/excel/functions/lookup-function) on mixed types, duplicate boundaries, missing results and error gaps. Keep text identifiers in lexical order. A missing output slot must never redirect the search to a different record.
- Exercise [wildcard escapes](https://support.microsoft.com/en-au/excel/using-wildcard-characters-in-searches) in both directions. Compare sheet ranges with inline arrays, FILTER and TRANSPOSE. Verify that invalid search modes propagate an error even with an explicit fallback.
- For array keys, block two spills, decline the compatibility prompt, and assert that no file was downloaded. Clear the blockers, undo and redo. Inspect the anchor refs and every follower value after saving. Edit the source after reopening and check downstream formulas and named keys again.

## Payment precision, percentile boundaries and typed statistics

Build the app and run `node --test scripts/tests/excel-rank-payment.test.mjs`. Exercise the editor, inspect formula text and cached values in XLSX, then reopen each export. The following counts exclude edits, undo and redo.

- 415 rank checks cover every hundredth, interpolation, large opposite signs, and error handling. Preserve the legacy [PERCENTRANK](https://support.microsoft.com/en-us/excel/functions/percentrank-function) spelling in XML. Verify the published [inclusive](https://support.microsoft.com/en-us/excel/functions/percentrank-inc-function) and [exclusive](https://support.microsoft.com/en-us/excel/functions/percentrank-exc-function) examples. Truncate after interpolation and keep exact hundredths such as 0.29.
- 465 statistics checks distinguish scalar arguments, references and arrays, including single-element arrays. Verify [MEDIAN](https://support.microsoft.com/en-us/excel/functions/median-function) with invalid text and check the result seen by IFERROR. Keep array literals unchanged on export.
- 234 loan checks compare payments at the beginning and end of a period with a 40-decimal-place forward schedule. Include very small positive and negative rates, zero, overflowing intermediate powers, and Microsoft examples for [PMT](https://support.microsoft.com/en-us/excel/functions/pmt-function), [CUMIPMT](https://support.microsoft.com/en-us/excel/functions/cumipmt-function) and [CUMPRINC](https://support.microsoft.com/en-us/excel/functions/cumprinc-function). Recalculate 396 portable rank cases and eight loan controls independently after removing cached results.
- Compare fixed decimal strings exactly in cells and TEXT. Check percentages, scientific masks, signed sections and grouping in FIXED and DOLLAR. A tiny numeric cache must survive even when the selected display format shows zero.

## Named references, percentage ranks and financial schedules

After building the app, run `node --test scripts/tests/excel-named-finance.test.mjs`. The 29 synthetic inputs in `scripts/tests/fixtures/excel-9e0bab1` cover 3,658 formula checks across 58 XLSX exports. Each check compares the visible result, the original Excel formula, the type and cached value in the export, and the visible result after reopening. An unexpected compatibility prompt fails the test.

- The 980 name checks distinguish numbers, numeric text, labels, booleans and empty cells. Compare direct, named, parenthesized, INDIRECT and INDEX arguments. Verify the name targets in workbook.xml after each edit.
- The 336 area and 168 offset checks follow an edited parameter into a new source rectangle, including references to other formulas. Check both the coordinates and values. A range used as an endpoint must contribute its full bounds.
- The 434 interaction checks cover value-only paste, undo, redo, changing the payment convention and comparing names with literal text. The [exclusive percentile rank](https://support.microsoft.com/en-us/excel/functions/percentrank-exc-function) cases include both observed endpoints and out-of-range queries.
- The 1,740 financial checks use a forward amortization schedule, explicit coupon dates, five day-count bases and an independently quoted price. The [PRICE](https://support.microsoft.com/en-us/excel/functions/price-function) and [YIELD](https://support.microsoft.com/en-us/excel/functions/yield-function) tests include the single-coupon rules. An inverse round trip alone could pass with the same mistake in both functions.
- Compare [published Excel results](https://fsprojects.github.io/ExcelFinancialFunctions/openofficediff.html) for Actual/360 pricing and duration. On 1980-02-15 with maturity 2000-02-28, the annual discount fraction uses (360 − 352) / 360. COUPDAYSNC still returns 13 calendar days. Check the yield against a fixed market price and include the Microsoft [DURATION](https://support.microsoft.com/en-us/excel/functions/duration-function) and [COUPDAYSNC](https://support.microsoft.com/en-us/excel/functions/coupdaysnc-function) examples.
- Test multi-period premium quotes on both sides of zero. Use a zero-coupon bond and an independently solved two-coupon quadratic. Verify the [Microsoft YIELD example](https://support.microsoft.com/en-us/excel/functions/yield-function) at 6.5% and the [PRICE example](https://support.microsoft.com/en-us/excel/functions/price-function) at 94.63. A negative yield inferred from a quote does not make a negative input to PRICE valid.
- Calc recalculates copies of all 58 exports after clearing formula caches. Compare the portable controls with the same expectations. The browser checks use independent expectations for differences in logical coercion, error codes, rank precision, day counts and single-coupon discounting. Desktop Excel validation remains separate.

## Typed statistics, financial schedules and paired inputs

Run `npm run test:excel-roundtrip` for the full suite. A focused run against a fresh build uses the following command.

```sh
node --test scripts/tests/excel-typed-statistics.test.mjs scripts/tests/excel-typed-interactions.test.mjs
```

The 51 synthetic inputs in `scripts/tests/fixtures/excel-360fe21` cover 4,004 results across 87 exports. The coverage check binds expectations to the original formula addresses. Two passes on each of 36 workbooks cover 2,150 mixed-input and 1,680 boundary results. The other 15 workbooks exercise 174 formulas through editing, paste, undo, redo and table header fills. Each pass checks the rendered grid, saved formula results and types, then reopens the downloaded file. The expected values come from the known source records, independent moment formulas and bisection in `scripts/tests/helpers/excel-statistics-expectations.mjs`.

- Keep individual cells, parenthesized references, 1x1 regions and indirect inputs distinguishable from literal arguments. Verify numeric text, logical cells, blanks, empty strings and typed errors. [SUMSQ](https://support.microsoft.com/en-us/excel/functions/sumsq-function) and [NPV](https://support.microsoft.com/en-us/excel/functions/npv-function) apply their own reference rules.
- In [XNPV](https://support.microsoft.com/en-us/excel/functions/xnpv-function) and [XIRR](https://support.microsoft.com/en-us/excel/functions/xirr-function), preserve the amount/date correspondence. Reject unequal lengths and dates before the first day. Accept subsequent payments out of order, duplicate days and fractional dates truncated to a day.
- Check lengths before selecting complete numeric pairs. Compare [CORREL](https://support.microsoft.com/en-us/excel/functions/correl-function), [SLOPE](https://support.microsoft.com/en-us/excel/functions/slope-function), covariance, pairwise sums and predictions with independent results. Follow errors through IFERROR, IFNA and ISNA. Verify that unknown formulas inside arrays or precedents block dependent caches, that cancellation produces no file, and that correcting the input restores caching.
- The independent Calc pass strips cached values and recalculates 16 exports. It checks 688 agreed results. The browser assertions also cover cases where Calc differs from Excel, including mismatched vector error codes and dates before the initial payment. Do not use agreement between two engines as the only acceptance test.

## Database calculations, table headers and clock values

Run `npm run test:excel-roundtrip` to include these cases. For a focused pass after building the app, use the following command.

```sh
node --test scripts/tests/excel-database.test.mjs scripts/tests/excel-axis-criteria.test.mjs scripts/tests/excel-header-clock.test.mjs scripts/tests/excel-clock-display.test.mjs
```

The 75 synthetic inputs under `scripts/tests/fixtures/excel-4f88758` reproduce the 4f88758 audit. The tests check the rendered grid, the saved worksheet and the reopened workbook.

- The 23 calculation workbooks cover 1,174 matrix checks, 320 isolated checks and 28 order checks across two passes. The coverage test matches the expected addresses to the original formula cells. Numeric text and logical values in database fields do not become numbers. Numeric selectors and text labels resolve separately. Omitted count fields count qualifying records. A bare text criterion matches prefixes. Calculated criteria follow relative and absolute references across edits.
- `controls.json` holds independent engine values for ordinary formula controls. The tests derive database results from the qualifying records and check that formula expressions survive. Six workbooks also run in Calc after both exports with the caches removed. For semantics where Calc differs, including relative predicates and bare text prefixes, keep explicit expectations.
- Relative database predicates using INDIRECT, OFFSET, INDEX and computed range endpoints must track reads for every record. Check shared criteria, target changes, undo, redo, export and reopen. Editing a later record must invalidate the aggregate even if the first record still fails the predicate.
- The synthetic axis tests cover 17 calculated criteria, including nested array constants, whole rows and columns, quoted sheet names and mixed references. Re-evaluate relative ranges per record, including newly populated columns outside the former used area. Keep the original predicate text on export.
- Verify [Excel worksheet dimensions](https://support.microsoft.com/en-us/excel/excel-specifications-and-limits) even when the referenced sheet is empty or contains a single value. COUNTIF, COUNTIFS and [COUNTBLANK](https://support.microsoft.com/en-us/excel/functions/countblank-function) include implicit blanks where appropriate. Match the logical shape of paired ranges across sheets and check Excel controls with cleared caches. Calc treats a formula returning empty text differently for the non-empty criterion.
- A relative predicate that moves beyond the worksheet boundary makes the affected calculation and its dependents unverified. Cancel must prevent a download. Continuing keeps the expressions and omits unverified caches, including a fallback hidden behind IFERROR. Editing the predicate to a supported expression must restore calculated caches even when the first record's Boolean stays unchanged.
- The 52 other workbooks include 16 typed and pasted label cases, 22 editor actions, all 1,440 whole minutes, six date and time batches, manual entry and six clock editing and clipboard cases. Check both the header cells and the table column identities. Exercise keyboard and ribbon fill, blocked cuts, undo and redo. Preserve original numeric time values across both workbook calendars, including those produced by adding hours and minutes separately. Keep the just-before-midnight and subsecond controls.

## Native formulas, table headings, theme colors and percentages

Run `node --test scripts/tests/excel-formats-and-headers.test.mjs scripts/tests/excel-table-intent.test.mjs scripts/tests/excel-conversions.test.mjs` after building. The normal round-trip suite discovers all three test files.

- In `excel-1192677/binary.xlsb`, edit A1 and save twice more after reopening. Check A2 in the grid, compare the original binary formula bytes and read the saved cached result. Test each supported result type, a number that outgrows compact RK storage, cancellation and an unsupported formula edit. The latter must stop the download and leave the workbook available for an XLSX save.
- Paste a swap or three-way cycle over table headings. Verify that the displayed labels and table XML agree, references still address the original fields, and a quoted label remains literal. Check workbook names through undo and redo. Clear a heading with Delete and the ribbon. Recalculate a saved copy with LibreOffice after removing its formula results.
- Inspect the theme index and tint on the original solid fill, font and top border after an unrelated change. Set explicit colors on two of those components and verify that the unaffected border retains its original theme across two exports.
- Compare typed and pasted percentages under General with cells that already have a percentage format. Check displayed precision, numeric storage and dependent formulas before saving and after reopening. Stored numbers and formulas already use fractional values.

## Worksheet references across tab changes

Run `node --test scripts/tests/excel-table-references.test.mjs` against a fresh build. The synthetic workbooks in `scripts/tests/fixtures/excel-38178e1/` share a calculated column, workbook name, validation and conditional format. The second workbook also defines the same local name with different values on three tabs.

- Duplicate tabs before and after the source, edit the copies and verify both totals independently. Move, insert and delete tabs in groups and individually. Compare grid values, workbook scopes, table formulas and the reopened file through undo and redo.
- Rename a precedent and extend the table. Delete the precedent and reuse its name. Check that broken references stay broken, string literals and external references survive, and guarded expressions keep their fallback.
- Exercise Agent operations offline through the host runtime. Check original and modified previews, apply, cancel and batch validation when an earlier step shifts or removes the target.
- Inject stale names and rules into output XML to test the export warning path. Strip formula caches from every worksheet before asking LibreOffice Calc to recalculate the copy, rename and delete cases.

## Table state across edits and reloads

Run `node --test scripts/tests/excel-table-state.test.mjs scripts/tests/excel-table-intent.test.mjs` against a fresh build to focus on table handling. These tests also run in the normal round-trip suite.

The e3479dd audit contains 135 synthetic XLSX inputs and one XLSB control. Its 116 new inputs are in `scripts/tests/fixtures/excel-e3479dd/`. The field, cross-sheet, theme, percentage and binary controls reuse the corresponding excel-1192677 fixtures. The expected values in `matrix.json` come from the chosen inputs and operations. Keep those expectations independent of the application.

- Check 24 dependent formulas for three total types and seven operations across two saves. For all 1,008 observations compare the grid, serialized formula, typed result, reopened grid and a fresh Calc run with worksheet caches removed. The second operation changes a detail amount only.
- Check total labels, blank cells, literal overrides and custom formulas against the table definition. When the worksheet and an active total definition disagree, the worksheet cell wins. Never synthesize a formula over a blank exception. Keep inactive definitions on untouched tables.
- Delete a header, first, middle, last or totals row and append a record where applicable. Verify both the live detail region and future calculated column template. Test structured references separately from A1 references.
- Check adjacent formats and validation on both axes. Verify that 60 remains valid and 150 stays invalid in a cell restricted to integers between 1 and 99, including when the preceding row has no rule.
- Move complete tables within and across sheets. Check third-sheet dependencies, references, filters, sort keys and history. Reject a partial header cut, a collision with another table, or an unsupported move before changing either region. A regular copy leaves the original table in place.
- Inject conflicting formulas, labels, bounds and validation rules into package parts. Verify that the compatibility check reports the discrepancy. The XlsxWriter inputs and the isolated corrected XML copies cover a second writer and recovery from earlier contradictory exports.

## Table edits, exceptions and totals

Run `node --test scripts/tests/excel-table-intent.test.mjs` after building. The normal round-trip suite includes these cases. The 1192677 audit used synthetic data. Its 144 XLSX inputs, XLSB control and four previously unreadable exports are in `scripts/tests/fixtures/excel-1192677`.

- Check the grid, saved formulas, result types, caches and reopened grid against the frozen expectations in `matrix.json`. Twelve edit patterns each have 36 checks after the edit and 36 after reopening and changing B3, for 864 results. The independent recalculation helper removes all worksheet caches and loads both exports in a fresh Calc profile. It also verifies custom totals and inserted-row references.
- An explicit range write owns all its cells, including blanks. A single formula can populate an empty column or update a uniform calculated column. A column containing overrides retains the original template and treats the edited cell as another exception. An optional fill or expansion that crosses a lock or a spill is suppressed as a unit. The directly permitted input remains.
- Reopen tables with hidden buttons and formulas in different column positions. Compare field identity, filter buttons and calculated formulas. The fallback reader flattens nested column children in its temporary copy only. The original table parts supply the metadata.
- Compare duplicate removal from a single cell with an explicit selection. Verify empty records, adjacent data, totals, locks, spills and undo/redo. Custom totals use retained row coordinates, including absolute and mixed anchors. The anchored and mixed samples deliberately retain the audit inputs with disagreeing table and cell formulas. After compaction both representations must match the actual total cell. For `SUBTOTAL(109,[Due])`, check 120 against the named-column control in CWS and the saved cache. Calc does not resolve this unqualified Excel syntax.
- The controls exercise header conflicts, filters, cross-sheet clipboard operations, percentages, styles and XLSB loss warnings. They do not certify full theme or binary-format fidelity. The old formula UI smoke case also verifies that a single edit preserves a populated category before clearing that column to exercise automatic propagation.

The comprehensive keyboard test exposed a minute-boundary display issue. `scripts/tests/excel-clock-display.test.mjs` checks all 1,440 minutes across multiple date serials, including the instant one millisecond before each boundary. It also fixes the test clock at 00:49 UTC, enters the time via Ctrl+Shift+semicolon and compares the rendered time and XLSX serial after reopening.

## Record boundaries and movement

After building, run `node --test scripts/tests/excel-record-operations.test.mjs`. The 90 synthetic inputs under `scripts/tests/fixtures/excel-e3dfcda` reproduce the boundary, protection, array, movement and field cases. The three cross-sheet cases, percentage, theme and XLSB controls share the inputs and interactions in `excel-reference-edits.test.mjs`.

- Each of nine workbooks has 42 expected results after sorting and 42 more after reopening and editing a price. The 756 expectations in `matrix.json` are fixed independently of the editor. Compare the rendered grid, formula text, result types, caches and reopened values. A blank record inside a table stays within its bounds.
- Strip formula caches before recalculating in a fresh Calc profile. For a table with no header, Calc 26.8 treats the first record as a header when interpreting structured references. Check the original CWS result, XML and reopened grid for all formulas. Check ordinary references in Calc on the exported workbook and all 42 formulas per round on a second copy with equivalent A1 references.
- Try a selection inside one table, a selection that crosses two tables, a locked field in an otherwise unlocked body, a spill anchor and its followers. Recheck sort keys and body bounds after appending a row. A rejected operation must leave the records unchanged.
- Verify that notes, links and validation move with records. Row visibility stays at its original coordinates. Check both the sorted amounts and an independent subtotal outside the selection. A duplicate worksheet filter over the table can change how a reader interprets hidden rows.
- Inject invalid moves, a changed type, an altered axis, a moved boundary and incorrect saved sort instructions. Check the rejection or loss message. The two conflicting-header cases still require an explicit save warning.

## Table references, sorting and duplicate removal

Run `node --test scripts/tests/excel-table-identity.test.mjs` against a current build. The 65 synthetic inputs in `scripts/tests/fixtures/excel-cff7166` cover the table and calendar cases. The four cross-sheet and percentage controls reuse the inputs in `excel-c484907`. The theme and binary controls use `excel-25adeb0`. The six control workbooks have identical Excel parts in both sets. Their interactions remain in `excel-reference-edits.test.mjs`.

- Check 42 positions in eight workbooks before and after a change to an input, for 672 results. Compare grid values, formula text, cached types and values, reopened cells and independent recalculation. The fixtures include the 1900 and 1904 calendars, punctuation, spaces and non-ASCII table and column names.
- Check direct, named and cross-sheet references after deleting, renaming or reusing a field. Reverse the order of two tables that used to collide on export. Confirm the reference still belongs to the same data after a second edit. Reject shifts that would remove just a table header.
- Sort on the live typed value, including the fraction hidden by a date or number format. [Duplicate removal](https://support.microsoft.com/en-us/excel/get-started/filter-for-unique-values-or-remove-duplicate-values) uses displayed keys. Compare only the selected fields and compact the complete records inside a table. Check formulas, ordinary ranges, partial selections, totals, neighbours, filter bounds, reapplication, undo and redo.
- Inject an incorrect defined name, table identity or filter extent with plausible cached values. Verify the loss report and confirm a cancelled export produces no download before a clean retry.

[Excel structured references](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables) treat the bare table name as its data body. [ROWS](https://support.microsoft.com/en-us/excel/functions/rows-function) therefore counts three rows for a table with three records, a header and a total. The explicit `[#All]` counts five. Emit `[#Data]` for a bare table reference to keep this meaning in readers that count the header.

The independent helper strips cached formula values on every worksheet of a temporary copy, including cells referenced across sheets. Calc 26.8 can return `#NAME?` for the standalone formula `SUM(#REF!)`. The editor, saved XML and reopened workbook must return `#REF!`. In this specific external-engine check, require a reference or name error and the exact fallback value for IFERROR. A numeric value from a newly created field always fails.

## Sort, table identity and independent recalculation

Run `node --test scripts/tests/excel-sort-and-recalculation.test.mjs` against a current build. All cases use synthetic workbooks in `scripts/tests/fixtures/excel-3c4ac2e`. The existing cross-sheet move, copy, intervening edit and percentage cases in `excel-reference-edits.test.mjs` reuse identical worksheet parts. Its theme and XLSB cases use the same `excel-25adeb0` workbooks as this audit.

- Sort records in both directions and along both axes, including mixed absolute references, a formula key and a native table. Check individual line amounts, approval flags and SUMIF, then change a price after reopening. The sum of the entire column can stay correct when individual orders are wrong.
- Opening a sorted file restores the saved record order, even if a sort key changed. Explicitly reapply the remembered sort to update the order. The editor suite checks this for a standalone range, a worksheet filter, table sort keys, colors and custom lists.
- Reject shifts that would split the table before any cell or history mutation. Check all four directions, two header edits, a safe full-width shift, entire rows and columns, rename and delete. Check both the sheet cells and the table definition after saving.
- Compare 42 formula positions in each of four books before and after a precedent edit (336 results). Cover both date systems, actual/actual year fractions, time parsing with valid and invalid dates, SUBTOTAL and AGGREGATE. Compare 22 future functions plus two controls entered by hand and imported with their file prefixes. Keep the expected file spellings independent of the exporter. See [MS-XLSX function names](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf).
- The helper `scripts/tests/helpers/excel-recalculate.mjs` removes formula caches from temporary copies of the twelve single-sheet exports. It checks the cache is absent at every target, runs Calc headlessly in a disposable profile, then checks each recalculated cell's formula presence, type and value. A missing engine or result fails the test. Desktop Excel acceptance remains a separate check.

## Formula edits, table fields and partial cell shifts

Run `node --test scripts/tests/excel-reference-edits.test.mjs` against a current build. The synthetic `excel-c484907` inputs reproduce the original copy, fill, paste and structure interactions. The format and XLSB controls reuse `excel-25adeb0`. The matrix records the source expression and the two expected results for each of 168 formulas. Check all 336 observations on screen and against saved source, cache, value type and reopened cells.

- Copy `SUM(Fees[A1])` to the right. The existing `B1` column has a different total. Verify 600 and the approval result before and after reopening. Horizontal fill should advance the single field to `B1` and return 18. Check that ordinary A1 operands still shift in a mixed expression.
- Copy formulas containing `LOG10`, `A1_Tax`, `Q1.Rate`, quoted text and anchored references. Check the four grid edges with `IFERROR`. Explicitly test both a missing name and a valid second name that could silently change the result.
- In the four local shifts, follow dependencies on the edited rows or columns, including absolute addresses, workbook names and a second worksheet. A rectangular range moves along the shift axis when its perpendicular extent falls inside the edited band. A partially intersected rectangle keeps its original boundaries. Check entire-row and entire-column controls, undo, redo and a later source edit.
- Paste using arithmetic on values, all properties and values with number formats. A malformed amount yields a typed `#VALUE!` during arithmetic. A plain value paste retains its text. Time strings use workbook units.
- Keep the planned formula or typed arithmetic result with the live edit through history and style changes. A new explicit edit replaces it. Test a model and matching XML with an incorrect reference, and an equal-value substitution in serialized XML. Cancel the warned save, retry and reopen.

These controls check numeric equality, existing labels and cancellation. The native formula, heading and format suites above check the saved formulas, automatic percentage formatting and theme selectors.

## Monetary text, elapsed time and move dependencies

The `450d31e` audit uses synthetic workbooks. Run `npm run test:excel-roundtrip` to include all interaction controls. For a focused run after building the app, use the following command.

```sh
node --test scripts/tests/excel-conversions.test.mjs scripts/tests/excel-move-context.test.mjs scripts/tests/excel-input-and-moves.test.mjs
```

- The six formula workbooks each have 42 checks. The sales workbook runs again after changing A4 to −1500. Each of the 294 observations checks the displayed result, saved expression, XML type and value, reopened result and recalculation of the corresponding archived export. The manifest records expected results independently of the old caches.
- The audit covers 58 XLSX input files. The conversion suite runs the six formula inputs, 21 amount and time scenarios, eight entry sequences, two keyboard locales and two approval workbooks. The move suite exercises 15 cuts with undo and redo. The earlier move suite also runs the three cross-sheet controls against this revision's originals. The remaining theme input is byte-identical to `excel-25adeb0/formats.xlsx`. The separate XLSB control matches `excel-25adeb0/binary.xlsb`. Their existing regressions in `excel-edit-semantics` and `excel-typed-values` cover the original controls. The 83 XLSX save/reopen operations in the audit include second saves, theme preservation checks and the sales edit.
- Entry uses the same style lookup as the writer. Explicit General on a blank cell wins over a percentage column. With an active percentage format, entering 20 or 20% writes 0.2. An imported numeric operand, a formula result or a format-only change keeps its workbook units. The rights and guard archives predate this distinction. Their editable rate cells now assert fractional XML values while preserving the locked cells and formula visibility checks.
- For clocks and elapsed time, one day equals one workbook unit. A blank calendar cell receiving only a clock keeps that fraction, regardless of the current month. Its existing date-only format can display the calendar origin. A combined date and time cell with a real date keeps its day on a time edit. Elapsed hours can exceed 24. Changing the date system does not shift the length of a duration.
- Formula conversion runs per interpreter. A text operand retains its original type for SUM and COUNT over ranges. VALUE and numeric operators request conversion separately. The save check compares the live converter with the parsed scalar even when IFERROR can hide a bad conversion. Tests also inject wrong input units, invalid XML numeric syntax and changed formula references. This check does not independently reimplement every Excel function.
- Moving formulas distinguishes literal brackets, quoted sheet names, external workbooks and table columns. The text address in INDIRECT stays literal. The cross-sheet tests verify both the carried expression and dependent formulas, then reopen the serialized workbook.

The long-number cases verify numeric storage and the explicit text alternative. Use text for identifiers exceeding spreadsheet numeric precision. The dedicated theme and XLSB suites also check native color selectors and preserved binary formula records. Desktop Excel validation remains separate.

## Input, cut and paste, and calendar audit

After the app build, run `node --test scripts/tests/excel-input-and-moves.test.mjs`. This suite also runs with the rest of the round-trip tests. Its inputs are synthetic. The source corpus is the review of `ad9527a`.

- `scripts/tests/fixtures/excel-ad9527a/formulas.json` contains five sheets of 42 expressions. The two criteria sheets and the reference sheet run again after changing B4 to 400. This gives 336 checks across eight phases. Each check covers the grid, formula source, XML type, cached value and reopened grid. The eight archived formula exports also run as inputs. Their original caches are not the expected answers.
- The 41 XLSX inputs cover those five workbooks, 19 edit scenarios, 10 entry and clipboard scenarios, three amount scenarios, three cross-sheet scenarios and a theme control. The theme control and the XLSB cancellation and confirmation check reuse the identical files in `excel-25adeb0` through the existing edit-semantics and typed-values suites. These controls do not guarantee preservation of theme bindings or of binary formulas.
- The amount scenarios verify the same total, count and approval decision after two saves. The save audit compares the live scalar operand against the stored type and value, then compares the final XML literals, formula sources and caches. A negative test simulates a text operand parsed as a number even when the XML cache agrees with the running graph.
- For an in-workbook cut, a changed source can supply a copy at a separate destination. It can no longer authorize deleting the source. An overlapping stale paste is cancelled. A complete moved reference follows its cells, including absolute addresses. Partially intersecting ranges keep their original extent. A moved formula keeps references to precedents outside its block on their original sheet. Tests cover the clipboard, undo, redo, saved XML, defined names, a third sheet and reimport.

The 14 reviewed observations have explicit expectations.

- Twelve equality and inequality checks use F5, F6 and F8 in both date systems, before and after the edit. A recognizable date string can match the same date for equality. Ordered comparisons still ignore text entries in the range. Each of the three sample counts is 1. See the [Excel comparison examples for COUNTIF and SUMIF](https://www.vertex42.com/blog/excel-formulas/sumif-and-countif-in-excel.html).
- Calendar D10 runs in each date system. The US method for January 15 through February 29, 2024 gives 30 + 29 − 15 = 44. The [Excel WorksheetFunction.Days360 method](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.days360) describes the 31st-day adjustment. The two February 29 results agree with the independent Calc check. The [worksheet help](https://support.microsoft.com/en-us/excel/functions/days360-function) describes month ends more broadly. Desktop Excel comparison remains separate.
- D5 in each calendar sheet uses one day. The initial diagnostic expectation of half a day was corrected before classification. These two checks are outside the 14 above.

## Editing, formula identity and clipboard regression

After building, run `node --test scripts/tests/excel-edit-semantics.test.mjs` for the audit of `5360b23`. It runs as part of the full suite. The 27 synthetic input workbooks in `scripts/tests/fixtures/excel-5360b23/` include all six formula groups. The tests regenerate the simulated version 8 HTML through Save As. They reuse the original theme and XLSB controls from `excel-25adeb0/`. The XLSB warning, cancellation and confirmed conversion check lives in `excel-typed-values.test.mjs`. The color control checks appearance through an unrelated edit. It allows an equivalent fixed RGB and does not certify native theme linkage.

Each row of `formulas.json` has an address, the input formula without its leading equals sign and an expected result. The suite checks all 240 addresses in the original inputs, the grid, exported XML types and values, and the reopened workbook. The groups cover 120 time extractions and comparisons, 70 calendar and date criteria cases, 20 array shape cases and 30 criteria, error and empty-text cases. Never regenerate expected results from a CWS export.

The following decisions cover the 16 cases that required review.

- For each date system, the recognized calendar string `2024/02/29` yields year 2024, month 2 and day 29. EDATE by one month gives March 29 and EOMONTH gives March 31. DATEDIF to March 1 gives one day. Check both epochs independently. A separate LibreOffice Calc run agreed on these twelve results. See [DATEDIF](https://support.microsoft.com/en-us/excel/functions/datedif-function) and [EDATE](https://support.microsoft.com/en-us/excel/functions/edate-function). Localized inputs have their own Japanese, Chinese and US controls.
- A5 in `criteriaErrors.xlsx` contains a valid index into the shared strings table with an empty text node. Preserve the text type. COUNTA, SUBTOTAL with function 3 and AGGREGATE with function 3 count nine entries, or seven when AGGREGATE ignores both errors. Calc discarded this empty string on import, so the expected values follow the [Excel COUNTA rule](https://support.microsoft.com/en-us/excel/functions/counta-function) and the source XML. The separate `zero.xlsx` control compares an absent cell with an explicit empty string and empty formula results.

The UI checks use keyboard copy, paste and Paste Special. They dispatch browser clipboard events for external plain text and HTML. Spilled results are writable only through the anchor. A separate TRIMRANGE check places a blocker before creating the array and clears it afterwards. For an automatic workbook the save check compares the identity seen by ISFORMULA and FORMULATEXT with the current model and verifies formula source as well as typed caches in final XML. Fault injection covers cancellation and retry. Manual calculation retains its existing cache policy.

## Preserving original worksheet objects

The thirteen synthetic workbooks under `scripts/tests/fixtures/office/` reproduce the audit of commit `42b2abf`. Twelve were written with XlsxWriter. The GETPIVOTDATA case adds a worksheet formula to a generated PivotTable. The button fixture stores only a macro name. There is no VBA project. The regression changes Sales!H2, inspects the saved package, reopens it in CWS and saves again.

| Sample | Required behavior |
| --- | --- |
| hidden, filter | For 1, 2, 3 and 4 with the second value hidden, SUM stays 10. SUBTOTAL(109) and AGGREGATE(9,5) return 8. SUBTOTAL(9) returns 10 for manual hiding and 8 for filtering. Check cached values, dependent cells, clearing the filter and undo. |
| inline | Resolve value metadata, the rich value, its structure, the image relationship and the PNG. The cell shows the picture. Excel stores an error placeholder together with the value metadata. Replacing the cell removes the binding. |
| empty, populated | Preserve text, author and the original note object at B3 whether the cell has a value or not. |
| btn, check | Retain the VML form button and its macro name. Keep the checkbox style extension and original boolean value separate from ordinary cell styles. CWS displays the checkbox as a read-only indicator. The browser never runs the imported form button. |
| spark, prop | Retain the sparkline group and range, and the original custom document properties. |
| table, visibility | Keep structured calculations, sheet visibility, calculation mode and local names. |
| getpivot, threed | Verify the visible results 30 and 11, preserve the source formulas, and inspect both saved caches after editing H2 and reopening. |

The suite also combines controls with notes, cell pictures with dynamic arrays, and a local PivotTable with an external cache. A separate binary metadata test checks printer settings on two different worksheets, including the actual relationship targets and byte content. External sources remain opaque and are never fetched by these tests. CWS retains supported connection definitions and warns about the unavailable refresh. It does not implement the external provider. The cancellation case adds an unhandled XML part and a worksheet extension and verifies that declining the compatibility dialog prevents the download.

Use a fresh fixture directory for each SDK run. Keep original files when the compatibility dialog flags unhandled parts. The package inventory covers identifiable parts and worksheet extensions. It cannot infer every semantic change within a rebuilt XML element.

## Formula calculation and reference coverage

### Typed clipboard values, date formats and cache consistency

Run `node --test scripts/tests/excel-typed-values.test.mjs` after `npm run build:app`. The 42 workbooks in `scripts/tests/fixtures/excel-25adeb0` include the diagnostic sources and the original exports. The formula manifest covers 103 addresses and 147 observations. Seven source workbooks exercise percentage and text criteria, differently sized lookup axes, decimal seconds and midnight carry. The checks include the grid, formula text, stored type and cache, and both new and archived exports after reopening.

The interactive tests compare ordinary paste, values, values with number formats, and formats alone. They cover overlapping ranges, a delayed browser paste event, undo, both date systems, standalone HTML and XLSX, rich text and the XLSB conversion warning. Text that looks like a date, a formula or an error must remain text. Changing a number format preserves the workbook serial. New snapshots store typed scalars. Older snapshots can still recover dates serialized as strings.

Before download, the audit compares the final worksheet parts against typed literals and trusted calculation results. The tests replay an incorrect 1904 serial, corrupt the type and value of formula caches, cancel the save and retry. Manual calculation can intentionally keep an older result and is exempt from the live cache comparison. Archived files that already lost cell types cannot always be repaired without their sources.

### Date serials, lookup arrays and run formatting

Run the focused checks against a fresh build with the following commands.

~~~sh
npm run build:app
node --test scripts/tests/excel-serials-and-arrays.test.mjs scripts/tests/excel-native-semantics.test.mjs
~~~

The 13 formula sources in `scripts/tests/fixtures/excel-13c5f53` cover 258 formula addresses and 386 observations before and after edits. The tests compare the grid, typed XML cache, original formula, reopened output and archived output. The manifest uses a period for decimals and a comma for thousands. A malformed grouping such as `1,2` stays text. Relational text criteria compare text cells only. The mixed SWITCH cases use equivalent IF and reversed comparison formulas as independent controls.

The other samples check the calendar and elapsed-time paths, multiple-key XLOOKUP, inline font effects, protected edits, HTML persistence and the XLSB conversion warning. All 64 XLSX and both XLSB samples are synthetic. Archived exports demonstrate the old behavior. In particular, a saved date that has already drifted is not a reliable source of the original date. Do not subtract an epoch offset from arbitrary historical files.

For the unedited serial samples, open and save three times. Check that compact and separated dates still agree with the unformatted serial, including the leap day. For elapsed formats compare the grid to TEXT and the arithmetic result. Change a lookup key, check the dependent total and inspect the saved array master, metadata and followers. Removing a run property at serialization must identify the affected address. Cancelling must leave the current edit intact with no download. A resized spill should be compared with the live extent.

### Native properties and calculation results

`scripts/tests/excel-native-semantics.test.mjs` retains the diagnostic workbooks from `b9ccba3`. The 14 calculation fixtures contain 318 formula cells. Editing a precedent in five of the fixtures adds 78 observations. Each of the 396 checks compares the browser display, saved expression, cache value and type, the reopened export and the archived export. The expected values come from the diagnostic cases, not the old caches. RATE has an explicit tolerance for its iterative solution. All other zero results must be exact.

The fixture named `unsupported` records nine reference expressions that used to have missing caches. The suite now requires real results for all nine. Static references resolve in the formula sheet. Literal strings remain opaque. Error propagation, typed SWITCH matches, zero amounts, numeric criteria and the serial limits of both calendars have independent controls.

`props0.xlsx` contains font effects, accounting underline, justification, border patterns, a quote prefix and row flags. Source attributes stay with their cells or axes through storage and history. The writer restores unchanged properties on private style records and checks the serialized package by location. Tests cover independent edits to a shared style, intentional clearing, undo, reordered style IDs and simulated post-serialization loss with cancellation and retry. The guard fixtures test protected cells and HTML storage. The binary pair verifies that a lossy conversion can still be cancelled.

The native suite emits 19 calculation files and four style and protection files for the Open XML SDK. Its 41 source and archived samples contain synthetic data only.

The permanent suite in `scripts/tests/excel-semantic.test.mjs` checks 156 results using the original workbooks, earlier failing exports and independent expectations under `scripts/tests/fixtures/excel-compat/`. It checks displayed results, formula text and typed caches before and after reopening. Cases include wildcard direction, empty criteria, branch errors, static A1 intersections and aggregate unions, serial zero, rounding, powers and underflow.

Two successive saves exercise inherited row and column permissions, hidden formulas, number formats, diagonal borders, gradients, hyperlink tooltips and sheet defaults. The suite also goes through HTML for protected styles. The save check compares resolved properties so an index change alone is harmless. A simulated tooltip loss after serialization must name the cell and allow cancellation without a download. A retry must retain the original tooltip.

`scripts/tests/excel-calculation-boundaries.test.mjs` checks 113 formulas against explicit results on import, after the first Excel save and reopen, after editing a precedent and after the second save and reopen. Both exports must preserve the Excel formula and the cache type and value, including empty strings and errors.

| Group | Checks | Main coverage |
| --- | ---: | --- |
| Numeric | 18 | 15 significant digits, cancellation, comparison and rounding |
| Types | 36 | Numeric and text identifiers, SUMPRODUCT shapes, reference statistics, typed error criteria, blanks and empty strings |
| References | 16 | Conditional sum and average anchors, strict SUMIFS dimensions and whole-axis INDEX |
| Parsing | 15 | Quoted strings and formats, scientific notation, missing IF operands and empty FILTER results |
| Indirect | 12 | A1 and R1C1 addresses, literal and computed references, range dependencies |
| 1904 dates | 16 | Serial zero, date-formatted references, arithmetic, TEXT and calendar functions |

`scripts/tests/excel-dynamic-calculation.test.mjs` uses the same screen and OOXML assertions for 286 more checks across 25 workbooks. An independent control seeds three stale values. Every workbook goes through two saves and two reopens. These tests cover forward dependencies, dynamic endpoints, typed blanks, actual and literal errors, logical criteria, date epochs, array arguments, prefixed formulas and conversion to text. Additional negative cases introduce and remove a cycle, cancel an unsafe export and confirm that an unknown call inside IFERROR cannot write a trusted result for itself or its dependents. A real arithmetic error handled by IFERROR still produces a valid cache.

`scripts/tests/excel-array-data.test.mjs` covers 56 expressions across four workbooks. It checks typed values, downstream spill references, multi-column selectors, horizontal sorting, invalid input and recalculation after edits. The browser keeps the original Excel formulas in the exported file.

### Offline sources for service formulas

CWS reads an explicitly named Excel table in this workbook. Editing a source row recalculates dependent formulas. Opening a document never contacts a quote, translation or RTD server. The following tables provide local values and do not provision or authenticate Microsoft services.

| Excel functions | Table name | Columns |
| --- | --- | --- |
| `STOCKHISTORY` | `CWS_StockHistory` | `Symbol`, `Date` (Excel serial or YYYY-MM-DD), `Close`, `Open`, `High`, `Low`, `Volume`. Supply one row per symbol and trading day. |
| `TRANSLATE`, `DETECTLANGUAGE` | `CWS_Translations` | `Text`, `Source`, `Target`, `Translation`. Languages use codes such as `en` and `ja`. |
| `RTD` | `CWS_RTD` | `ProgID`, `Server`, `Topic1` and subsequent numbered topics, `Value`. |

Missing or ambiguous records give an error. Without the table, the regular unavailable-function and cache policy applies. Excel uses its own service connections on recalculation. For external workbook links, the local refresh command updates typed error cells as well as ordinary data.

`scripts/tests/excel-spill-values.test.mjs` checks 185 formulas in 16 workbooks, including nested text expressions, calculated selectors, resized single-cell arrays, typed errors, padding, blanks, falsy caches and 1904 dates. It verifies the displayed cells and the exported data before and after a change and after each reopen. A separate workbook checks an unsupported expression in an array, its followers, downstream totals and recovery after replacing the formula. The SDK checks follower types and array master metadata in the saved files.

Additional cases change a reference across sheets, exercise calculated range origins and check dependent cells in a moving spill. The compiler translates only the private engine expression. A stored Excel formula must never contain engine helper names.

`scripts/tests/excel-calculation-consistency.test.mjs` creates a 28-formula workbook with explicit expected results. It compares the visible grid on open, after Save As, after changing A1 from 3 to 5 and on the second reopen. Both exports must keep each formula and the expected OOXML result type and value, including the empty string. With `CWS_NATIVE_FIXTURE_DIR` set, the SDK also checks `calculation-untouched.xlsx` and `calculation-edited.xlsx`.

The cases cover mixed numeric, logical and text inputs, dependent calculations, matched errors, blank cells versus empty text, implicit SUMIF areas, escaped wildcard lookup, formatted text and decimal rounding. Additional workbooks use incorrect starting caches to expose stale reads. They exercise whole columns, named and cross-sheet ranges, edits outside the explicit result range, the 1904 date system and a typed error alongside identical literal text. The source number must survive changes in display precision.

`scripts/tests/excel-formula-engine.test.mjs` exercises nine areas in the browser and in focused parser tests. With `CWS_NATIVE_FIXTURE_DIR` set, six additional `engine-*.xlsx` packages go through the Open XML SDK. The SDK verifies structure and relationships. Desktop Excel recalculation remains a separate manual check.

| Area | Acceptance checks |
| --- | --- |
| GETPIVOTDATA | Resolve the requested measure and member using the visible report. Reference arguments can supply field and item names. An unavailable member returns `#REF!`. |
| 3D references | Expand inclusive tab spans in aggregates. Check reversed order, spaces, renamed endpoints, text literals, a missing sheet and recalculation after an edit on the middle sheet. |
| Table references | Resolve qualified columns, nested data ranges and current-row spans against the correct table. Change a precedent on the source sheet. |
| Dynamic arrays | Recalculate spills, direct follower ranges and `#` dependents on another sheet when the shape changes but the first value does not. Resize `SEQUENCE` from a cell and nest `FILTER`, `UNIQUE` and `SORT`. Write Excel's `ANCHORARRAY` reference and verify the reopened values. |
| LET and LAMBDA | Check local shadowing, captured parameters, immediate invocation, a recursive workbook name, lazy termination and a nested REDUCE. A recursion guard returns a numeric error for excessive recursion. |
| GROUPBY and PIVOTBY | Check nested horizontal and vertical reducer vectors, variance, standard deviation, named and two-argument reducers, sorting, filters, and totals. |
| External workbooks | Read cached worksheet cells without opening target URLs. Use Data → Refresh menu → Workbook Links to select a local source file for update or replacement. Verify the unchanged original parts, refresh, undo, redo and reimport. An address absent from the cache returns `#REF!`. This does not run external queries or macros. |
| Circular calculation | Use the workbook iteration settings for numeric cycles. Check a cross-sheet cycle, an independent cycle, dependent edits, source formula persistence and cancellation after failure to converge. A nonconvergent cycle displays `#NUM!` and does not save an invented numeric result. |
| Date systems | Check Japanese era transitions, full-width characters, locale-dependent month and day order, invalid dates, Excel serial 60, the 1904 epoch, and numeric and formatted results after reload. |

The negative save tests also enter an unsupported function and decline the compatibility prompt. No new download may be created.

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

- Native export covers local, rectangular sources with unique text headings. Data cells can contain literals or formulas with verified scalar results. Formulas stay in the source cells and the cache stores the current values. A change to a formula precedent can invalidate a preserved cache even if the formula text stays the same. It supports multiple row and column fields and measures, including repeated measures, with SUM, COUNT, COUNTA, AVERAGE, MIN, MAX and PRODUCT. The report body must match a fresh calculation. The writer keeps unselected records in the shared cache. Unsupported aggregations such as MEDIAN, unresolved or erroneous formulas, unresolvable selections and manually changed reports retain their visible cells and trigger a compatibility warning.
- For an imported local pivot, keep the cache, report, associated slicers and supported timeline parts together. Changing a source value requests an Excel refresh on opening and triggers the save warning. External or unresolved sources keep the warning. Preserve a copy of the original workbook.
- A local native report can be edited when CWS can reproduce the report body and trace the entire cache group. Import reads the standard axis fields, measures, cache items and tabular slicer selection. When a linked report changes, CWS replaces its cache group together. Unchanged reports retain their XML parts with relationship and sheet IDs rebound as needed. CWS reads compatible field groups, arithmetic calculated fields and items, timeline filters and PivotChart links from native parts. Unsupported formulas, external caches and OLAP reports stay in the preservation path when unchanged.

### Interactive reports

Insert a PivotTable from a range with a header row. Drag fields into Rows, Columns, Values, Report filters or Slicers. Alternatively, select a field and click the destination heading. Move assigned chips to change their order, or change a measure's aggregation in its list. A source column may play more than one role.

Selecting several values in one slicer includes their union. Different slicers intersect. Clear a slicer to restore all its values. By default a new slicer connects reports that use the same source sheet and cell rectangle. Expand Report connections for a slicer to remove or restore one report. Disconnecting removes that field's restriction from that report only. Other slicers and field layouts stay independent. When rebuilding a local cache, CWS keeps the original control sheet, caption, style, dimensions and drawing offsets for existing slicers. After editing a source value, use Refresh. A protected report, a manual edit in generated cells or a collision at a destination blocks the linked operation. Undo and redo apply to the whole update.

Use Copy to source sheet with a starting cell such as G1 to create a separate report alongside the source data. The original report stays in place. The destination must be empty and clear of merges, spills, tables and the source range. Use the three checkboxes to show totals below the report, on its right, or under nested groups. Subtotals and grand totals use the matching source records so an average remains weighted by the actual number of records.

For a structured Excel table, select a table cell and use Insert → Slicer. Choose one or more columns in the panel. The table uses its AutoFilter criteria and the workbook stores a native slicer cache for each chosen column. Reopening matches the cache to the table and column IDs in the workbook. Selecting a cell outside a table or pivot source shows guidance when no report is active.

### Analysis and presentation

- Use Report filters for a single report. Multiple choices within a field form a union. Selections across fields, timelines and slicers intersect before aggregation.
- Use Insert → Timeline on a report or open Timeline in the field panel. Choose a date field and select a calendar year, quarter, month or day. Shift-click extends the selection. The date inputs accept an inclusive range. Use the report checkboxes to disconnect a report or reconnect it to the active period. Apply, clear and remove affect only connected reports. Text dates and Excel serials share a calendar when the source mixes both types. Selecting a month includes later records added within that month.
- Add a field to Rows or Columns before grouping it. Calendar groups keep the year. Select multiple levels on the same field to expand years into quarters and months. A slicer on that field filters the original members before grouping. Numeric groups use the specified origin and a positive interval, including the lower bound and excluding the upper bound. Select members and name each custom group. Other members remain separate.
- Choose Show values as for each measure. Available options include grand, row and column percentages, running totals, ascending or descending rank, differences, percent changes and year-over-year growth. Pick a base field for comparisons. A missing prior period leaves the comparison empty. A zero denominator displays `#DIV/0!`.
- In Calculated fields and items, name the result and insert bracketed references with the buttons. For example, `[Sales]-[Cost]` combines aggregated fields. `[South]-[North]` compares members of one axis. Expressions support comparisons, arithmetic, powers, nested numeric functions, logical functions, `IF` and `IFERROR`. A calculated item can reference a previous item from the same field. Dependencies are evaluated first. The up arrow changes the order of independent items. Circular references are rejected. Source totals exclude the extra calculated members.
- Layout and subtotals controls the tabular, outline and compact forms. Set repeated labels in tabular or outline form. A parent field can inherit the default, suppress its subtotal or place it above or below its children with its own aggregation.
- Use the arrow on a slicer to show it over the worksheet. Drag the title or lower corner to move or resize the control. Use the palette to change its color. The return arrow docks it again.
- Insert a PivotChart from the panel or ribbon. A chart on the report sheet tracks the current member rows and measures when the layout or filters change. Category, series and report buttons on the chart filter members. A value button changes its measure's aggregation. These edits use the panel's validation and undo history. Excel's hidden field buttons remain hidden. Creating a PivotChart from a data selection first creates the report.

Reports that match the header and data rows of a structured table follow that table as it grows. Refresh to read appended records. Compatible native caches reference the table by name. Excel export supports compact, outline and tabular layouts, repeated label settings, page fields with multiple selections, percentages of row, column and grand totals, running totals, differences, percent changes and ranks. Numeric intervals and compatible calendar periods use range groups. Manual groups and composite periods such as months spanning several years use discrete member mappings. Reports with different groups or calculations get separate caches. Calculated fields can combine references using the selected aggregation. Calculated items are serialized in dependency order. Calculated items refer to named members of an ungrouped field. CWS writes field-specific subtotals, linked timeline caches and controls, the native chart source and the PivotChart field button settings.

When the workbook cannot reproduce the visible result with a supported native layout, CWS offers a visible table with CWS metadata. Examples include a year-over-year calculation with missing periods, an unsupported aggregate or a calculation on a grouped member. Other applications may discard that metadata.

### Model and cache boundaries

A pivot over a structured table can use lookup fields reached through active many-to-one relationships, including chains. The fields appear as `Table.Column`. Refresh resolves the current rows, preserves unmatched fact rows and rejects ambiguous keys, cycles and missing or duplicate lookup columns. Reordered and newly added lookup columns leave the saved projection intact. CWS can also bind relationships from an Excel [model manifest](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/02c4fd22-dfcb-4cbb-abc0-05fc16dd9db0) when both tables exist in the workbook.

For multi-table reports, CWS exports an editable native pivot over a very hidden `CWS_ModelSnapshot_*` sheet. It contains the joined source data, including filtered rows. Hidden sheets do not provide confidentiality. The save warning explains that changes to the original tables require refreshing the join in CWS. A worksheet extension carries the join definition across a round trip. Applications that strip this extension leave the snapshot as the pivot source.

Selecting an external pivot with saved, rectangular detail records opens a read-only offline analysis panel. Changing the dimensions, member filter, value or aggregation there leaves the original report unchanged. Missing or incomplete records produce an explicit unavailable message. CWS preserves external connections, native cache parts, the Excel model manifest and the binary model payload. This panel operates offline. It does not contact remote OLAP servers, execute MDX or decode proprietary model storage. The Power Query editor separately supports local DAX expressions over worksheet tables.

### Source edits and visibility

For an editable local report, inserting or deleting whole rows or columns updates the source rectangle, axes, measures and slicer fields. Refresh the report after changing its records. When a newly inserted column inside the source has no heading, CWS gives it a unique name such as `Column2` so Excel can refresh the range. Inserting a column before the source moves the range and leaves the new column blank. Operations that would delete a referenced field or split a report are rejected and rolled back. Table slicers follow the column ID when columns move.

Renaming a sheet updates its dependent reports and slicer owners in the same undo entry. CWS rebinds the stored native parts on export. When a set of filters matches no records, the report retains its native fields, controls and source records. Clear a filter to restore the result.

Clearing a filter releases only rows hidden by that filter. The grid combines manual, outline and filter visibility. Excel stores a single effective hidden flag per row. CWS saves overlapping causes in a worksheet extension. When that extension is absent, CWS infers filter-hidden rows from active criteria. For files from other editors a row that was both manually hidden and filtered out can be ambiguous.

HTML retains the report configuration. For layouts that require the Excel table fallback, the workbook contains the visible table and a worksheet extension for CWS. The save warning allows cancellation before download. Other spreadsheet applications may remove that extension. In that case only the visible table is available to CWS. Keep the HTML if further editing in CWS is important.

- `scripts/tests/excel-pivot-advanced.test.mjs` covers grouping, arithmetic, report filters, periods, layouts, subtotal order, chart refresh, floating controls and structured sources. It checks the 1904 calendar, invalid ranges and reloads from saved workbooks.
- `scripts/tests/excel-pivot-interactions.test.mjs` drives the ribbon, field panel, multi-select filters, undo, redo, source refresh and failure cases. It checks unchanged native report XML, repeated Excel saves, duplicate measures, column captions and continued filtering after HTML and XLSX reopen.
- `scripts/tests/excel-group-arguments.test.mjs` covers signed totals, flat and hierarchical sorting, relative denominators, vector reducers, omitted arguments, lambda expressions, invalid filters and recalculation when the output shrinks.

### Native Excel checks

The browser tests follow relationships from workbook to cache, each worksheet to its report and each slicer to its drawing. They check the cache records, filter selections, nonsequential sheet IDs, unchanged XML, second export and cancellation of an unsupported export. To also check the generated packages with Microsoft's Open XML SDK, use .NET 8 and run the following from the repository root.

```sh
export CWS_NATIVE_FIXTURE_DIR="$(mktemp -d)"
npm run test:excel-roundtrip
dotnet run --project scripts/tests/openxml -- "$CWS_NATIVE_FIXTURE_DIR"
```

The SDK checks 319 exported fixtures in read-only mode. Twenty-three cover typed clipboard values, formatting, criteria, array dimensions and clock precision. Forty-one cover the serials, arrays and run formatting suite, including the protected workbook. Twenty-three cover the native properties and calculation suite below. Eleven cover seven formula exports and two saves each for sheet properties and protected styles. Six cover parent row and column percentages, running percentages, index, an open-ended timeline and a composite model relationship. Eight cover array operators and local data feeds before and after edits. Thirty-two cover spill values and text expressions before and after a precedent edit. Fifty-two cover the dynamic calculation cases and deliberately stale caches. Twelve cover the six calculation boundary workbooks before and after an edit. Two cover the same 28 formulas before and after editing a precedent. Twenty-one cover the write, calculation and display cases below. Two verify custom XML property links and WPS workbook metadata across consecutive exports. Four cover structure protection, sheet metadata, relative validation formulas and a resized query output. Six exercise local query steps, external query packages, discussions, protection, dynamic validation and sparse sheets. Fourteen exercise drawing, chart, conditional formatting and print features described below. These cover layout and filter combinations, a joined model snapshot, an opaque model with external cache, grouped slicers, mixed dates, dependent items, advanced display modes, the seven calculation workbooks, structured sources, shared timelines, repeated saves, calculated members, field buttons, chart bindings, percentage measures, floating slicers, shared caches, a recalculated formula in a same-sheet report, grouped totals, selective connections, custom control formatting, ordinary table filters and the source edits listed below. An optional extra path after the directory checks a desktop-saved copy too. A schema pass does not exercise Excel's refresh engine.

For the Microsoft 365 desktop check, record the platform, Excel version and build. Use a copy of `linked-2024.xlsx`. Reject any repair prompt or missing control.

1. Verify that both reports have field lists and that the Year slicer connects to both reports. The initial 2024 source total is 80. The first report shows 30 for North/Web and 50 for South/Office.
2. Select 2025 in Excel. Both reports should now show North/Shop at 30 and South/Web at 90. Clear the filter. The total across the five sales records is 200.
3. Refresh all, move Channel from columns to rows on the first report, and check that the second report keeps its own measures. Return Channel to columns, select 2025 and save the workbook under another name.
4. Close and reopen the saved copy in desktop Excel. Check the filter, both native PivotTables and their field assignments. Open the same copy in CWS, clear the filter, export and check the resulting copy again in Excel. Record any repair log or difference in row and column order before accepting.

Additional desktop tests use the following exported workbooks.

- In `formula-copy.xlsx`, verify the source formula in B2 evaluates to 28 and the same-sheet report in G1 shows 78 for North. Change E2 and refresh both reports.
- In `totals.xlsx`, check that the overall average is 40 across five records and that North and South show 20 and 70. Toggle subtotals and both grand totals.
- In `connections.xlsx`, verify that Channel controls one report and Year controls two. In `styled.xlsx`, check the custom caption, dark slicer style and position after a filter change.
- In `table.xlsx`, the two slicers leave only row 5 visible in the body. Clear both and compare with `table-cleared.xlsx`. Save, close and reopen each file before confirming the result.

- In `shifted.xlsx`, confirm both reports use B1:E7 and the filtered North and South values still add up to 80. In `renamed.xlsx` refresh after the source and one report have changed names.
- In `empty.xlsx`, clear the Channel filter and verify both reports recover their rows. In `table-shifted.xlsx`, confirm Product still filters the correct column after insertion.
- In `single-control.xlsx`, only the first slicer should remain after undo. In `hidden.xlsx`, reopen in CWS and clear both filters. Rows 4 and 5 should remain hidden.

### Desktop acceptance for grouped reports and PivotCharts

Use fresh copies of the following synthetic exports. For each case record the operating system and Microsoft 365 Excel version and build. Check the opening state, use the native controls, run Refresh All, save under a new name, close Excel and reopen the copy. Open that copy in CWS, change a filter or source value, export and reopen in desktop Excel. Check the report values, field identities, chart source, selection state and number of controls on each pass. A repair dialog, a removed object or a filter that no longer updates its linked reports fails acceptance. Keep the original and any repair log.

- In `compact.xlsx`, switch between compact and outline form. Refresh and confirm the grouped hierarchy and average subtotal still apply.
- In `rank.xlsx`, `running.xlsx` and `changePct.xlsx`, verify the date filter contains two selected dates. The South result in C3 should be 1, 40 and 200% respectively. Clear the page filter and check that West returns.
- In `dependent.xlsx`, change Sales!B3 to 33 and refresh. Expect Delta at C5 to be 53 and Derived at C6 to be 83. Check the nested Profit calculation and the solve order.
- In `hierarchy.xlsx`, clear the slicer and check the year, quarter and month levels. In `numeric-slicer.xlsx`, change Sales!B2 to 19 and confirm it remains in the 10 to 20 group after refreshing in CWS.
- In `mixed-calendar.xlsx`, verify the initial period is April 2024, both reports return South with 30, and both controls use the same cache. Disconnect one report, select another period and reconnect it.
- In `chart-actions.xlsx`, clear the category filter. Verify the average sales values for North and South are 15 and 40.
- In `model-snapshot.xlsx`, refresh the native pivot from its hidden snapshot. In CWS, change Sales!H3 to West and refresh the joined data. The two results should change from 110 and 40 to 30 and 120.
- `office-model.xlsx` uses an intentionally opaque synthetic byte sequence for binary preservation checks. It is not a functioning Power Pivot database. Use a real model workbook for a desktop model check.
- In `grouped.xlsx`, verify that North and West form Combined and that the numeric grouping uses steps of 50. The three sales values are 70, 30 and 50. Ungroup the numeric axis and regroup it. Combined should stay intact.
- In `subtotal-field.xlsx`, check the year grouping and average subtotal of 15 at D4. Change the subtotal function and restore Average.
- In `members.xlsx`, inspect the Profit field (Sales minus Cost) and the Delta item (South minus North). Before editing, C5 and D5 are 50 and 13. Change Sales!B2 from 10 to 12 and refresh. C5 and D5 should be 48 and 11, with 15 at D2. Compare with `members-again.xlsx`.
- In `calendar.xlsx`, confirm the 1904 date system and select 2025 Q1 on the timeline. Check 20 and 40 in D2 and D3. Select 2024 Q2 and check 30 in D2, including the final day of April.
- Copy `timeline.xlsx` as `sales.xlsx` in its own folder to match the original export name in the chart binding. Both reports initially show 20 for January 2025. Clear the timeline and check 40 at C4 in each report and a chart update on the second. Reselect January and verify both controls. This case uses ISO text in the original source cells. Check that Excel refresh retains date filtering without converting those cells. Compare with the typed dates in `calendar.xlsx`.
- In `floating.xlsx`, clear the West slicer and use the chart category field button to filter Region. Verify that the linked PivotTable and chart agree. Hide the field buttons, save and check their visibility again after the round trip.

Reference cases come from Microsoft’s [PHONETIC](https://support.microsoft.com/ja-jp/excel/functions/phonetic-function), [REGEXEXTRACT](https://support.microsoft.com/en-us/excel/functions/regexextract-function), [GROUPBY](https://support.microsoft.com/en-us/excel/functions/groupby-function) and [PIVOTBY](https://support.microsoft.com/en-us/excel/functions/pivotby-function) documentation.

## Drawing, text and print regression

`scripts/tests/excel-design.test.mjs` generates all inputs locally. Set `CWS_NATIVE_FIXTURE_DIR` as described above to include the following fourteen workbooks in the Open XML SDK run.

| Export | Browser checks and package checks |
| --- | --- |
| `design-fractional` | Compare worksheet pixels through a save and reopen. Check decimal font sizes, the rich-text fallback list and proportional shrinking in print preview. Printing must fit on one page while preserving the original manual break in the package. |
| `design-cycle` | Stretch and rotate nested frames with a reflection. Resize one leaf, reorder SmartArt points, then verify point IDs, sibling order, layout bytes and the reopened geometry. |
| `design-native-plots` | Reopen native stock, radar, bubble and doughnut charts, inspect the rendered SVG, edit linked cells and check both the new caches and the next reopen. |
| `design-plots`, `design-edited` | Create a group with vertical text, insets, paragraph spacing, shrinking, gradient theme stops, glow, shadow and custom dashes. Open the column and line combination on two value axes, the waterfall and the treemap. Change B2 and inspect the linked values on the second save. Check the rendered SVG for each chart. |
| `design-connector` | Drag an obstacle into the path between two attached shapes. Reopen the saved elbow and verify both endpoint IDs and site indices. Move the obstacle away and check that the detour clears. A geometry test also checks multiple obstacles. |
| `design-picture` | Widen a column under a two-cell picture, change cropping, transparency and rotation, and check the displayed size and both anchors after reopening. |
| `design-diagram`, `design-diagram-edited` | Check child coordinates after nested scaling, reflection and rotation. Compare unchanged SmartArt data, layout, style and colors to the input. Edit a node label in the model, save and reopen. |
| `design-format` | Check relative expressions against canvas pixels, positive and negative bars, x14 priority and the original fallback. Verify custom icons and formula thresholds after saving twice. |
| `design-layout` | Test CJK font fallback and line offsets, verify shrink-to-fit in preview, inspect a styled header, check that automatic page breaks precede a manual break, then compare all page ranges, scales and footers with the Chromium PDF page count. |
| `design-hierarchy` | Edit a nested member inside rotated and flipped groups. Check that its sibling stays in place. Use Enter and Tab in the SmartArt editor, change one of two identical labels, delete a parent, reopen and check the remaining node IDs and relationships. |
| `design-paragraphs` | Reopen a two-cell text box with mixed font sizes, hanging indents, bullets and numbering. Resize its column and check line height, repeated print rows and columns, and the exclusion of nonprinting objects. |
| `design-advanced` | Verify stacked areas and a line with a missing category on a reversed secondary axis. Decode the actual browser SVG for each plot. Edit both levels of a sunburst category and check the saved caches, box plot and funnel. |

The browser suite also inserts columns before and inside picture anchors, drags a picture, saves and reopens the workbook. It compares the resulting positions and sizes for fixed, move-only and move-and-resize anchors. The print test checks every page in the print surface and the page count in a Chromium PDF.

### Editing an imported SmartArt diagram

Double-click the diagram to open its outline. Enter adds a sibling. Tab makes the current line a child of the preceding branch. Shift+Tab moves it up one level. Edit or delete lines and click outside to apply, or press Escape to cancel. Label edits preserve the data point IDs. Structural edits update parent links and invalidate the affected Office drawing cache. The native layout, color and style parts remain in the package.

### Desktop follow-up

Open the fourteen exports in Microsoft 365 Excel and check for repair prompts. Edit a SmartArt label in Excel, move a connector endpoint, change a chart source value and confirm both axes and ChartEx plots refresh. Save and open the copies in CWS. Compare print preview with the same installed fonts, paper size and printer margins. SDK schema and relationship validation cannot check these interactions.

CWS lays out a process or hierarchy from the semantic graph. Excel controls the precise Office layout and theme rendering. A browser can substitute fonts, chart shapes and icon glyphs. Use the same installed fonts and printer settings when comparing page breaks. Untouched native XML remains authoritative for effects and chart types outside the renderer's coverage.

## Data tools, automation and additional formats

Run `node --test scripts/tests/excel-data.test.mjs` against a fresh application build for the focused checks. The suite uses local workbooks and intercepts outbound requests. Its SDK fixtures are included in the command above.

### Query ownership, typed cells and calculation precision

`scripts/tests/excel-integrity-roundtrip.test.mjs` loads, edits where applicable, exports and reopens 21 synthetic cases. Each case asserts the displayed cells and the saved result. Set `CWS_NATIVE_FIXTURE_DIR` to include these exports in SDK validation.

- Move a loaded query with row and column insertion, delete its output, and simulate a missing table ID. Refresh must follow the surviving table and leave unrelated cells alone. Whitespace and hidden values count as occupied even if no label is visible.
- Check typed text and nulls from M, CSV and DAX, including identifiers, leading equals signs, empty rows, nested filters, and negative controls. Check the native string and formula types after saving.
- Compare constant and formula formats and test displayed precision, manual calculation, dynamic spill shrinkage, cross-sheet dependencies and formula controls. The engine-only precision wrapper must never leak into the exported formula.
- Compare workbookPr and sheetPr attributes after an untouched save. These settings travel with their owning workbook or worksheet independently of package-level custom XML.

### Write integrity and export checks

Run `node --test scripts/tests/excel-write-integrity.test.mjs` after building the app. The suite generates its own workbooks. It reproduces the eleven original diagnostics and adds tests for allowed writes, unsupported sheet metadata, comparisons and output boundaries.

- CSV refresh must leave the original cells and query range intact on conflict. A protected destination must permit the entire write, including new cells and cells cleared by a shrink. A refresh cannot confirm an overwrite on behalf of the user. Undo must retain unlocked blank cells so the next refresh still works.
- Shrinking a filtered table must keep one result table with its original identity, clear stale values and leave the source untouched. Check both the displayed cells and table references after export. Repeat with an empty result, then expand the result, refresh again and verify the total after reopening.
- An explicit macro invocation that encounters a locked cell must roll back earlier cell changes and leave the last successful run time unchanged.
- Excel structure protection, password attributes, sheet code names, default phonetic settings with their font and ignored error ranges must survive export. Selected unsupported elements such as cell watches trigger a compatibility warning if missing in the saved package. The check covers known elements and does not guarantee arbitrary XML extensions.
- Keep separately anchored relative validation formulas independent. Insert a row and a column to check that the anchor, mixed references and ignored error ranges follow the edit. Check a blocked spill and nested subtotals before and after writing, including the exported formula caches.
- M integer conversions use ties to even. Values outside the safe integer range are rejected. DAX loose equality treats a blank as the corresponding zero, empty string or false. Strict equality keeps blanks distinct.

### M and DAX in the query editor

Open Data → Get Data → Other Sources → Blank Query. Select M or DAX, enter an expression, choose **Add step** and inspect the preview before loading it. A step can use `Source` for the previous table. For example, enter the following M expression for a table named Sales.

```text
let
    T = Excel.CurrentWorkbook(){[Name="Sales"]}[Content],
    Typed = Table.TransformColumnTypes(T, {{"Qty", Int64.Type}}),
    Positive = Table.SelectRows(Typed, each [Qty] > 0)
in
    Table.Group(Positive, {"Region"}, {{"Units", each List.Sum([Qty]), type number}})
```

With an active relationship from Sales to Prices, this DAX expression uses a lookup and a filtered total.

```text
EVALUATE ROW(
    "Amount", SUMX(Sales, Sales[Qty] * RELATED(Prices[Price])),
    "East", CALCULATE(SUM(Sales[Qty]), Sales[Region] = "East")
)
```

The local evaluator supports a subset of M table transformations, row expressions, arithmetic, common aggregate functions and DAX iterators. It reads local table values and follows unambiguous relationships. It does not host the Microsoft Mashup or VertiPaq engines. External connectors inside M and arbitrary DAX measures are outside this interpreter. Unsupported expressions raise an error before the editor appends the step. Check the destination before refreshing a query.

Native DataMashup, properties, query-table definitions, connections and binary model data are preserved separately. Recognized embedded M queries are available for explicit preview. Editing the local recipe leaves the original embedded program intact. Local expression steps loaded from a blank query into cells round-trip in CWS custom XML with the saved result. Excel can read the worksheet result. Native authoring of Power Query packages and Power Pivot measures remains a desktop task. For unsupported step combinations the save warning identifies the affected query. Keep the editable CWS document as well.

### VBA and collaboration

- Run a macro explicitly in the editor. Named Subs, Functions, positional arguments, simple ByRef variables, ByVal, optional defaults, range aliases and With blocks use the existing spreadsheet interpreter. Unsupported calls appear in the execution report and do not advance the last success timestamp. An unsupported call or denied write rolls back the current run or debugger step. An explicitly run module can handle its own range assignments with Worksheet_Change. Application.EnableEvents controls the handler within that run. Opening or editing a file never runs a macro automatically. COM, ActiveX, operating system access, automatic events and the full desktop VBA runtime are outside the interpreter. Retain imported VBA projects in XLSM or XLTM.
- Threaded comments retain authors, identifiers, parent links and resolution. A new reply reopens the thread. The regression saves twice and reopens the worksheet to verify the posts. No remote collaboration service is contacted.
- List validation reads spill anchors, names and cross-sheet ranges. Custom validation moves relative references from the original anchor. The tests check both an accepted edit and cancellation of a rejected edit after reimport.
- Worksheet protection distinguishes unlocked cells, open ranges, password-gated ranges and restricted access lists. Use the sheet tab's Unprotect dialog to authorize a password-protected range for the live sheet. Temporary grants do not persist. Directory identities cannot be verified offline. Worksheet editing restrictions do not encrypt the file.

### Size and format boundaries

Sparse imports visit existing cells and inherited styles. Package readers share decompression during one open. Repeated image bytes can share a media part while retaining separate anchors. The automated cases cover a reference from another sheet to XFD1 and row 4000, a conversion beyond the BIFF8 column limit and twenty placements of a repeated image.

XLS writes BIFF8. XLSB writes a binary workbook package. A same-format save can return the unchanged original binary. For supported edits to existing scalars, CWS uses the original workbook stream or sheet relationships to locate records, then reopens the result in memory to verify the edits. The text writer accounts for shared references across sheets. BIFF8 edits preserve stream sizes. XLSB inline text can grow or shrink when no binary index needs its old offset. A supported XLSB scalar edit keeps the original formula records, updates the typed result fields and checks the decoded expressions and values before download. If this cannot be done safely, including when a new or changed expression would need to be compiled to XLSB, save as XLSX. Rebuilding a legacy XLS or converting an unsupported object can still lose information. Review the warning before proceeding. An out-of-range XLS or a formula without a usable result can block conversion. XLTX and XLTM use template content types. Desktop Excel checks for live connectors, complex models, macro execution, threaded mentions, rights enforcement and template opening behavior remain separate from browser and SDK validation.

## P1-05 through P1-13 regression checklist

Run the browser and SDK commands above against the same fresh fixture directory. The automated checks exercise CWS and exported files. Desktop Excel, remote services and platform-specific controls need separate hosts.

| Area | What the tests verify | Boundary to check on another host |
| --- | --- | --- |
| P1-05 | Year, quarter and month comparisons match the same period of the previous year within the same independent dimensions. Missing periods stay empty. In `yoy.xlsx` the visible result is 175%. Excel gets an editable percentage difference only for consecutive year buckets with equivalent results. Calculated item positions use the expanded native axis. Reopen and refresh both parent percentages, running percentages and the index. Verify parent values using raw records with hidden subtotals. | Refresh and edit calculated items and base fields in desktop Excel. CWS records calendar intent in its own extension. |
| P1-06 | Connect and disconnect reports, reopen mixed dates across years, retire one of two selected members and refresh both reports. A wholly missing selection must never become an unrestricted filter. Change a source date after reopening a one-sided timeline on a 1904 workbook. The open bound must include new matching dates. | Check Excel's interactive connection list and the timeline after refresh. |
| P1-07 | Lookup fields follow column names through reorder and extension. Disabled links remain inactive. Each connected report resolves its own projection. For a saved external detail cache, select members and clear the filter. Compare the original model and connections after two saves. Join by multiple columns, reopen and refresh the projection. Reject ambiguous matches without leaving partial columns. | Offline analysis needs saved detail rows. There is no live OLAP session or writer for the embedded binary data model. |
| P1-08 | `engine-span.xlsx` combines whole-column references across sheets, text and numeric iteration and a spilling MAP. The recursive named LAMBDA, nested closures and changing spill ranges also run in the suite. Iteration must resolve ROW() and COLUMN() at the formula address. Sparse range lookup covers 10,000 candidate nodes. | Check recalc on open, full recalc and a changed source in Excel. |
| P1-09 | Join on multiple keys, expand one-to-many matches, unpivot and refresh grouped DAX measures and variables after changing a source table. Verify M right anti and semi joins, tail operations, DAX set operations and TOPN with ties. Refresh a saved ranking after changing source data. | The local evaluator implements a subset of M and DAX. External credentials and Microsoft connector runtimes are outside this test. |
| P1-10 | An explicit macro can address worksheet ranges by name and relative Cells, invoke an in-module change handler and suppress events. Unsupported statements roll back earlier writes. Check named and omitted arguments, duplicate parameters and two ByRef arguments sharing a variable. | Browser tests cannot execute a native COM server or ActiveX control. |
| P1-11 | Enable **Sync tabs** in both copies of an existing Excel discussion. Reply and resolve in one tab, keep a draft in the other, then save both and compare reply IDs. Test disjoint edit ranges, whole rows and columns, invalid areas and grant revocation. Keep two threads subscribed. Disabling sync on one must leave the other active and a remote reply must preserve the draft. | Each thread must be enabled separately in both tabs on the same origin. It shares new replies and resolution changes only. It requires a secure browser context with BroadcastChannel. It provides no remote coauthoring or directory login. Unresolved ACLs stay locked. |
| P1-12 | Verify byte identity before editing, then change a number in XLS and XLSB. Compare unaffected package parts, reopen and inspect the actual cell value. Check cancellation on a conversion that would flatten formulas. Reopen after text edits, including fragmented XLS streams, shared strings across sheets and XLSB tabs with reordered part paths. | Changes that would corrupt offsets or other cells sharing a string require conversion. Structural edits still require conversion. Cached results in untouched binary formula records may need recalculation in Excel. |
| P1-13 | The dependency test traverses 40,000 nodes. The browser benchmark saves 1,800 rows of dependent formulas and 120 placements of a shared image three times. It checks the final formula, cached result, image anchors, media count and reload. Repeated placements with identical dimensions share a WebP encode during one save. A new save starts with an empty cache. | Look for `CWS-BENCH` and `SCC 40k ms` in the test output. Heap figures are Chromium JS heap after collection. Compare like-for-like machines and workloads. No hardware-dependent timing threshold is imposed. |

## Preservation rules

### Workbook XML and vendor metadata

Run `node --test scripts/tests/excel-private-xml.test.mjs` against a fresh build. The synthetic workbook has two custom XML documents with nonmatching property file numbers, a WPS `woinfos` part and a relationship ID that conflicts with the generated workbook.

- Compare payloads, property parts and their relationship files byte for byte on both exports. Check the effective content type and resolve each relationship from its owner. Workbook relationship IDs may change when the new workbook already uses them.
- Store and reopen a CWS HTML copy with a local query recipe. The query writer owns local expressions and native DataMashup. The other custom XML documents keep their own targets.
- If a property target is missing, external or outside the package, warn before saving and allow cancellation. Continuing must omit the incomplete group while keeping independent groups intact. Unbound parts still trigger a warning.
- CWS retains opaque vendor XML without evaluating it or updating vendor-specific data inside it.

### Other Excel objects

Keep source objects and editable workbook data separate. Compare object properties, excluding generated previews and data caches. Reuse unchanged source XML where its relationships can be rebound. Restore each object independently so an unrelated cell edit does not replace a chart or drawing with a picture. Respect explicit deletions and changed print settings.

Complex grouped drawings, unusual chart types, conditional-format extensions, external connections and embedded objects can still lose detail. Retain an original workbook and use the warning dialog to cancel if those details matter. Excel and a browser can render fonts, icon sets and printer-specific layouts differently. The automated checks do not launch desktop Excel.

## Array evaluation and explicit intersection

After building, run `node --test scripts/tests/excel-{array-context,spill-references}.test.mjs`.

- [Excel's implicit intersection operator](https://support.microsoft.com/en-us/excel/implicit-intersection-operator) selects the matching row or column of a reference. A calculated array selects its top-left item. Verify unary `@`, native `_xlfn.SINGLE`, mixed array arithmetic, quoted text and structured table references separately. Test invalid intersections, a range reduced to one cell, and edits that restore the original extent.
- [Excel's array evaluation rules](https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2) matter even for scalar totals. Compare `SUM(A4:A6*2)` with `SUM(A4:A6)*2`. The former requires array evaluation in the saved file. It must not own any neighboring cells in the editor. The latter can remain an ordinary formula.
- The scalar reduction fixture uses 28 formulas in three states. Remove all formula caches and recalculate the original Excel formulas with an independent engine. Verify zero values, conditional expressions and normal scalar controls. The spill-based comparison uses separate copies with explicit source extents because Calc does not resolve ANCHORARRAY. Include both operand orders in the independent checks.
- Simulate the loss of the array marker during the post-write audit. The warning must identify the cell. Cancel and check that no file was downloaded, then save again and verify the reopened result.
- Repeat the round trip with a one-cell array total inside a merged block. Only the top-left cell owns the formula. Verify the merge extent and a dependent cell after replacing an input with zero and restoring it.

## INDIRECT and dynamic whole-axis references

After building, run `node --test scripts/tests/excel-indirect-ranges.test.mjs`. The suite covers 798 formula checks across ten workbook states. [Microsoft's INDIRECT documentation](https://support.microsoft.com/en-us/excel/functions/indirect-function) describes supported reference modes and invalid or closed references.

- Compare literal, concatenated and cell-supplied A1 and R1C1 addresses. Whole-column height is 1,048,576 and whole-row width is 16,384 even when only a few cells exist. Check COUNTBLANK, last-cell INDEX, relative offsets and conditional aggregation. Add data beyond the original used area, retarget the source, shrink a spill and reopen after every operation.
- Resolve quoted sheet names without dropping punctuation. Compare direct and indirect references when the case differs. Keep distinct sheets with similar names independent. An unknown sheet, closed workbook, malformed suffix or function text must not resolve to a local cell.
- Check displayed values, formula text, typed caches and reopened values. For independent recalculation clear both formula caches and spill followers. The native Calc assertions exclude unsupported spill syntax and selected closed-workbook metadata cases. Keep these cases in the editor and export checks and verify them separately in desktop Excel.

## Print areas, workbook objects and document properties

Run `npm run build:app` followed by `node --test scripts/tests/excel-object-*.test.mjs` for the focused checks. Both suites also run in `npm run test:excel-roundtrip`. The PDF reader is a development dependency and stays out of the web app.

The 30 independent XlsxWriter workbooks in `scripts/tests/fixtures/excel-objects` use synthetic data. Each of the 100 original scenarios opens the source afresh, performs the requested browser action, saves, reopens and compares the grid. Checks also inspect the resulting OOXML. The 12 print cases open six original files and six saved versions. Chromium produces real PDF bytes. PDF.js reads page counts and text independently of the print DOM.

- Check both print areas, titles, breaks, first page offsets and continuous page numbering. The split report must include 9,100 in the first area and 350 and end-col in the second. Test the last row and column after insertions.
- Check header and footer pictures through the VML relationship chain, including separate first, odd and even page slots. Compare the original PNG bytes and decoded browser images. Render the final PDF and measure the logo to catch clipping by the table even when the image object is present. Missing resources must trigger a cancellable save warning.
- Compare sparkline anchors and sources, chart series and internal link destinations after edits. Follow the links from Review and check both the address and the displayed target. Invalid internal links must stay inside the editor.
- Exercise continuous validation through insertions on either axis, dissimilar neighbors, rejected input, text paste, undo and reopen. Check document fields through ordinary saves, edits and HTML, including explicit privacy filtering.
- Inject changes into the final package while keeping object counts constant. Cancelling the compatibility prompt must leave the download list empty. Independent chart sheets still trigger a warning. Moved notes must survive normal saves without a warning. An injected mismatch in the VML visibility flag must trigger a cancellable warning.

The fixture checks use the CWS policy of following the referenced record and extending a continuous validation rule. Excel desktop behavior for fixed-address links, insertion choices, manual page breaks and device-dependent pagination remains a separate comparison.

## Notes, conditional formatting, combination charts and RTL views

Build with `npm run build:app` and run `node --test scripts/tests/excel-review-preview.test.mjs`. The full Excel round-trip command includes these cases. The tests reuse four workbooks under `scripts/tests/fixtures/excel-objects` and generate variants in memory.

| Fixture | What the regression checks |
| --- | --- |
| `foot.xlsx` | Insert and delete rows and columns, undo, remove one note and reopen through HTML and XLSX. Check each author's rich text, VML shape ID, anchor offsets, margins and visibility. Deleting row 3 moves the visible note to C3 and the hidden one to C4. |
| `color.xlsx` | A linked x14 data bar inherits an omitted display flag from its standard rule. An explicit extension value wins. Inspect canvas pixels, frozen cell content, formula input, the printed PDF and both original XML flags. |
| `combo.xlsx` | Change the fourth price from 100 to 123. Check both axes, percentage error lengths, the fitted equation and R², both rows of the chart data table, the native cache and printed PDF text. Edit a separate custom error range and check that its preview and native cache update. |
| `view.xlsx` | Open Review at desktop width, narrow the viewport, navigate with arrows, zoom, edit a distant column and return. Check canvas ink and cell positions, switch direction and reopen XLSX and HTML. Scroll a frozen variant and verify the sticky column, selected address and frame. |

The preview computes linear, polynomial, exponential, logarithmic, power and moving-average trends from the current series. It supports vertical fixed, percentage, standard deviation, standard error and custom bars. Unsupported axes, unavailable fits and insufficient chart space produce visible preview notices. The original Excel chart XML remains the source for unedited chart definitions. Desktop Excel verification of rendering, the omitted x14 flag and printer-specific output remains a separate check.

## Whole-editor review after the chart and RTL fixes

The identifiers here refer to the whole-editor review after the 30-workbook object audit. The earlier feature matrix used different numbering. Open **Compatibility** next to the sheet tabs to inspect the current workbook. The feature table is created on demand. It distinguishes local evaluation, cached results, preserved dependencies and unavailable operations.

| Review | Automatic acceptance | Boundaries |
| --- | --- | --- |
| P1-05 | Open the native Report chart sheet in its original position, including a middle tab. Decode the rendered chart, change source data, rename its sheet, save through HTML, inspect native chart formulas and caches, and reopen. An invalid drawing relationship triggers a cancellable warning. | Uses the drawing editor. A chart sheet with new grid content or extra unhandled relationships cannot be silently converted to a native chart sheet. |
| P1-06 | Verify the F8 button position relative to E9, visible caption, macro binding and inert click. Inspect ActiveX control ID, owner relationship and binary after two saves. Inject a broken shape ID and cancel. | VML appearances are approximations. No COM or ActiveX runtime is loaded. |
| P1-07 | Check the native XLS and XLSB patch paths and the address in the failed formula rewrite diagnostic. A changed record type, layout, formula, style or object can require conversion. A verified unchanged snapshot may reuse the original file after undo. | Arbitrary new formula token streams and structural rewrites still require XLSX. Cancel before converting if the original format is required. |
| P1-08 | Exercise OLE encryption markers, BIFF FILEPASS and rights-management metadata. Verify that a failed replacement keeps the previous title and unsaved edit, and displays the failure. | Container recognition only. Use an authorized Excel installation to open or re-encrypt such files. Sheet locks and editable ranges are separate. |
| P1-09 | Preview a native M definition against supported local inputs. Keep the original Mashup and query table. A controlled JSON refresh changes cells and a subsequent HTTP 503 leaves the last good output and a failure state. | CWS stores supported M and DAX expressions in its own XML. Other CWS query definitions use HTML. Editing a local recipe does not recompile an embedded native program. |
| P1-10 | Check external cache timestamp, model relationship, offline pivot filters, binary identity, and local DAX refresh over related tables. The panel omits connection strings. | The timestamp comes from file metadata. A missing timestamp stays unknown. There is no live XMLA session or binary model editor. |
| P1-11 | Check success and rollback through the local VBA interpreter. Inspect the opaque VBA project in XLSM and XLTM. The panel shows the last run in this session, writes and issue counts. | The local interpreter supports a subset of Excel automation. Native VBA projects, host events, COM and UserForms require a compatible host. |
| P1-12 | Check independent browsers, concurrent writes, duplicate delivery, stale edits, permissions, server restart, history pagination, literal text and explicit restore. | See [shared cell versions](workbook-revisions.md). This is opt-in per-cell version sharing with manual application. It does not implement Microsoft cloud workbook synchronization. |
| P1-13 | Inspect task-pane, web-extension and internal resource relationships across two exports. Unsupported external dependencies remain subject to the loss warning. | No add-in code or Office Scripts run on import. A cloud script without a package entry cannot be discovered locally. |
| P1-14 | Check the original cached results of PY and CUBEVALUE across repeated saves. Editing the expression invalidates the prior result. The save dialog identifies offline results. | The original value can be stale. No Microsoft data service or Python runtime is contacted. |

Run the full browser and workbook suite with `npm run test:excel-roundtrip` and the comprehensive editor scenario with `npm run test:e2e` against a private local server. The revision tests need Node.js 22.13 or newer with `node:sqlite`. All credentials and protected-container fixtures in those tests are synthetic. Microsoft 365 desktop, tenant authorization and online provider acceptance remain independent checks.
