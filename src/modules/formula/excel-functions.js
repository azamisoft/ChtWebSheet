import { characterOperation } from "./character-positions.js";
import { arrayText, valueText } from "./text-results.js";
import { explicitIntersection, selectorSlot, validArraySize } from "./array-context.js";
import { intersectValue, referencePosition } from "./runtime-references.js";
import { integerBoundary } from "./excel-arithmetic.js";
import { registerDataFunctions } from "./excel-data-functions.js";
import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";
import { registerTracking, resetFormulaReads } from "./calculation-state.js";
import { namedOperand } from "./named-references.js";
import { mapsArgument, matrixFunction, referenceCall, referenceProducer, spillOperand } from "./reference-compiler.js";
import { calculationError, errorCode, unwrapArgument } from "./excel-values.js";
import { roundDecimal } from "./display-precision.js";
import { exportSpillReferences } from "./excel-references.js";
import { externalPosition, externalRectangle } from "../workbook/excel-external-links.js";
import { traceBranches } from "./conditional-arrays.js";
import { cellExpression, registerClosures } from "./lexical.js";
import { pivotValue } from "./pivot-value.js";
import { activeArrayEntry } from "./excel-arrays.js";
import { aggregate } from "./grouping.js";
import { evaluateGroup } from "./group-arguments.js";
import { arrayMaster, arrayTarget, spillBlocker, trimMatrix } from "./excel-arrays.js";
import { byteOperation, convertJapaneseWidth, phoneticReading } from "./excel-text.js";
import { regexValue, wildcardSearch } from "./excel-regex.js";

import { functionSpelling } from "./function-spelling.js";

// The engine can unwrap a single result before the spill wrapper runs.
// Only mapped arguments determine shape. Lists used for searching and
// optional fallback values do not turn a scalar hit into an array.
function mappedArray(node, reads, input = false) {
  const arg = unwrapArgument(node);
  const name = arg?.procedureName;
  // Arithmetic, comparisons and concatenation preserve the mapped axes.
  // A reduction below the operator still consumes its own ranges.
  if (arg?.type?.endsWith("_OP"))
    return arg.left
      ? mappedArray(arg.left, reads, true) || mappedArray(arg.right, reads, true)
      : mappedArray(arg.value, reads, true);
  const selected = reads.get(arg?.args);
  if (selected) {
    for (const child of selected) if (mappedArray(child, reads, true)) return true;
    return false;
  }
  if (/^TEXT(?:BEFORE|AFTER)$/.test(name))
    return arg.args.some((child, i) => i !== 1 && i < 5 && mappedArray(child, reads, true));
  if (matrixFunction(name)) return true;
  // Mapped arguments can shrink to one position. Search ranges and other
  // whole-range inputs do not give a scalar result a spill identity.
  if (name && arg.args?.some((child, i) =>
    (selectorSlot(name, i) || mapsArgument(name, i)) && mappedArray(child, reads, true))) return true;
  // An explicitly sized OFFSET or computed address can collapse to one
  // element under arithmetic. Reductions stop the walk above this point.
  return input && (name === "CWSSPILL" ||
    (name === "CWSOFFSET" && arg.args.length > 3) ||
    (name === "INDIRECT" && unwrapArgument(arg.args[0])?.type !== "STRING") ||
    ["ARRAY", "CELL_RANGE", "ROW_RANGE", "COLUMN_RANGE"].includes(arg?.type));
}

export function excelFunctionNames(text, output = false) {
  if (typeof text !== "string") return text;
  const source = explicitIntersection(text);
  return output ? functionSpelling(exportSpillReferences(source), "xlsx") : functionSpelling(source, "engine");
}

export function registerExcelFunctions(Plugin, api) {
  const {
    string: S,
    integer: I,
    any: A,
    number: N,
    bool: B,
    valueError,
    notFound,
    referenceError,
    model,
    range,
  } = api;
  const opt = (type, defaultValue) => ({ ...type, defaultValue });
  const zero = opt(I, 0),
    one = opt(I, 1);
  const definitions = registerClosures(Plugin, api);
  definitions.CWSTRACK = registerTracking(Plugin, A);
  // Only coerce an empty reference at the result boundary. Consumers such
  // as AVERAGE and ISBLANK must receive the original empty argument.
  const evaluateResult = (plugin, node, context) => {
    const value = plugin.evaluateAst(cellExpression(node), context);
    return value?.procedureName === "LAMBDA" ? calculationError() : value;
  };
  definitions.CWSCELL = {
    method: "resultCell",
    sizeOfResultArrayMethod: "dynamicArraySize",
    parameters: [A],
    vectorizationForbidden: true,
  };
  Plugin.prototype.resultCell = function (ast, context) {
    // A lazy branch can stop reading its previous reference.
    resetFormulaReads(this.dependencyGraph, context.formulaAddress);
    const value = evaluateResult(this, ast.args[0], context);
    return value === EmptyValue ? 0 : value;
  };
  // SCALAR passes errors to the converter and vectorizes over ranges.
  // ARRAYTOTEXT consumes its entire input, including a single error value.
  definitions.VALUETOTEXT = { method: "valueText", parameters: [api.scalar, opt(N, 0)] };
  Plugin.prototype.valueText = function (ast, context) {
    return this.runFunction(ast.args, context, this.metadata("VALUETOTEXT"), valueText);
  };
  definitions.ARRAYTOTEXT = { method: "arrayText", parameters: [A, opt(N, 0)], vectorizationForbidden: true };
  Plugin.prototype.arrayText = function (ast, context) {
    if (!ast.args.length) return valueError();
    const input = this.evaluateAst(ast.args[0], context);
    const meta = this.metadata("ARRAYTOTEXT");
    return this.runFunction(ast.args.slice(1), context, { ...meta, parameters: meta.parameters.slice(1) },
      format => arrayText(input, format, api.referenceDimensions));
  };
  const refAddress = (arg, context) =>
    (arg?.reference || arg?.start)?.toSimpleCellAddress(context.formulaAddress);
  definitions.GETPIVOTDATA = {
    method: "pivotData",
    parameters: [A, A],
    repeatLastArgs: 1,
    vectorizationForbidden: true,
    isVolatile: true,
  };
  Plugin.prototype.pivotData = function (ast, ctx) {
    const at = refAddress(ast.args[1], ctx);
    if (!at || !model()) return referenceError();
    const scalar = (node) => {
      const v = this.evaluateAst(node, ctx);
      return v?.data?.[0]?.[0] ?? v;
    };
    return pivotValue(
      model(),
      this.dependencyGraph.sheetMapping.getSheetName(at.sheet),
      at.row + 1,
      at.col + 1,
      scalar(ast.args[0]),
      ast.args.slice(2).map(scalar),
      referenceError(),
    );
  };
  const axisName = node => /^(?:CWS)?(ROW|COLUMN)$/.exec(node?.procedureName)?.[1];
  for (const name of ["ROW", "COLUMN"]) {
    definitions["CWS" + name] = {
      method: name.toLowerCase(), parameters: [A], vectorizationForbidden: true,
      doesNotNeedArgumentsToBeComputed: true, isDependentOnSheetStructureChange: true,
    };
  }
  definitions.CWSSINGLE = {
    method: "singleValue", parameters: [A], vectorizationForbidden: true,
    enableArrayArithmeticForArguments: true, isDependentOnSheetStructureChange: true,
  };
  Plugin.prototype.singleValue = function (ast, context) {
    if (ast.args.length !== 1 || ast.args[0].type === "EMPTY") return valueError();
    const root = unwrapArgument(ast.args[0]);
    const axis = axisName(root);
    if (axis) return this.referenceAxis(root, context, axis, "first");
    return intersectValue(this, ast.args[0], context);
  };
  // A follower can change while the anchor value stays constant.
  definitions.CWSSPILL = {
    method: "spillRange",
    parameters: [A],
    vectorizationForbidden: true,
    isVolatile: true,
  };
  Plugin.prototype.externalPosition = function (ast) {
    const [book, area] = ast.args;
    if (ast.args.length !== 2 || book?.type !== "STRING" || area?.type !== "STRING") return referenceError();
    return externalPosition(model(), book.value, area.value);
  };
  add("CWSEXTERNAL", [S, S], ([book, ref]) => externalRectangle(externalPosition(model(), book, ref)), {
    vectorizationForbidden: true,
  });
  // A spill occupies the cells of its current output sheet. The source
  // used to generate that output may belong to a different sheet.
  Plugin.prototype.spillAt = function (at, shape) {
    const graph = this.dependencyGraph;
    if (!at || !graph.sheetMapping.hasSheetWithId(at.sheet, { includePlaceholders: false }))
      return referenceError();
    const name = graph.sheetMapping.getSheetName(at.sheet);
    const sheet = model()?.sheets.find(s => s.name === name);
    const entry = sheet && activeArrayEntry(sheet, at);
    // ROW and COLUMN may still inspect a failed reference master's
    // physical location. No consumer can read it as a live rectangle.
    if (entry?.failed && referenceCall(entry.source)) {
      const error = referenceError();
      if (shape === "address") error.spillAnchor = at;
      return error;
    }
    const data = entry && !entry.blocked && entry.data;
    const value = data || graph.arrayMapping.getArrayByCorner(at)?.valueOrUndef()?.data;
    if (!value?.length || !value[0]?.length) return referenceError();
    if (shape === "address") return { ...at, height: value.length, width: value[0].length, spill: true };
    // HyperFormula reuses the rows of temporary ranges for binary operations.
    // A caller may overwrite its own result, never the live spill or a sibling.
    return range(value.map(row => row.slice()));
  };
  Plugin.prototype.spillRange = function (ast, ctx, shape) {
    const arg = unwrapArgument(ast.args[0]);
    if (ast.args.length !== 1 || arg?.type !== "CELL_REFERENCE") return referenceError();
    return this.spillAt(refAddress(arg, ctx), shape);
  };
  function add(name, parameters, evaluator, options = {}) {
    const method = "excel_" + name;
    // These functions publish their own spill. The outer formula compiler
    // must not install a second owner that clears their followers on reopen.
    const ownsSpill = ["REGEXEXTRACT", "TRIMRANGE", "GROUPBY", "PIVOTBY", "RANDARRAY", "CWSMATRIX"].includes(name);
    Plugin.prototype[method] = function (ast, context) {
      const address = context.formulaAddress;
      const sheet =
        ownsSpill &&
        model()?.sheets?.find(
          (s) => s.name === this.dependencyGraph.sheetMapping.getSheetName(address.sheet),
        );
      const remember = ownsSpill && arrayTarget(sheet, address, name);
      if (remember?.reuse) return remember.reuse[0][0];
      const publish = (height, width, materialize) => {
        if (!remember) return range(materialize());
        const blocker = spillBlocker(sheet, address.row + 1, address.col + 1, height, width);
        if (blocker) {
          remember([], blocker);
          return api.spillError();
        }
        const value = materialize();
        remember(value);
        return value[0][0];
      };
      const finish = (value) => {
        if (!Array.isArray(value)) return value;
        // Empty sources materialize as zero only after array operations
        // such as TOCOL(ignore blanks) have inspected the original types.
        return publish(value.length, value[0].length, () => value.map((line) => line.map((v) =>
          v === EmptyValue || v == null ? 0 : typeof v.val === "number" ? v.val : v)));
      };
      if (name === "CWSMATRIX") {
        // Matrix roots bypass CWSCELL. Reset only after the reuse check,
        // when the expression will actually be evaluated again.
        resetFormulaReads(this.dependencyGraph, address);
        const master = arrayMaster(sheet, address);
        const root = unwrapArgument(ast.args[0]);
        const axis = axisName(root);
        if (axis && master?.excelImplicitAxis) return this.referenceAxis(root, context, axis, "first");
        const reads = new Map();
        const result = axis
          ? this.referenceAxis(root, context, axis, "spill")
          : traceBranches(context, reads, () => evaluateResult(this, ast.args[0], context));
        if (axis && result?.materialize) return publish(result.height, result.width, result.materialize);
        if (result?.data) return finish(result.data);
        // HyperFormula unwraps a 1x1 range. Preserve the spill identity
        // after a resize, without turning scalar references into arrays.
        const namedRange = namedOperand(master?.formula) && referenceProducer(root?.procedureName);
        const imported = master?.excelArray && master.excelArray.formula === master.formula;
        const dynamicAxis = axis && (imported || referenceProducer(unwrapArgument(root.args[0])?.procedureName));
        if (dynamicAxis || namedRange || mappedArray(ast.args[0], reads)) {
          if (!(result instanceof CellError)) return finish([[result]]);
          // Keep an error master for export, but no live range for A1#.
          remember?.(null);
          return result;
        }
        // An imported reference can shrink to a single error cell. Keep
        // that spill only if the source still resolves to an address. An
        // invalid selector retains its export master but has no live tail.
        if (spillOperand(master?.formula) || (imported && referenceCall(master.formula))) {
          if (!(result instanceof CellError)) return finish([[result]]);
          if (imported) {
            const at = referencePosition(this, root, context);
            if (at && !(at instanceof CellError)) return finish([[result]]);
          }
        }
        // A variable-size expression may finish with a scalar. Preserve
        // imported array metadata without inventing a live spill for A1#.
        if (imported) remember?.(result instanceof CellError ? null : undefined);
        return result === EmptyValue ? 0 : result;
      }
      if (name === "GROUPBY" || name === "PIVOTBY")
        return finish(evaluateGroup(this, ast, context, api, name === "PIVOTBY"));
      return this.runFunction(ast.args, context, this.metadata(name), (...args) => finish(evaluator(args)));
    };
    definitions[name] = { method, parameters, ownsSpill, ...options };
  }
  registerDataFunctions(add, api);
  add("CWSCALCERROR", [], calculationError);
  add("INT", [N], ([value])=>Math.floor(integerBoundary(value)));
  add("TRUNC", [N,zero], ([value,digits])=>roundDecimal(value,digits,"ROUNDDOWN"));
  add("CWSNULLERROR", [], () => new CellError(ErrorType.VALUE, "#NULL!"));
  for (const name of ["ROUND", "ROUNDUP", "ROUNDDOWN"]) {
    add(name, [N, N], ([number, digits]) => {
      const result = roundDecimal(number, digits, name);
      return Number.isFinite(result) ? result : api.numericError();
    });
  }
  const count = opt(N, 1);
  for (const [name, params] of Object.entries({
    LEN: [S],
    LEFT: [S, count],
    RIGHT: [S, count],
    MID: [S, N, N],
    FIND: [S, S, count],
    SEARCH: [S, S, count],
    REPLACE: [S, N, N, S],
  }))
    add(name, params, args => characterOperation(name, args, model()?.excelMetadata?.compatibilityVersion?.setVersion));
  for (const name of ["JIS", "DBCS", "ASC"]) add(name, [S], ([s]) => convertJapaneseWidth(s, name !== "ASC"));
  for (const [name, params] of Object.entries({
    LENB: [S],
    LEFTB: [S, one],
    RIGHTB: [S, one],
    MIDB: [S, I, I],
    REPLACEB: [S, I, I, S],
    FINDB: [S, S, one],
    SEARCHB: [S, S, one],
  }))
    add(name, params, (args) => byteOperation(name, args, valueError(), wildcardSearch));
  definitions.PHONETIC = { method: "phonetic", parameters: [A], vectorizationForbidden: true };
  Plugin.prototype.phonetic = function (ast, context) {
    return this.runFunctionWithReferenceArgument(
      ast.args,
      context,
      this.metadata("PHONETIC"),
      valueError,
      (address) => {
        const name = this.dependencyGraph.sheetMapping.getSheetName(address.sheet);
        const sheet = model()?.sheets?.find((s) => s.name === name);
        if (!sheet) return referenceError();
        const cell = sheet.cells[address.row + 1 + ":" + (address.col + 1)];
        const val = this.dependencyGraph.getCellValue(address);
        if (typeof val !== "string") return val;
        return phoneticReading(val, cell?.raw === val ? cell.phonetics : null);
      },
      valueError,
    );
  };
  for (const [name, params] of Object.entries({
    REGEXTEST: [S, S, zero],
    REGEXEXTRACT: [S, S, zero, zero],
    REGEXREPLACE: [S, S, S, zero, zero],
  }))
    add(name, params, (args) => {
      const value = regexValue(name, args, valueError(), notFound());
      return value;
    });
  const R = api.rangeType,
    optional = (type) => ({ ...type, optionalArg: true });
  const scalar = { vectorizationForbidden: true };
  add("CWSMATRIX", [A], null, { ...scalar, enableArrayArithmeticForArguments: true });
  add(
    "TRIMRANGE",
    [R, opt(I, 3), opt(I, 3)],
    ([input, rows, cols]) => trimMatrix(input.data, rows, cols, valueError()),
    scalar,
  );
  add(
    "PERCENTOF",
    [R, R],
    ([subset, total]) => aggregate("PERCENTOF", subset.data.flat(), valueError(), total.data.flat()),
    scalar,
  );
  for (const [name, min, max] of [
    ["GROUPBY", 3, 8],
    ["PIVOTBY", 4, 11],
  ]) {
    add(
      name,
      Array.from({ length: max }, (_, i) => (i < min ? A : optional(A))),
      null,
      { ...scalar, enableArrayArithmeticForArguments: true },
    );
  }
  add(
    "RANDARRAY",
    [one, one, opt(N, 0), opt(N, 1), opt(B, false)],
    ([rows, columns, min, max, whole]) => {
      if (!validArraySize(rows, columns) || min >= max || (whole && Math.ceil(min) > Math.floor(max)))
        return valueError();
      const start = whole ? Math.ceil(min) : min;
      const width = whole ? Math.floor(max) + 1 - start : max - start;
      return Array.from({ length: rows }, () =>
        Array.from({ length: columns }, () => {
          const n = Math.random() * width;
          return start + (whole ? Math.floor(n) : n);
        }),
      );
    },
    { isVolatile: true, vectorizationForbidden: true },
  );
  return definitions;
}
