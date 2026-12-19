import { integerBoundary } from "./excel-arithmetic.js";
import { registerDataFunctions } from "./excel-data-functions.js";
import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";
import { registerTracking, resetFormulaReads } from "./calculation-state.js";
import { matrixFunction } from "./reference-compiler.js";
import { calculationError, errorCode } from "./excel-values.js";
import { roundDecimal } from "./display-precision.js";
import { exportSpillReferences } from "./excel-references.js";
import { externalValue } from "../workbook/excel-external-links.js";
import { registerClosures } from "./lexical.js";
import { pivotValue } from "./pivot-value.js";
import { activeSpill } from "./excel-arrays.js";
import { aggregate } from "./grouping.js";
import { evaluateGroup } from "./group-arguments.js";
import { arrayCell, arrayTarget, trimMatrix } from "./excel-arrays.js";
import { byteOperation, convertJapaneseWidth, phoneticReading } from "./excel-text.js";
import { regexValue, wildcardSearch } from "./excel-regex.js";

// Internal engine names must not leak into formulas displayed to the user.
// Prefix only actual calls, leaving literal text, external names and sheet
// qualifiers alone. Older Excel versions use JIS for the DBCS operation.
const modern = new Set([
  "STOCKHISTORY",
  "TRANSLATE",
  "DETECTLANGUAGE",
  "VALUETOTEXT",
  "ARRAYTOTEXT",
  "REGEXTEST",
  "REGEXREPLACE",
  "REGEXEXTRACT",
  "TRIMRANGE",
  "RANDARRAY",
  "GROUPBY",
  "PIVOTBY",
  "HSTACK",
  "VSTACK",
  "LAMBDA",
  "LET",
  "MAP",
  "SCAN",
  "REDUCE",
  "BYROW",
  "BYCOL",
  "MAKEARRAY",
  "SEQUENCE",
  "UNIQUE",
  "SORTBY",
  "TAKE",
  "DROP",
  "TOCOL",
  "TOROW",
  "TEXTSPLIT",
  "TEXTBEFORE",
  "TEXTAFTER",
  "WRAPROWS",
  "WRAPCOLS",
  "EXPAND",
  "CHOOSECOLS",
  "CHOOSEROWS",
  "PERCENTOF",
]);
export function excelFunctionNames(text, output = false) {
  if (typeof text !== "string") return text;
  if (output) text = exportSpillReferences(text);
  return text.replace(
    /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?<![\w.])(?:_xlfn\.)?(?:_xlws\.)?([A-Z][A-Z\d.]*)(?=\s*\()/gi,
    (token, name) => {
      if (!name) return token;
      const key = name.toUpperCase();
      if (key === "FILTER" || key === "SORT") return output ? "_xlfn._xlws." + key : key;
      if (modern.has(key)) return output ? "_xlfn." + key : key;
      if (key === "JIS" || key === "DBCS") return output ? "JIS" : "DBCS";
      return token;
    },
  );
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
  definitions.CWSCELL = {
    method: "resultCell",
    sizeOfResultArrayMethod: "dynamicArraySize",
    parameters: [A],
    vectorizationForbidden: true,
  };
  Plugin.prototype.resultCell = function (ast, context) {
    // A lazy branch can stop reading its previous reference.
    resetFormulaReads(this.dependencyGraph, context.formulaAddress);
    const value = this.evaluateAst(ast.args[0], context);
    return value === EmptyValue ? 0 : value;
  };
  function asText(value, strict) {
    if (value instanceof CellError) return errorCode(value);
    if (value === EmptyValue || value == null) return "";
    if (typeof value === "string") return strict ? '"' + value.replaceAll('"', '""') + '"' : value;
    if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
    return String(value.val ?? value);
  }
  for (const name of ["VALUETOTEXT", "ARRAYTOTEXT"]) {
    const method = "excel_" + name;
    definitions[name] = { method, parameters: [A, zero], vectorizationForbidden: true };
    Plugin.prototype[method] = function (ast, context) {
      return this.runFunction(ast.args, context, this.metadata(name), (input, format) => {
        if (format !== 0 && format !== 1) return valueError();
        const data = input instanceof SimpleRangeValue ? input.data : [[input]];
        if (name === "VALUETOTEXT") return asText(data[0][0], format);
        const strings = data.map((row) => row.map((value) => asText(value, format)));
        return format ? "{" + strings.map((row) => row.join(",")).join(";") + "}" : strings.flat().join(", ");
      });
    };
  }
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
  // A follower can change while the anchor value stays constant.
  definitions.CWSSPILL = {
    method: "spillRange",
    parameters: [A],
    vectorizationForbidden: true,
    isVolatile: true,
  };
  add("CWSEXTERNAL", [S, S], ([book, ref]) => externalValue(model(), book, ref, api), {
    vectorizationForbidden: true,
  });
  Plugin.prototype.spillRange = function (ast, ctx) {
    const at = refAddress(ast.args[0], ctx);
    if (!at) return referenceError();
    const sheet = model()?.sheets.find(
      (s) => s.name === this.dependencyGraph.sheetMapping.getSheetName(at.sheet),
    );
    const data = sheet && activeSpill(sheet, at);
    if (data) return range(data);
    const anchor = this.dependencyGraph.arrayMapping.getArrayByCorner(at);
    return anchor?.valueOrUndef() || referenceError();
  };
  function add(name, parameters, evaluator, options = {}) {
    const method = "excel_" + name;
    Plugin.prototype[method] = function (ast, context) {
      const dynamic = ["REGEXEXTRACT", "TRIMRANGE", "GROUPBY", "PIVOTBY", "RANDARRAY", "CWSMATRIX"].includes(
        name,
      );
      const address = context.formulaAddress;
      const sheet =
        dynamic &&
        model()?.sheets?.find(
          (s) => s.name === this.dependencyGraph.sheetMapping.getSheetName(address.sheet),
        );
      const remember = dynamic && arrayTarget(sheet, address, name);
      if (remember?.reuse) return remember.reuse[0][0];
      const finish = (value) => {
        if (!Array.isArray(value)) return value;
        // Empty sources materialize as zero only after array operations
        // such as TOCOL(ignore blanks) have inspected the original types.
        value = value.map((line) => line.map((v) =>
          v === EmptyValue || v == null ? 0 : typeof v.val === "number" ? v.val : v));
        if (!remember) return range(value);
        const top = address.row + 1,
          left = address.col + 1;
        if (value.length + address.row > 1048576 || value[0].length + address.col > 16384)
          return valueError();
        for (let i = 0; i < value.length; i++)
          for (let j = 0; j < value[i].length; j++) {
            if (!i && !j) continue;
            const cell = sheet.cells[top + i + ":" + (left + j)];
            if (
              cell?.formula ||
              (cell?.raw != null && cell.raw !== "") ||
              arrayCell(sheet, top + i, left + j)
            ) {
              remember(value, true);
              return api.spillError();
            }
          }
        remember(value);
        return value[0][0];
      };
      if (name === "CWSMATRIX") {
        const result = this.evaluateAst(ast.args[0], context);
        if (result?.data) return finish(result.data);
        // HyperFormula unwraps a 1x1 range. Preserve the spill identity
        // after a resize, without turning scalar references into arrays.
        if (matrixFunction(ast.args[0].procedureName) && !(result instanceof CellError))
          return finish([[result]]);
        return result === EmptyValue ? 0 : result;
      }
      if (name === "GROUPBY" || name === "PIVOTBY")
        return finish(evaluateGroup(this, ast, context, api, name === "PIVOTBY"));
      return this.runFunction(ast.args, context, this.metadata(name), (...args) => finish(evaluator(args)));
    };
    definitions[name] = { method, parameters, ...options };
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
      if (!validSize(rows, columns) || min >= max || (whole && Math.ceil(min) > Math.floor(max)))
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

function validSize(h, w) {
  return (
    Number.isInteger(w) &&
    Number.isInteger(h) &&
    h >= 1 &&
    w >= 1 &&
    h <= 1048576 &&
    w <= 16384 &&
    w * h <= 1048576
  );
}
