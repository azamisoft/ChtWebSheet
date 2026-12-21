import { isExternalSheet, externalItem, externalRectangle } from "../workbook/excel-external-links.js";
import { readSelection, classicLookup, hasLookupPattern, sortedMatch, tableLookup } from "./lookup.js";
import { databaseFunction } from "./database.js";
import { separatedNumber } from "./numeric-text.js";
import { observeFormulaIdentity, observeReference, referenceOwner } from "./calculation-state.js";
import { FunctionArgumentType } from "hyperformula";
import { protectionAt, hiddenFormula } from "../workbook/excel-style-state.js";
import { computedPosition, graphRectangle, originOf, selectedReference, referencePosition, betweenReferences } from "./runtime-references.js";
import { configureArithmetic, excelPower } from "./excel-arithmetic.js";
import { validationDefinedName } from "../workbook/formulas-and-sheet-tabs.js";
import { indirectArea } from "./reference-compiler.js";
import { calculationError, referenceArgument, registerReferenceAggregates, statisticArgument, unwrapArgument } from "./excel-values.js";
import { roundDisplayed } from "./display-precision.js";
import { storedFormula } from "../workbook/cell-content.js";
import {referenceAggregate} from "./visibility-aggregates.js";
// Feature module; shared bindings are imported explicitly.
import {
  ArraySize,
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  CellError,
  ErrorType,
  FunctionPlugin,
  SimpleRangeValue,
  WEBSHEET_CONVERT_UNITS,
  WEBSHEET_FORMULA_NA_SENTINEL,
  WEBSHEET_FORMULA_RANGE,
  WebSheetFormulaPlugin,
  state,
} from "../../app-core.js";
import {
  dataAnalysisComplexText,
  dataAnalysisStudentTInverseTwoTail,
} from "../data/forecast-and-statistics.js";
import {
  decodeFormulaRangeForSheet,
  formulaArgumentBoolean,
  formulaArgumentNumber,
  formulaScalarValueForCell,
} from "../editing/pointers-and-formula-evaluation.js";
import {
  textPartFormulaValue,
  textSplitFormulaMatrix,
  webSheetFormulaAValues,
  webSheetFormulaAccrint,
  webSheetFormulaAccrintM,
  webSheetFormulaAcot,
  webSheetFormulaAddMonths,
  webSheetFormulaAggregate,
  webSheetFormulaAmorDegrc,
  webSheetFormulaAmorLinc,
  webSheetFormulaApplyLambda,
  webSheetFormulaArabic,
  webSheetFormulaArraySizeFromFirstArg,
  webSheetFormulaAstBooleanLiteral,
  webSheetFormulaAstNumberLiteral,
  webSheetFormulaAstRuntimeMatrix,
  webSheetFormulaAstRuntimeScalar,
  webSheetFormulaAstStaticMatrix,
  webSheetFormulaAstStringLiteral,
  webSheetFormulaAverageDeviation,
  webSheetFormulaConditionalAggregate,
  webSheetFormulaBase,
  webSheetFormulaBesselI,
  webSheetFormulaBesselJ,
  webSheetFormulaBesselK,
  webSheetFormulaBesselY,
  webSheetFormulaBetaDist,
  webSheetFormulaBetaInv,
  webSheetFormulaBinomDist,
  webSheetFormulaBinomDistRange,
  webSheetFormulaBinomInv,
  webSheetFormulaBitShift,
  webSheetFormulaBitwise,
  webSheetFormulaByColArraySize,
  webSheetFormulaByRowArraySize,
  webSheetFormulaCeilingMath,
  webSheetFormulaCeilingPrecise,
  webSheetFormulaCellInfoFormat,
  webSheetFormulaCellInfoType,
  webSheetFormulaChiSqDist,
  webSheetFormulaChiSqInv,
  webSheetFormulaChiSqTest,
  webSheetFormulaCombinationA,
  webSheetFormulaCombinationResult,
  webSheetFormulaCompareForSort,
  webSheetFormulaExactMatch,
  webSheetFormulaComplex,
  webSheetFormulaComplexDivideValues,
  webSheetFormulaComplexText,
  webSheetFormulaComplexTextOrError,
  webSheetFormulaComplexUnary,
  webSheetFormulaConditionalValues,
  webSheetFormulaConfidenceNorm,
  webSheetFormulaConfidenceT,
  webSheetFormulaConvertBase,
  webSheetFormulaConvertTemperature,
  webSheetFormulaConvertUnitKey,
  webSheetFormulaCorrelation,
  webSheetFormulaCountBlank,
  referenceDimensions,
  webSheetFormulaCoupDayBs,
  webSheetFormulaCoupDays,
  webSheetFormulaCoupDaysNc,
  webSheetFormulaCoupNcd,
  webSheetFormulaCoupNum,
  webSheetFormulaCoupPcd,
  webSheetFormulaCovariance,
  webSheetFormulaDateParts,
  webSheetFormulaDateSerial,
  webSheetFormulaDateValue,
  webSheetFormulaDays360,
  webSheetFormulaDb,
  webSheetFormulaDdb,
  webSheetFormulaDecimal,
  webSheetFormulaDecimalToSignedBase,
  webSheetFormulaDevSq,
  webSheetFormulaDisc,
  webSheetFormulaDollarDe,
  webSheetFormulaDollarFr,
  webSheetFormulaDoubleFactorial,
  webSheetFormulaErf,
  webSheetFormulaError,
  webSheetFormulaExponDist,
  webSheetFormulaFDist,
  webSheetFormulaFInv,
  webSheetFormulaFTest,
  webSheetFormulaFactorial,
  webSheetFormulaFactorialResult,
  webSheetFormulaFlattenValues,
  webSheetFormulaFloorMath,
  webSheetFormulaFloorPrecise,
  webSheetFormulaFormatFixed,
  webSheetFormulaFrequency,
  webSheetFormulaFutureValue,
  webSheetFormulaFvSchedule,
  webSheetFormulaGamma,
  webSheetFormulaGammaDist,
  webSheetFormulaGammaInv,
  webSheetFormulaGeoMean,
  webSheetFormulaGreatestCommonDivisor,
  webSheetFormulaHarMean,
  webSheetFormulaHypergeomDist,
  webSheetFormulaImabs,
  webSheetFormulaImproduct,
  webSheetFormulaImsum,
  webSheetFormulaInfoN,
  webSheetFormulaIntrate,
  webSheetFormulaInverseStandardNormal,
  webSheetFormulaCumulativePayment,
  webSheetFormulaIpmt,
  webSheetFormulaIrr,
  webSheetFormulaIsBlankCell,
  webSheetFormulaIsoWeeknumValue,
  webSheetFormulaIspmt,
  webSheetFormulaKurt,
  webSheetFormulaLeastCommonMultiple,
  webSheetFormulaLetAstValue,
  webSheetFormulaLetName,
  webSheetFormulaLetScalarNumber,
  webSheetFormulaLogGammaPositive,
  webSheetFormulaLogNormDist,
  webSheetFormulaLogNormInv,
  webSheetFormulaLookupMatchIndex,
  webSheetFormulaMakeArraySize,
  webSheetFormulaMatrix,
  webSheetFormulaMatrixDeterminant,
  webSheetFormulaMatrixDimensions,
  webSheetFormulaMatrixIdentity,
  webSheetFormulaMatrixInverse,
  webSheetFormulaMatrixMultiply,
  webSheetFormulaMirr,
  webSheetFormulaMod,
  webSheetFormulaModeMultValues,
  webSheetFormulaModeSnglValue,
  webSheetFormulaMround,
  webSheetFormulaMultipleRegression,
  webSheetFormulaNegbinomDist,
  webSheetFormulaNetworkDays,
  webSheetFormulaNormalCdf,
  webSheetFormulaNormalInv,
  webSheetFormulaNormalPdf,
  webSheetFormulaNper,
  webSheetFormulaNpv,
  webSheetFormulaNumber,
  webSheetFormulaNumericValues,
  webSheetFormulaMedian,
  webSheetFormulaPayment,
  webSheetFormulaPduration,
  webSheetFormulaPercentRank,
  webSheetFormulaPercentile,
  webSheetFormulaPermutation,
  webSheetFormulaPermutationA,
  webSheetFormulaPoissonDist,
  webSheetFormulaPpmt,
  webSheetFormulaPresentValue,
  webSheetFormulaPriceDisc,
  webSheetFormulaPriceMat,
  webSheetFormulaProb,
  webSheetFormulaRank,
  webSheetFormulaRate,
  webSheetFormulaRawValue,
  webSheetFormulaReceived,
  webSheetFormulaReferenceCell,
  webSheetFormulaReferenceFromAstArg,
  webSheetFormulaRegression,
  webSheetFormulaRegressionFeatureCountFromSizes,
  webSheetFormulaRegressionPredict,
  webSheetFormulaRegressionResultMatrix,
  webSheetFormulaRoman,
  webSheetFormulaRoundAwayToParity,
  webSheetFormulaRoundToDecimals,
  webSheetFormulaRowKey,
  webSheetFormulaRri,
  webSheetFormulaScalar,
  webSheetFormulaSecurityDuration,
  webSheetFormulaSecurityPrice,
  webSheetFormulaSecurityYield,
  webSheetFormulaSeriesSum,
  webSheetFormulaSheetIndexFromFormulaSheetId,
  webSheetFormulaSkew,
  webSheetFormulaSln,
  webSheetFormulaStdevFromArgs,
  webSheetFormulaSteyx,
  webSheetFormulaStudentTCdf,
  webSheetFormulaStudentTDistTwoTail,
  webSheetFormulaStudentTInv,
  webSheetFormulaStudentTPdf,
  webSheetFormulaSumPairwiseSquares,
  webSheetFormulaSumProduct,
  webSheetFormulaSyd,
  webSheetFormulaTTest,
  webSheetFormulaTbillEq,
  webSheetFormulaTbillPrice,
  webSheetFormulaTbillYield,
  webSheetFormulaText,
  webSheetFormulaTimeUnit,
  webSheetFormulaTimeValue,
  webSheetFormulaTrigReciprocal,
  webSheetFormulaTrimMean,
  webSheetFormulaVarianceFromArgs,
  webSheetFormulaVdb,
  webSheetFormulaWeekdayValue,
  webSheetFormulaWeeknumValue,
  webSheetFormulaWeibullDist,
  webSheetFormulaWorkbookFileName,
  webSheetFormulaWorkday,
  webSheetFormulaXirr,
  xlookupSelection,
  xlookupAxis,
  webSheetFormulaXnpv,
  webSheetFormulaYearFrac,
  webSheetFormulaYieldDisc,
  webSheetFormulaYieldMat,
  webSheetFormulaZTest,
} from "./calculations.js";
import {
  cellHasFormulaContent,
} from "../ui/annotations-and-cell-format.js";
import {
  columnName,
  decodeRange,
  columnWidthToPixels,
} from "../ui/help-and-utilities.js";
import {
  chooseColsFormulaMatrix,
  chooseRowsFormulaMatrix,
  dropFormulaMatrix,
  formatFormulaNumber,
  excelDatedif,
  expandFormulaMatrix,
  filterFormulaMatrix,
  getSheetId,
  hstackFormulaMatrices,
  sequenceFormulaMatrix,
  sortByFormulaMatrix,
  takeFormulaMatrix,
  tocolFormulaMatrix,
  torowFormulaMatrix,
  vstackFormulaMatrices,
  wrapColsFormulaMatrix,
  wrapRowsFormulaMatrix,
} from "../workbook/saving-and-export.js";

export function registerExcelMatch(engine) {
  registerReferenceAggregates(engine);
  const Lookup = engine.getFunctionPlugin("MATCH");
  class ExcelMatch extends Lookup {
    // Registration requires an own method. Reuse native argument coercion.
    match(ast, context) {
      return super.match(ast, context);
    }

    vlookup(ast, context) {
      return tableLookup(this, ast, context, false);
    }

    hlookup(ast, context) {
      return tableLookup(this, ast, context, true);
    }

    doMatch(key, range, type) {
      if (type === 1 || type === -1) return sortedMatch(key, range, type === -1);
      if (type !== 0 || !hasLookupPattern(key)) return super.doMatch(key, range, type);
      if (range.width() > 1 && range.height() > 1) return webSheetFormulaError(ErrorType.NA);
      const match = webSheetFormulaLookupMatchIndex(key, range, 2, 1);
      return match.index >= 0 ? match.index + 1 : webSheetFormulaError(ErrorType.NA);
    }
  }
  for (const name of ["MATCH", "VLOOKUP", "HLOOKUP"]) engine.registerFunction(name, ExcelMatch);
  const Calendar = engine.getFunctionPlugin("YEAR");
  class ExcelCalendar extends Calendar {}
  for (const method of ["year", "month", "day"]) {
    const name = method.toUpperCase();
    ExcelCalendar.prototype[method] = function (ast, context) {
      // Let the calendar parser handle localized text before numeric coercion.
      const metadata = { ...this.metadata(name), parameters: [{ argumentType: FunctionArgumentType.SCALAR }] };
      return this.runFunction(ast.args, context, metadata, (value) => {
        const mac = state.model?.workbookProperties?.date1904;
        const serial = webSheetFormulaDateSerial(value);
        if (serial instanceof CellError) return serial;
        const day =
          serial < 1 && !mac
            ? { year: 1900, month: 1, day: 0 }
            : this.dateTimeHelper.numberToSimpleDate(serial);
        return day[method];
      });
    };
    engine.registerFunction(name, ExcelCalendar);
  }
}

function createWebSheetFormulaPluginClass() {
  return class WebSheetFormulaPlugin extends FunctionPlugin {
  // A sheet with one occupied row or column gives whole-axis references
  // a physical 1x1 extent. Keep the range until the consumer chooses how
  // to handle blanks, rather than losing its bounds to scalar coercion.
  evaluateAst(node, context) {
    const base = unwrapArgument(node);
    if (base?.type === "ROW_RANGE" || base?.type === "COLUMN_RANGE")
      return this.interpreter.evaluateAstWithoutPostprocessing(base, context);
    return super.evaluateAst(node, context);
  }

  constructor(interpreter) {
    super(interpreter);
    configureArithmetic(this.arithmeticHelper);
  }
  // Apply reference semantics before HyperFormula can unwrap or propagate
  // a single-cell error. Rates, guesses and other scalar parameters keep
  // the engine's normal argument validation and coercion.
  evaluateArguments(args, state, metadata) {
    const start = metadata.referenceStart;
    const lookup = metadata.method === "xlookup";
    if (start == null && !lookup &&
        (metadata.expandRanges || !args.some(node => unwrapArgument(node)?.procedureName === "XLOOKUP")))
      return super.evaluateArguments(args, state, metadata);
    const params = this.buildMetadataForEachArgumentValue(args.length, metadata);
    return args.map((node, index) => {
      const statistic = start != null && index >= start;
      const asRange = params[index]?.argumentType === FunctionArgumentType.RANGE;
      // Keep a real one-cell return range through reference validation.
      // Its contents can be an error, but a missing sheet must still fail.
      if (lookup && index === 2) {
        const source = unwrapArgument(node);
        if (source?.type === "CELL_REFERENCE" || source?.type === "CELL_RANGE") {
          const range = source.type === "CELL_RANGE" ? source
            : { type: "CELL_RANGE", start: source.reference, end: source.reference };
          return [this.interpreter.evaluateAstWithoutPostprocessing(range, state), false];
        }
      }
      const value = statistic || asRange ? referenceArgument(this, node, state) : this.evaluateAst(node, state);
      return [statistic ? statisticArgument(node, value) : value, false];
    });
  }

  statistic(ast, state, name, compute, referenceStart = 0) {
    return this.runFunction(ast.args, state, { ...this.metadata(name), referenceStart }, compute);
  }

  modeValues(ast, state) {
    return webSheetFormulaNumericValues(ast.args.map((arg) => statisticArgument(arg, referenceArgument(this, arg, state))));
  }

  referenceValue(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CWSREFERENCE"), (value) =>
      webSheetFormulaIsBlankCell(value) ? 0 : value);
  }

  displayPrecision(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CWSDISPLAYPRECISION"), roundDisplayed);
  }

  text(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TEXT"), formatFormulaNumber);
  }

  textjoin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TEXTJOIN"), (delimiter, ignoreEmpty, ...items) => {
      const parts = [];
      for (const item of items) {
        for (const value of webSheetFormulaFlattenValues(item)) {
          const text = webSheetFormulaText(value);
          if (text instanceof CellError) return text;
          if (ignoreEmpty && text === "") continue;
          parts.push(text);
        }
      }
      return parts.join(String(delimiter ?? ""));
    });
  }

  concat(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CONCAT"), (...items) => {
      let output = "";
      for (const item of items) {
        for (const value of webSheetFormulaFlattenValues(item)) {
          const text = webSheetFormulaText(value);
          if (text instanceof CellError) return text;
          output += text;
        }
      }
      return output;
    });
  }

  concatenate(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CONCATENATE"), (...items) => {
      let output = "";
      for (const item of items) {
        for (const value of webSheetFormulaFlattenValues(item)) {
          const text = webSheetFormulaText(value);
          if (text instanceof CellError) return text;
          output += text;
        }
      }
      return output;
    });
  }

  replaceText(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("REPLACE"), (oldText, startNum, numChars, newText) => {
      const source = String(oldText ?? "");
      const start = Math.trunc(Number(startNum));
      const count = Math.trunc(Number(numChars));
      if (!Number.isFinite(start) || !Number.isFinite(count) || start < 1 || count < 0) return webSheetFormulaError(ErrorType.VALUE);
      return `${source.slice(0, start - 1)}${String(newText ?? "")}${source.slice(start - 1 + count)}`;
    });
  }

  proper(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PROPER"), (text) =>
      String(text ?? "")
        .toLocaleLowerCase()
        .replace(/(^|[^0-9\p{L}])(\p{L})/gu, (match, prefix, letter) => `${prefix}${letter.toLocaleUpperCase()}`),
    );
  }

  exact(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EXACT"), (left, right) => String(left ?? "") === String(right ?? ""));
  }

  char(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CHAR"), (number) => {
      const code = Math.trunc(Number(number));
      return code >= 1 && code <= 255 ? String.fromCharCode(code) : webSheetFormulaError(ErrorType.VALUE);
    });
  }

  code(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CODE"), (text) => {
      const value = String(text ?? "");
      return value ? value.charCodeAt(0) : webSheetFormulaError(ErrorType.VALUE);
    });
  }

  clean(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CLEAN"), (text) => String(text ?? "").replace(/[\x00-\x1F]/g, ""));
  }

  rept(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("REPT"), (text, numberTimes) => {
      const count = Math.trunc(Number(numberTimes));
      if (!Number.isFinite(count) || count < 0) return webSheetFormulaError(ErrorType.VALUE);
      const output = String(text ?? "").repeat(count);
      return output.length > 32767 ? webSheetFormulaError(ErrorType.VALUE) : output;
    });
  }

  textsplit(ast, state) {
    const text = webSheetFormulaAstRuntimeScalar(ast.args?.[0], state, this, "");
    const colDelimiter = webSheetFormulaAstRuntimeMatrix(ast.args?.[1], state, this, [[""]]);
    const rowDelimiter = ast.args?.[2]?.type === "EMPTY" ? undefined : webSheetFormulaAstRuntimeMatrix(ast.args?.[2], state, this, undefined);
    const ignoreEmpty = formulaArgumentBoolean(webSheetFormulaAstRuntimeScalar(ast.args?.[3], state, this, false), false);
    const matchMode = Math.trunc(formulaArgumentNumber(webSheetFormulaAstRuntimeScalar(ast.args?.[4], state, this, 0), 0));
    const padWith = ast.args?.[5]?.type === "EMPTY" ? WEBSHEET_FORMULA_NA_SENTINEL : webSheetFormulaAstRuntimeScalar(ast.args?.[5], state, this, WEBSHEET_FORMULA_NA_SENTINEL);
    return SimpleRangeValue.onlyValues(textSplitFormulaMatrix(text, colDelimiter, rowDelimiter, ignoreEmpty, matchMode, padWith));
  }

  textsplitArraySize(ast, state) {
    const text = webSheetFormulaAstStringLiteral(ast.args?.[0]);
    const colDelimiter = webSheetFormulaAstStaticMatrix(ast.args?.[1]) || [[webSheetFormulaAstStringLiteral(ast.args?.[1])]];
    const rowDelimiter = ast.args?.[2]?.type === "EMPTY" ? undefined : (webSheetFormulaAstStaticMatrix(ast.args?.[2]) || [[webSheetFormulaAstStringLiteral(ast.args?.[2])]]);
    const ignoreEmpty = webSheetFormulaAstBooleanLiteral(ast.args?.[3], false);
    if (!text || !colDelimiter) return new ArraySize(1, 1);
    const matrix = textSplitFormulaMatrix(text, colDelimiter, rowDelimiter, ignoreEmpty, webSheetFormulaAstNumberLiteral(ast.args?.[4], 0), "");
    const { height, width } = webSheetFormulaMatrixDimensions(matrix);
    return new ArraySize(Math.max(1, width), Math.max(1, height));
  }

  textPart(ast, state, after) {
    if (ast.args.length > 6) return webSheetFormulaError(ErrorType.VALUE);
    const metadata = this.metadata(after ? "TEXTAFTER" : "TEXTBEFORE");
    return this.runFunction(ast.args.slice(0, 5), state, metadata, (text, delimiter, instance, mode, end) => {
      // if_not_found may itself reference an error. Evaluate it only
      // when no match exists, like FILTER's if_empty argument.
      const missing = Symbol();
      const part = textPartFormulaValue(text, delimiter, instance, mode, end, missing, after);
      if (part !== missing) return part;
      const fallback = ast.args[5];
      return fallback && fallback.type !== "EMPTY" ? this.evaluateAst(fallback, state) : webSheetFormulaError(ErrorType.NA);
    });
  }

  textbefore(ast, state) {
    return this.textPart(ast, state, false);
  }

  textafter(ast, state) {
    return this.textPart(ast, state, true);
  }

  subtotal(ast, context) {
    return referenceAggregate(this, ast, context, state.model, true, webSheetFormulaAggregate, webSheetFormulaRawValue);
  }

  aggregate(ast, context) {
    return referenceAggregate(this, ast, context, state.model, false, webSheetFormulaAggregate, webSheetFormulaRawValue);
  }

  ifs(ast, state) {
    const args = ast.args;
    if (!args.length || args.length % 2) return webSheetFormulaError(ErrorType.NA);
    const predicate = { parameters: [this.metadata("IFS").parameters[0]] };
    const scalar = (v, r, c) =>
      v instanceof SimpleRangeValue
        ? (v.data[v.height() === 1 ? 0 : r]?.[v.width() === 1 ? 0 : c] ?? webSheetFormulaError(ErrorType.NA))
        : v;
    // A condition may be an array. Resolve each element's first match and
    // share evaluated predicates and selected arms across the whole array.
    const values = new Map();
    const evaluate = (i) => {
      if (!values.has(i))
        values.set(
          i,
          i % 2
            ? this.evaluateAst(args[i], state)
            : this.runFunction([args[i]], state, predicate, (value) => value),
        );
      return values.get(i);
    };
    const choose = (start, r, c) => {
      for (let i = start; i < args.length; i += 2) {
        const test = evaluate(i);
        if (r === undefined && test instanceof SimpleRangeValue)
          return SimpleRangeValue.onlyValues(test.data.map((row, y) => row.map((_, x) => choose(i, y, x))));
        const match = scalar(test, r, c);
        if (match instanceof CellError) return match;
        if (match) return r === undefined ? evaluate(i + 1) : scalar(evaluate(i + 1), r, c);
      }
      return webSheetFormulaError(ErrorType.NA);
    };
    return choose(0);
  }

  switchFunction(ast, state) {
    const args = ast.args || [];
    if (args.length < 3) return webSheetFormulaError(ErrorType.NA);
    const hasDefault = args.length % 2 === 0;
    const end = hasDefault ? args.length - 1 : args.length;
    const evaluated = new Map();
    const get = (index) => {
      if (!evaluated.has(index)) evaluated.set(index, this.evaluateAst(args[index], state));
      return evaluated.get(index);
    };
    const item = (value, row, col) => value instanceof SimpleRangeValue
      ? value.data[value.height() === 1 ? 0 : row]?.[value.width() === 1 ? 0 : col] ?? webSheetFormulaError(ErrorType.NA)
      : value;
    const choose = (row, col) => {
      const expression = item(get(0), row, col);
      if (expression instanceof CellError) return expression;
      for (let i = 1; i < end; i += 2) {
        const candidate = get(i);
        if (row == null && candidate instanceof SimpleRangeValue)
          return SimpleRangeValue.onlyValues(candidate.data.map((line, r) => line.map((_, c) => choose(r, c))));
        const match = webSheetFormulaExactMatch(expression, item(candidate, row, col));
        if (match instanceof CellError) return match;
        if (match) return row == null ? get(i + 1) : item(get(i + 1), row, col);
      }
      if (!hasDefault) return webSheetFormulaError(ErrorType.NA);
      return row == null ? get(end) : item(get(end), row, col);
    };
    const input = get(0);
    return input instanceof SimpleRangeValue
      ? SimpleRangeValue.onlyValues(input.data.map((row, y) => row.map((_, x) => choose(y, x))))
      : choose();
  }

  xor(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("XOR"), (...args) =>
      args.filter((value) => Boolean(value)).length % 2 === 1,
    );
  }

  letFunction(ast, state) {
    const args = ast.args || [];
    if (args.length < 3 || args.length % 2 === 0) return webSheetFormulaError(ErrorType.VALUE);
    const env = new Map(ast.scope);
    const local = new Set();
    for (let index = 0; index < args.length - 1; index += 2) {
      const name = webSheetFormulaLetName(args[index]);
      if (!name || local.has(name)) return webSheetFormulaError(ErrorType.VALUE);
      local.add(name);
      const value = webSheetFormulaLetAstValue(args[index + 1], state, this, env);
      if (value instanceof CellError) return value;
      env.set(name, value?.procedureName === 'LAMBDA' ? {...value, self:name} : value);
    }
    return webSheetFormulaLetAstValue(args[args.length - 1], state, this, env);
  }

  lambda() {
    return webSheetFormulaError(ErrorType.VALUE);
  }

  sumproduct(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SUMPRODUCT"), (...args) => webSheetFormulaSumProduct(args));
  }

  countblank(ast, state) {
    const result = this.runFunction(ast.args, state, this.metadata("COUNTBLANK"), webSheetFormulaCountBlank);
    // A 1x1 range can be unwrapped into its error value. Count a genuine
    // error cell as occupied, but propagate a failed or unavailable lookup.
    if (!(result instanceof CellError) || ast.args.length !== 1) return result;
    const at = referencePosition(this, ast.args[0], state);
    if (!at || at instanceof CellError || (at.height ?? 1) !== 1 || (at.width ?? 1) !== 1) return result;
    if (isExternalSheet(at.sheet)) return externalItem(at)?.error ? 0 : result;
    if (!this.dependencyGraph.sheetMapping.hasSheetWithId(at.sheet, { includePlaceholders: false })) return result;
    return this.dependencyGraph.getCellValue(at) instanceof CellError ? 0 : result;
  }

  countif(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUNTIF"), (range, criteria) => {
      return webSheetFormulaConditionalValues(range, [range, criteria], { countOnly: true });
    });
  }

  countifs(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUNTIFS"), (...criteriaArgs) => {
      const firstRange = criteriaArgs[0];
      return webSheetFormulaConditionalValues(firstRange, criteriaArgs, { countOnly: true });
    });
  }

  conditionalAggregate(ast, state, name, average, multiple) {
    // A computed anchor loses its address when HF unwraps a 1x1 range.
    // Evaluate it once with the actual criteria shape instead.
    const anchor = !multiple && ast.args.length === 3 ? ast.args[2] : null;
    const computed = computedPosition(anchor);
    const nodes = computed ? ast.args.slice(0, 2) : ast.args;
    return this.runFunction(nodes, state, this.metadata(name), (range, ...args) => {
      if (multiple) return webSheetFormulaConditionalAggregate(range, args, average);
      const [criteria, amount] = args;
      let target = amount === WEBSHEET_FORMULA_NA_SENTINEL ? range : amount;
      if (computed) {
        const start = referencePosition(this, anchor, state);
        if (start instanceof CellError) return start;
        target = graphRectangle(this, state, start, range.height(), range.width(), range);
        if (target instanceof CellError) return target;
      } else if (anchor && (range.height() !== (target?.height?.() ?? 1) ||
                            range.width() !== (target?.width?.() ?? 1))) {
        const start = originOf(anchor, state);
        if (start) target = graphRectangle(this, state, start, range.height(), range.width(), range);
      }
      return webSheetFormulaConditionalAggregate(target, [range, criteria], average, true);
    });
  }

  sumif(ast, state) {
    return this.conditionalAggregate(ast, state, "SUMIF", false, false);
  }

  sumifs(ast, state) {
    return this.conditionalAggregate(ast, state, "SUMIFS", false, true);
  }

  averageif(ast, state) {
    return this.conditionalAggregate(ast, state, "AVERAGEIF", true, false);
  }

  averageifs(ast, state) {
    return this.conditionalAggregate(ast, state, "AVERAGEIFS", true, true);
  }

  averagea(ast, state) {
    return this.statistic(ast, state, "AVERAGEA", (...args) => {
      const values = webSheetFormulaAValues(args);
      if (values instanceof CellError) return values;
      return values.length ? values.reduce((sum, value) => sum + value, 0) / values.length : webSheetFormulaError(ErrorType.DIV_BY_ZERO);
    });
  }

  maxa(ast, state) {
    return this.statistic(ast, state, "MAXA", (...args) => {
      const values = webSheetFormulaAValues(args);
      return values instanceof CellError ? values : values.length ? Math.max(...values) : 0;
    });
  }

  mina(ast, state) {
    return this.statistic(ast, state, "MINA", (...args) => {
      const values = webSheetFormulaAValues(args);
      return values instanceof CellError ? values : values.length ? Math.min(...values) : 0;
    });
  }

  median(ast, state) {
    return this.statistic(ast, state, "MEDIAN", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaMedian(values);
    });
  }

  numericStatistic(ast, state, name, compute, sample) {
    return this.statistic(ast, state, name, (...args) =>
      compute(args, sample));
  }

  stdevS(ast, state) {
    return this.numericStatistic(ast, state, "STDEV.S", webSheetFormulaStdevFromArgs, true);
  }

  stdevP(ast, state) {
    return this.numericStatistic(ast, state, "STDEV.P", webSheetFormulaStdevFromArgs, false);
  }

  stdev(ast, state) {
    return this.numericStatistic(ast, state, "STDEV", webSheetFormulaStdevFromArgs, true);
  }

  stdevp(ast, state) {
    return this.numericStatistic(ast, state, "STDEVP", webSheetFormulaStdevFromArgs, false);
  }

  stdeva(ast, state) {
    return this.statistic(ast, state, "STDEVA", (...args) => webSheetFormulaStdevFromArgs(args, true, true));
  }

  stdevpa(ast, state) {
    return this.statistic(ast, state, "STDEVPA", (...args) => webSheetFormulaStdevFromArgs(args, false, true));
  }

  varS(ast, state) {
    return this.numericStatistic(ast, state, "VAR.S", webSheetFormulaVarianceFromArgs, true);
  }

  varP(ast, state) {
    return this.numericStatistic(ast, state, "VAR.P", webSheetFormulaVarianceFromArgs, false);
  }

  varLegacy(ast, state) {
    return this.numericStatistic(ast, state, "VAR", webSheetFormulaVarianceFromArgs, true);
  }

  varp(ast, state) {
    return this.numericStatistic(ast, state, "VARP", webSheetFormulaVarianceFromArgs, false);
  }

  vara(ast, state) {
    return this.statistic(ast, state, "VARA", (...args) => webSheetFormulaVarianceFromArgs(args, true, true));
  }

  varpa(ast, state) {
    return this.statistic(ast, state, "VARPA", (...args) => webSheetFormulaVarianceFromArgs(args, false, true));
  }

  correl(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CORREL"), (array1, array2) => webSheetFormulaCorrelation(array1, array2));
  }

  covarianceS(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COVARIANCE.S"), (array1, array2) => webSheetFormulaCovariance(array1, array2, true));
  }

  covarianceP(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COVARIANCE.P"), (array1, array2) => webSheetFormulaCovariance(array1, array2, false));
  }

  covar(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COVAR"), (array1, array2) => webSheetFormulaCovariance(array1, array2, false));
  }

  slope(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SLOPE"), (knownY, knownX) => {
      const regression = webSheetFormulaRegression(knownY, knownX);
      return regression instanceof CellError ? regression : regression.slope;
    });
  }

  avedev(ast, state) {
    return this.statistic(ast, state, "AVEDEV", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaAverageDeviation(values);
    });
  }

  devsq(ast, state) {
    return this.statistic(ast, state, "DEVSQ", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaDevSq(values);
    });
  }

  geomean(ast, state) {
    return this.statistic(ast, state, "GEOMEAN", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaGeoMean(values);
    });
  }

  harmean(ast, state) {
    return this.statistic(ast, state, "HARMEAN", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaHarMean(values);
    });
  }

  pearson(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PEARSON"), (array1, array2) => webSheetFormulaCorrelation(array1, array2));
  }

  rsq(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("RSQ"), (knownY, knownX) => {
      const correlation = webSheetFormulaCorrelation(knownY, knownX);
      return correlation instanceof CellError ? correlation : correlation ** 2;
    });
  }

  steyx(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("STEYX"), (knownY, knownX) => webSheetFormulaSteyx(knownY, knownX));
  }

  skew(ast, state) {
    return this.statistic(ast, state, "SKEW", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaSkew(values, false);
    });
  }

  skewP(ast, state) {
    return this.statistic(ast, state, "SKEW.P", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaSkew(values, true);
    });
  }

  normDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORM.DIST"), (x, mean, standardDev, cumulative) =>
      cumulative ? webSheetFormulaNormalCdf(x, mean, standardDev) : webSheetFormulaNormalPdf(x, mean, standardDev),
    );
  }

  normDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORMDIST"), (x, mean, standardDev, cumulative) =>
      cumulative ? webSheetFormulaNormalCdf(x, mean, standardDev) : webSheetFormulaNormalPdf(x, mean, standardDev),
    );
  }

  normSDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORM.S.DIST"), (z, cumulative) =>
      cumulative ? webSheetFormulaNormalCdf(z, 0, 1) : webSheetFormulaNormalPdf(z, 0, 1),
    );
  }

  normSDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORMSDIST"), (z) => webSheetFormulaNormalCdf(z, 0, 1));
  }

  normInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORM.INV"), (probability, mean, standardDev) =>
      webSheetFormulaNormalInv(probability, mean, standardDev),
    );
  }

  normInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORMINV"), (probability, mean, standardDev) =>
      webSheetFormulaNormalInv(probability, mean, standardDev),
    );
  }

  normSInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORM.S.INV"), (probability) => webSheetFormulaInverseStandardNormal(probability));
  }

  normSInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NORMSINV"), (probability) => webSheetFormulaInverseStandardNormal(probability));
  }

  standardize(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("STANDARDIZE"), (x, mean, standardDev) =>
      standardDev > 0 ? (x - mean) / standardDev : webSheetFormulaError(ErrorType.NUM),
    );
  }

  trimmean(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TRIMMEAN"), (array, percent) =>
      webSheetFormulaTrimMean(array, percent),
    );
  }

  exponDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EXPON.DIST"), (x, lambda, cumulative) =>
      webSheetFormulaExponDist(x, lambda, cumulative),
    );
  }

  exponDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EXPONDIST"), (x, lambda, cumulative) =>
      webSheetFormulaExponDist(x, lambda, cumulative),
    );
  }

  poissonDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("POISSON.DIST"), (x, mean, cumulative) =>
      webSheetFormulaPoissonDist(x, mean, cumulative),
    );
  }

  poissonDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("POISSON"), (x, mean, cumulative) =>
      webSheetFormulaPoissonDist(x, mean, cumulative),
    );
  }

  binomDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BINOM.DIST"), (numberS, trials, probabilityS, cumulative) =>
      webSheetFormulaBinomDist(numberS, trials, probabilityS, cumulative),
    );
  }

  binomDistRange(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BINOM.DIST.RANGE"), (trials, probabilityS, numberS, numberS2) =>
      webSheetFormulaBinomDistRange(trials, probabilityS, numberS, numberS2),
    );
  }

  binomDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BINOMDIST"), (numberS, trials, probabilityS, cumulative) =>
      webSheetFormulaBinomDist(numberS, trials, probabilityS, cumulative),
    );
  }

  binomInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BINOM.INV"), (trials, probabilityS, alpha) =>
      webSheetFormulaBinomInv(trials, probabilityS, alpha),
    );
  }

  critbinom(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CRITBINOM"), (trials, probabilityS, alpha) =>
      webSheetFormulaBinomInv(trials, probabilityS, alpha),
    );
  }

  fisher(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FISHER"), (x) =>
      x > -1 && x < 1 ? 0.5 * Math.log((1 + x) / (1 - x)) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  fisherinv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FISHERINV"), (y) => Math.tanh(y));
  }

  gamma(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAMMA"), (number) => webSheetFormulaGamma(number));
  }

  gammaln(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAMMALN"), (number) => {
      const result = webSheetFormulaLogGammaPositive(number);
      return Number.isFinite(result) ? result : webSheetFormulaError(ErrorType.NUM);
    });
  }

  gammalnPrecise(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAMMALN.PRECISE"), (number) => {
      const result = webSheetFormulaLogGammaPositive(number);
      return Number.isFinite(result) ? result : webSheetFormulaError(ErrorType.NUM);
    });
  }

  gammaDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAMMA.DIST"), (x, alpha, beta, cumulative) =>
      webSheetFormulaGammaDist(x, alpha, beta, cumulative),
    );
  }

  gammaDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAMMADIST"), (x, alpha, beta, cumulative) =>
      webSheetFormulaGammaDist(x, alpha, beta, cumulative),
    );
  }

  gammaInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAMMA.INV"), (probability, alpha, beta) =>
      webSheetFormulaGammaInv(probability, alpha, beta),
    );
  }

  gammaInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAMMAINV"), (probability, alpha, beta) =>
      webSheetFormulaGammaInv(probability, alpha, beta),
    );
  }

  betaDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BETA.DIST"), (x, alpha, beta, cumulative, lower, upper) =>
      webSheetFormulaBetaDist(x, alpha, beta, cumulative, lower, upper),
    );
  }

  betaDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BETADIST"), (x, alpha, beta, lower, upper) =>
      webSheetFormulaBetaDist(x, alpha, beta, true, lower, upper),
    );
  }

  betaInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BETA.INV"), (probability, alpha, beta, lower, upper) =>
      webSheetFormulaBetaInv(probability, alpha, beta, lower, upper),
    );
  }

  betaInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BETAINV"), (probability, alpha, beta, lower, upper) =>
      webSheetFormulaBetaInv(probability, alpha, beta, lower, upper),
    );
  }

  chisqDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CHISQ.DIST"), (x, degFreedom, cumulative) =>
      webSheetFormulaChiSqDist(x, degFreedom, cumulative),
    );
  }

  chisqInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CHISQ.INV"), (probability, degFreedom) =>
      webSheetFormulaChiSqInv(probability, degFreedom, false),
    );
  }

  chiDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CHIDIST"), (x, degFreedom) => {
      const cumulative = webSheetFormulaChiSqDist(x, degFreedom, true);
      return cumulative instanceof CellError ? cumulative : 1 - cumulative;
    });
  }

  chiInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CHIINV"), (probability, degFreedom) =>
      webSheetFormulaChiSqInv(probability, degFreedom, true),
    );
  }

  weibullDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WEIBULL.DIST"), (x, alpha, beta, cumulative) =>
      webSheetFormulaWeibullDist(x, alpha, beta, cumulative),
    );
  }

  weibullDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WEIBULL"), (x, alpha, beta, cumulative) =>
      webSheetFormulaWeibullDist(x, alpha, beta, cumulative),
    );
  }

  hypgeomDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("HYPGEOM.DIST"), (sampleS, numberSample, populationS, numberPop, cumulative) =>
      webSheetFormulaHypergeomDist(sampleS, numberSample, populationS, numberPop, cumulative),
    );
  }

  hypgeomDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("HYPGEOMDIST"), (sampleS, numberSample, populationS, numberPop) =>
      webSheetFormulaHypergeomDist(sampleS, numberSample, populationS, numberPop, false),
    );
  }

  confidenceNorm(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CONFIDENCE.NORM"), (alpha, standardDev, size) =>
      webSheetFormulaConfidenceNorm(alpha, standardDev, size),
    );
  }

  confidenceT(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CONFIDENCE.T"), (alpha, standardDev, size) =>
      webSheetFormulaConfidenceT(alpha, standardDev, size),
    );
  }

  confidenceLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CONFIDENCE"), (alpha, standardDev, size) =>
      webSheetFormulaConfidenceNorm(alpha, standardDev, size),
    );
  }

  fDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("F.DIST"), (x, degFreedom1, degFreedom2, cumulative) =>
      webSheetFormulaFDist(x, degFreedom1, degFreedom2, cumulative),
    );
  }

  fDistRt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("F.DIST.RT"), (x, degFreedom1, degFreedom2) => {
      const cumulative = webSheetFormulaFDist(x, degFreedom1, degFreedom2, true);
      return cumulative instanceof CellError ? cumulative : 1 - cumulative;
    });
  }

  fInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("F.INV"), (probability, degFreedom1, degFreedom2) =>
      webSheetFormulaFInv(probability, degFreedom1, degFreedom2, false),
    );
  }

  fInvRt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("F.INV.RT"), (probability, degFreedom1, degFreedom2) =>
      webSheetFormulaFInv(probability, degFreedom1, degFreedom2, true),
    );
  }

  fDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FDIST"), (x, degFreedom1, degFreedom2) => {
      const cumulative = webSheetFormulaFDist(x, degFreedom1, degFreedom2, true);
      return cumulative instanceof CellError ? cumulative : 1 - cumulative;
    });
  }

  fInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FINV"), (probability, degFreedom1, degFreedom2) =>
      webSheetFormulaFInv(probability, degFreedom1, degFreedom2, true),
    );
  }

  fTest(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("F.TEST"), (array1, array2) =>
      webSheetFormulaFTest(array1, array2),
    );
  }

  fTestLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FTEST"), (array1, array2) =>
      webSheetFormulaFTest(array1, array2),
    );
  }

  zTest(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("Z.TEST"), (array, x, sigma) =>
      webSheetFormulaZTest(array, x, sigma),
    );
  }

  zTestLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ZTEST"), (array, x, sigma) =>
      webSheetFormulaZTest(array, x, sigma),
    );
  }

  chisqTest(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CHISQ.TEST"), (actualRange, expectedRange) =>
      webSheetFormulaChiSqTest(actualRange, expectedRange),
    );
  }

  chitestLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CHITEST"), (actualRange, expectedRange) =>
      webSheetFormulaChiSqTest(actualRange, expectedRange),
    );
  }

  tTest(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("T.TEST"), (array1, array2, tails, type) =>
      webSheetFormulaTTest(array1, array2, tails, type),
    );
  }

  ttestLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TTEST"), (array1, array2, tails, type) =>
      webSheetFormulaTTest(array1, array2, tails, type),
    );
  }

  tDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("T.DIST"), (x, degFreedom, cumulative) =>
      cumulative ? webSheetFormulaStudentTCdf(x, degFreedom) : webSheetFormulaStudentTPdf(x, degFreedom),
    );
  }

  tDistRt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("T.DIST.RT"), (x, degFreedom) => {
      const cumulative = webSheetFormulaStudentTCdf(x, degFreedom);
      return cumulative instanceof CellError ? cumulative : 1 - cumulative;
    });
  }

  tDist2t(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("T.DIST.2T"), (x, degFreedom) =>
      webSheetFormulaStudentTDistTwoTail(x, degFreedom),
    );
  }

  tInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("T.INV"), (probability, degFreedom) =>
      webSheetFormulaStudentTInv(probability, degFreedom),
    );
  }

  tInv2t(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("T.INV.2T"), (probability, degFreedom) => {
      if (!(probability > 0 && probability < 1)) return webSheetFormulaError(ErrorType.NUM);
      const result = dataAnalysisStudentTInverseTwoTail(probability, degFreedom);
      return Number.isFinite(result) ? result : webSheetFormulaError(ErrorType.NUM);
    });
  }

  tDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TDIST"), (x, degFreedom, tails) => {
      const normalizedTails = Math.trunc(Number(tails));
      if (normalizedTails === 1) {
        const cumulative = webSheetFormulaStudentTCdf(x, degFreedom);
        return cumulative instanceof CellError ? cumulative : 1 - cumulative;
      }
      if (normalizedTails === 2) return webSheetFormulaStudentTDistTwoTail(x, degFreedom);
      return webSheetFormulaError(ErrorType.NUM);
    });
  }

  tDistRtLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TDISTRT"), (x, degFreedom) => {
      const cumulative = webSheetFormulaStudentTCdf(x, degFreedom);
      return cumulative instanceof CellError ? cumulative : 1 - cumulative;
    });
  }

  tDist2tLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TDIST2T"), (x, degFreedom) =>
      webSheetFormulaStudentTDistTwoTail(x, degFreedom),
    );
  }

  tInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TINV"), (probability, degFreedom) => {
      const result = dataAnalysisStudentTInverseTwoTail(probability, degFreedom);
      return Number.isFinite(result) ? result : webSheetFormulaError(ErrorType.NUM);
    });
  }

  lognormDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOGNORM.DIST"), (x, mean, standardDev, cumulative) =>
      webSheetFormulaLogNormDist(x, mean, standardDev, cumulative),
    );
  }

  lognormDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOGNORMDIST"), (x, mean, standardDev) =>
      webSheetFormulaLogNormDist(x, mean, standardDev, true),
    );
  }

  lognormInv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOGNORM.INV"), (probability, mean, standardDev) =>
      webSheetFormulaLogNormInv(probability, mean, standardDev),
    );
  }

  lognormInvLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOGNORMINV"), (probability, mean, standardDev) =>
      webSheetFormulaLogNormInv(probability, mean, standardDev),
    );
  }

  negbinomDist(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NEGBINOM.DIST"), (numberF, numberS, probabilityS, cumulative) =>
      webSheetFormulaNegbinomDist(numberF, numberS, probabilityS, cumulative),
    );
  }

  negbinomDistLegacy(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NEGBINOMDIST"), (numberF, numberS, probabilityS) =>
      webSheetFormulaNegbinomDist(numberF, numberS, probabilityS, false),
    );
  }

  erf(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ERF"), (lowerLimit, upperLimit) => {
      const lower = webSheetFormulaErf(lowerLimit);
      if (upperLimit === WEBSHEET_FORMULA_NA_SENTINEL) return lower;
      return webSheetFormulaErf(upperLimit) - lower;
    });
  }

  erfc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ERFC"), (x) => 1 - webSheetFormulaErf(x));
  }

  erfPrecise(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ERF.PRECISE"), (x) => webSheetFormulaErf(x));
  }

  erfcPrecise(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ERFC.PRECISE"), (x) => 1 - webSheetFormulaErf(x));
  }

  phi(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PHI"), (x) => webSheetFormulaNormalPdf(x, 0, 1));
  }

  gauss(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GAUSS"), (z) => webSheetFormulaNormalCdf(z, 0, 1) - 0.5);
  }

  mod(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MOD"), (number, divisor) => webSheetFormulaMod(number, divisor));
  }

  power(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("POWER"), excelPower);
  }

  sqrt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SQRT"), (number) =>
      number >= 0 ? Math.sqrt(number) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  sqrtpi(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SQRTPI"), (number) =>
      number >= 0 ? Math.sqrt(number * Math.PI) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  ln(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LN"), (number) =>
      number > 0 ? Math.log(number) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  log(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOG"), (number, base) => {
      const normalizedBase = base === WEBSHEET_FORMULA_NA_SENTINEL ? 10 : base;
      if (number <= 0 || normalizedBase <= 0) return webSheetFormulaError(ErrorType.NUM);
      if (normalizedBase === 1) return webSheetFormulaError(ErrorType.DIV_BY_ZERO);
      return Math.log(number) / Math.log(normalizedBase);
    });
  }

  log10(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOG10"), (number) =>
      number > 0 ? Math.log10(number) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  exp(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EXP"), (number) => {
      const result = Math.exp(number);
      return Number.isFinite(result) ? result : webSheetFormulaError(ErrorType.NUM);
    });
  }

  fact(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FACT"), (number) => webSheetFormulaFactorialResult(number));
  }

  factdouble(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FACTDOUBLE"), (number) => webSheetFormulaDoubleFactorial(number));
  }

  combin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COMBIN"), (number, numberChosen) =>
      webSheetFormulaCombinationResult(number, numberChosen),
    );
  }

  combina(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COMBINA"), (number, numberChosen) =>
      webSheetFormulaCombinationA(number, numberChosen),
    );
  }

  permut(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PERMUT"), (number, numberChosen) =>
      webSheetFormulaPermutation(number, numberChosen),
    );
  }

  permutationa(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PERMUTATIONA"), (number, numberChosen) =>
      webSheetFormulaPermutationA(number, numberChosen),
    );
  }

  multinomial(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MULTINOMIAL"), (...args) => {
      const values = webSheetFormulaNumericValues(args);
      if (values instanceof CellError) return values;
      if (values.some((value) => value < 0)) return webSheetFormulaError(ErrorType.NUM);
      const ints = values.map((value) => Math.trunc(value));
      const total = ints.reduce((sum, value) => sum + value, 0);
      const numerator = webSheetFormulaFactorialResult(total);
      if (numerator instanceof CellError) return numerator;
      const denominator = ints.reduce((product, value) => product * webSheetFormulaFactorial(value), 1);
      return numerator / denominator;
    });
  }

  gcd(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GCD"), (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaGreatestCommonDivisor(values.map((value) => Math.trunc(value)));
    });
  }

  lcm(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LCM"), (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaLeastCommonMultiple(values.map((value) => Math.trunc(value)));
    });
  }

  pi(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PI"), () => Math.PI);
  }

  sin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SIN"), (number) => Math.sin(number));
  }

  cos(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COS"), (number) => Math.cos(number));
  }

  tan(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TAN"), (number) => Math.tan(number));
  }

  asin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ASIN"), (number) =>
      number >= -1 && number <= 1 ? Math.asin(number) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  acos(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ACOS"), (number) =>
      number >= -1 && number <= 1 ? Math.acos(number) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  atan(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ATAN"), (number) => Math.atan(number));
  }

  atan2(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ATAN2"), (xNum, yNum) =>
      xNum === 0 && yNum === 0 ? webSheetFormulaError(ErrorType.DIV_BY_ZERO) : Math.atan2(yNum, xNum),
    );
  }

  degrees(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DEGREES"), (angle) => angle * 180 / Math.PI);
  }

  radians(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("RADIANS"), (angle) => angle * Math.PI / 180);
  }

  sinh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SINH"), (number) => Math.sinh(number));
  }

  cosh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COSH"), (number) => Math.cosh(number));
  }

  tanh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TANH"), (number) => Math.tanh(number));
  }

  asinh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ASINH"), (number) => Math.asinh(number));
  }

  acosh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ACOSH"), (number) =>
      number >= 1 ? Math.acosh(number) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  atanh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ATANH"), (number) =>
      number > -1 && number < 1 ? Math.atanh(number) : webSheetFormulaError(ErrorType.NUM),
    );
  }

  cot(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COT"), (number) => webSheetFormulaTrigReciprocal(number, Math.tan));
  }

  sec(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SEC"), (number) => webSheetFormulaTrigReciprocal(number, Math.cos));
  }

  csc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CSC"), (number) => webSheetFormulaTrigReciprocal(number, Math.sin));
  }

  acot(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ACOT"), (number) => webSheetFormulaAcot(number));
  }

  coth(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COTH"), (number) => webSheetFormulaTrigReciprocal(number, Math.tanh));
  }

  sech(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SECH"), (number) => webSheetFormulaTrigReciprocal(number, Math.cosh));
  }

  csch(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CSCH"), (number) => webSheetFormulaTrigReciprocal(number, Math.sinh));
  }

  seriessum(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SERIESSUM"), (x, n, m, coefficients) =>
      webSheetFormulaSeriesSum(x, n, m, coefficients),
    );
  }

  sumsq(ast, state) {
    return this.statistic(ast, state, "SUMSQ", (...args) => {
      const values = webSheetFormulaNumericValues(args, { ignoreReferenceErrors: true });
      return values instanceof CellError ? values : values.reduce((sum, value) => sum + value * value, 0);
    });
  }

  sumx2my2(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SUMX2MY2"), (arrayX, arrayY) =>
      webSheetFormulaSumPairwiseSquares(arrayX, arrayY, "x2my2"),
    );
  }

  sumx2py2(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SUMX2PY2"), (arrayX, arrayY) =>
      webSheetFormulaSumPairwiseSquares(arrayX, arrayY, "x2py2"),
    );
  }

  sumxmy2(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SUMXMY2"), (arrayX, arrayY) =>
      webSheetFormulaSumPairwiseSquares(arrayX, arrayY, "xmy2"),
    );
  }

  even(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EVEN"), (number) => webSheetFormulaRoundAwayToParity(number, 0));
  }

  odd(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ODD"), (number) => webSheetFormulaRoundAwayToParity(number, 1));
  }

  isoCeiling(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISO.CEILING"), (number, significance) =>
      webSheetFormulaCeilingPrecise(number, significance),
    );
  }

  maxifs(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MAXIFS"), (maxRange, ...criteriaArgs) => {
      const matched = webSheetFormulaConditionalValues(maxRange, criteriaArgs);
      return matched instanceof CellError ? matched : matched.length ? Math.max(...matched) : 0;
    });
  }

  minifs(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MINIFS"), (minRange, ...criteriaArgs) => {
      const matched = webSheetFormulaConditionalValues(minRange, criteriaArgs);
      return matched instanceof CellError ? matched : matched.length ? Math.min(...matched) : 0;
    });
  }

  modeSngl(ast, state) {
    return this.statistic(ast, state, "MODE.SNGL", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaModeSnglValue(values);
    });
  }

  modeMult(ast, state) {
    const values = this.modeValues(ast, state);
    if (values instanceof CellError) return values;
    const modes = webSheetFormulaModeMultValues(values);
    return modes instanceof CellError ? modes : SimpleRangeValue.onlyValues(modes.map((value) => [value]));
  }

  modeMultArraySize(ast, state) {
    try {
      const values = this.modeValues(ast, state);
      const modes = values instanceof CellError ? [] : webSheetFormulaModeMultValues(values);
      if (Array.isArray(modes) && modes.length) return new ArraySize(1, modes.length);
    } catch {
      // Fall back to input size when formula values are not available during sizing.
    }
    const sizes = (ast.args || []).map((arg) => this.arraySizeForAst(arg, state)).filter(Boolean);
    const height = Math.max(1, sizes.reduce((sum, size) => sum + Math.max(1, size.width) * Math.max(1, size.height), 0));
    return new ArraySize(1, height);
  }

  kurt(ast, state) {
    return this.statistic(ast, state, "KURT", (...args) => {
      const values = webSheetFormulaNumericValues(args);
      return values instanceof CellError ? values : webSheetFormulaKurt(values);
    });
  }

  rankEq(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("RANK.EQ"), (number, ref, order) =>
      webSheetFormulaRank(number, ref, order, false),
    );
  }

  rankAvg(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("RANK.AVG"), (number, ref, order) =>
      webSheetFormulaRank(number, ref, order, true),
    );
  }

  percentileInc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PERCENTILE.INC"), (array, k) => {
      const values = webSheetFormulaNumericValues([array]);
      if (values instanceof CellError) return values;
      return webSheetFormulaPercentile(values, k, false);
    });
  }

  percentileExc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PERCENTILE.EXC"), (array, k) => {
      const values = webSheetFormulaNumericValues([array]);
      if (values instanceof CellError) return values;
      return webSheetFormulaPercentile(values, k, true);
    });
  }

  percentRankInc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PERCENTRANK.INC"), (array, x, significance) => {
      const values = webSheetFormulaNumericValues([array]);
      return values instanceof CellError ? values : webSheetFormulaPercentRank(values, x, significance, false);
    });
  }

  percentRankExc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PERCENTRANK.EXC"), (array, x, significance) => {
      const values = webSheetFormulaNumericValues([array]);
      return values instanceof CellError ? values : webSheetFormulaPercentRank(values, x, significance, true);
    });
  }

  quartileInc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("QUARTILE.INC"), (array, quart) => {
      const q = Math.trunc(Number(quart));
      if (q < 0 || q > 4) return webSheetFormulaError(ErrorType.NUM);
      const values = webSheetFormulaNumericValues([array]);
      if (values instanceof CellError) return values;
      return webSheetFormulaPercentile(values, q / 4, false);
    });
  }

  quartileExc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("QUARTILE.EXC"), (array, quart) => {
      const q = Math.trunc(Number(quart));
      if (q < 1 || q > 3) return webSheetFormulaError(ErrorType.NUM);
      const values = webSheetFormulaNumericValues([array]);
      if (values instanceof CellError) return values;
      return webSheetFormulaPercentile(values, q / 4, true);
    });
  }

  prob(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PROB"), (xRange, probRange, lowerLimit, upperLimit) =>
      webSheetFormulaProb(xRange, probRange, lowerLimit, upperLimit),
    );
  }

  frequency(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FREQUENCY"), (dataArray, binsArray) => {
      const counts = webSheetFormulaFrequency(dataArray, binsArray);
      return counts instanceof CellError ? counts : SimpleRangeValue.onlyValues(counts.map((value) => [value]));
    });
  }

  frequencyArraySize(ast, state) {
    const bins = this.arraySizeForAst(ast.args?.[1], state);
    const count = bins ? Math.max(1, bins.width) * Math.max(1, bins.height) + 1 : 1;
    return new ArraySize(1, count);
  }

  linest(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LINEST"), (knownY, knownX, constant, stats) => {
      const fit = webSheetFormulaMultipleRegression(knownY, knownX, { constant });
      if (fit instanceof CellError) return fit;
      return SimpleRangeValue.onlyValues(webSheetFormulaRegressionResultMatrix(fit, { stats }));
    });
  }

  logest(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOGEST"), (knownY, knownX, constant, stats) => {
      const fit = webSheetFormulaMultipleRegression(knownY, knownX, { constant, logY: true });
      if (fit instanceof CellError) return fit;
      return SimpleRangeValue.onlyValues(webSheetFormulaRegressionResultMatrix(fit, { stats, logOutput: true }));
    });
  }

  linestArraySize(ast, state) {
    const ySize = this.arraySizeForAst(ast.args?.[0], state);
    const xSize = ast.args?.[1] && ast.args[1].type !== "EMPTY" ? this.arraySizeForAst(ast.args[1], state) : null;
    const featureCount = webSheetFormulaRegressionFeatureCountFromSizes(ySize, xSize);
    const stats = webSheetFormulaAstBooleanLiteral(ast.args?.[3], false);
    return new ArraySize(featureCount + 1, stats ? 5 : 1);
  }

  trend(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TREND"), (knownY, knownX, newX, constant) => {
      const fit = webSheetFormulaMultipleRegression(knownY, knownX, { constant });
      if (fit instanceof CellError) return fit;
      const result = webSheetFormulaRegressionPredict(fit, newX);
      return result instanceof CellError ? result : SimpleRangeValue.onlyValues(result);
    });
  }

  growth(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GROWTH"), (knownY, knownX, newX, constant) => {
      const fit = webSheetFormulaMultipleRegression(knownY, knownX, { constant, logY: true });
      if (fit instanceof CellError) return fit;
      const result = webSheetFormulaRegressionPredict(fit, newX, { exp: true });
      return result instanceof CellError ? result : SimpleRangeValue.onlyValues(result);
    });
  }

  trendArraySize(ast, state) {
    const ySize = this.arraySizeForAst(ast.args?.[0], state) || new ArraySize(1, 1);
    const xSize = ast.args?.[1] && ast.args[1].type !== "EMPTY" ? this.arraySizeForAst(ast.args[1], state) : null;
    const newXSize = ast.args?.[2] && ast.args[2].type !== "EMPTY" ? this.arraySizeForAst(ast.args[2], state) : null;
    if (!newXSize) return new ArraySize(Math.max(1, ySize.width), Math.max(1, ySize.height));
    const featureCount = webSheetFormulaRegressionFeatureCountFromSizes(ySize, xSize);
    if (featureCount > 1) {
      if (newXSize.width === featureCount) return new ArraySize(1, Math.max(1, newXSize.height));
      if (newXSize.height === featureCount) return new ArraySize(Math.max(1, newXSize.width), 1);
    }
    return new ArraySize(Math.max(1, newXSize.width), Math.max(1, newXSize.height));
  }

  intercept(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("INTERCEPT"), (knownY, knownX) => {
      const regression = webSheetFormulaRegression(knownY, knownX);
      return regression instanceof CellError ? regression : regression.intercept;
    });
  }

  forecastLinear(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FORECAST.LINEAR"), (x, knownY, knownX) => {
      const regression = webSheetFormulaRegression(knownY, knownX);
      return regression instanceof CellError ? regression : regression.predict(x);
    });
  }

  dollar(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DOLLAR"), (number, decimals) => {
      const rounded = webSheetFormulaRoundToDecimals(number, decimals);
      const formatted = webSheetFormulaFormatFixed(rounded, decimals, true);
      return rounded < 0 ? `($${formatted.slice(1)})` : `$${formatted}`;
    });
  }

  fixed(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FIXED"), (number, decimals, noCommas) =>
      webSheetFormulaFormatFixed(number, decimals, !noCommas),
    );
  }

  numbervalue(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NUMBERVALUE"), (text, decimalSeparator, groupSeparator) => {
      return separatedNumber(text, decimalSeparator, groupSeparator) ?? webSheetFormulaError(ErrorType.VALUE);
    });
  }

  errorType(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ERROR.TYPE"), (value) => {
      if (!(value instanceof CellError)) return webSheetFormulaError(ErrorType.NA);
      return {
        [ErrorType.DIV_BY_ZERO]: 2,
        [ErrorType.VALUE]: 3,
        [ErrorType.REF]: 4,
        [ErrorType.NAME]: 5,
        [ErrorType.NUM]: 6,
        [ErrorType.NA]: 7,
        [ErrorType.SPILL]: 9,
        [ErrorType.ERROR]: 14,
        [ErrorType.CYCLE]: 14,
      }[value.type] || 14;
    });
  }

  isblank(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISBLANK"), (value) =>
      webSheetFormulaIsBlankCell(webSheetFormulaRawValue(webSheetFormulaScalar(value))),
    );
  }

  iserror(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISERROR"), (value) => value instanceof CellError);
  }

  iserr(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISERR"), (value) => value instanceof CellError && value.type !== ErrorType.NA);
  }

  isna(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISNA"), (value) => value instanceof CellError && value.type === ErrorType.NA);
  }

  isnumber(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISNUMBER"), (value) =>
      typeof webSheetFormulaRawValue(webSheetFormulaScalar(value)) === "number",
    );
  }

  istext(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISTEXT"), (value) =>
      typeof webSheetFormulaRawValue(webSheetFormulaScalar(value)) === "string",
    );
  }

  isnontext(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISNONTEXT"), (value) =>
      typeof webSheetFormulaRawValue(webSheetFormulaScalar(value)) !== "string",
    );
  }

  islogical(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISLOGICAL"), (value) =>
      typeof webSheetFormulaRawValue(webSheetFormulaScalar(value)) === "boolean",
    );
  }

  iseven(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISEVEN"), (value) => {
      const number = webSheetFormulaNumber(value);
      return number instanceof CellError ? number : Number.isFinite(number) ? Math.trunc(Math.abs(number)) % 2 === 0 : webSheetFormulaError(ErrorType.VALUE);
    });
  }

  isodd(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISODD"), (value) => {
      const number = webSheetFormulaNumber(value);
      return number instanceof CellError ? number : Number.isFinite(number) ? Math.trunc(Math.abs(number)) % 2 === 1 : webSheetFormulaError(ErrorType.VALUE);
    });
  }

  nFunction(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("N"), (value) => webSheetFormulaInfoN(value));
  }

  na() {
    return webSheetFormulaError(ErrorType.NA);
  }

  type(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TYPE"), (value) => {
      if (value instanceof SimpleRangeValue) return 64;
      if (value instanceof CellError) return 16;
      const raw = webSheetFormulaRawValue(value);
      if (typeof raw === "boolean") return 4;
      if (typeof raw === "string") return 2;
      return 1;
    });
  }

  // Metadata consumers need the identity of the selected reference,
  // including when it points to a blank or an error, not its value.
  referenceInfo(node, state, position) {
    const direct = webSheetFormulaReferenceFromAstArg(node, state.formulaAddress);
    if (direct || !computedPosition(node)) return direct;
    const at = position ?? referencePosition(this, node, state);
    if (!at || at instanceof CellError) return at;
    // Local metadata (formula text, protection and format) is unavailable
    // in an external cache. Never resolve its coordinates on a local sheet.
    if (isExternalSheet(at.sheet)) return webSheetFormulaError(ErrorType.REF);
    return {
      sheetIndex: webSheetFormulaSheetIndexFromFormulaSheetId(at.sheet),
      top: at.row + 1, left: at.col + 1,
      bottom: at.row + (at.height ?? 1), right: at.col + (at.width ?? 1),
    };
  }

  isref(ast, state) {
    if ((ast.args || []).length !== 1) return webSheetFormulaError(ErrorType.NA);
    const position = referencePosition(this,ast.args[0],state);
    if (position) return !(position instanceof CellError);
    if (webSheetFormulaReferenceFromAstArg(ast.args[0], state.formulaAddress)) return true;
    return this.runFunction(ast.args, state, this.metadata("ISREF"), (value) => value instanceof SimpleRangeValue);
  }

  isformula(ast, state) {
    if ((ast.args || []).length !== 1) return webSheetFormulaError(ErrorType.NA);
    const ref = webSheetFormulaReferenceCell(this.referenceInfo(ast.args[0], state));
    observeFormulaIdentity(this.dependencyGraph, state.formulaAddress, ast, ref, false);
    return Boolean(cellHasFormulaContent(ref?.cell));
  }

  formulatext(ast, state) {
    if ((ast.args || []).length !== 1) return webSheetFormulaError(ErrorType.NA);
    const position = this.referenceInfo(ast.args[0], state);
    if (position instanceof CellError) return position;
    const ref = webSheetFormulaReferenceCell(position);
    if (ref && hiddenFormula(ref.sheet,ref.row,ref.col)) return webSheetFormulaError(ErrorType.NA);
    observeFormulaIdentity(this.dependencyGraph, state.formulaAddress, ast, ref, true);
    const formula = storedFormula(ref?.cell);
    return formula ? String(formula) : webSheetFormulaError(ErrorType.NA);
  }

  sheet(ast, state) {
    const args = ast.args || [];
    if (args.length > 1) return webSheetFormulaError(ErrorType.NA);
    if (!args.length) return webSheetFormulaSheetIndexFromFormulaSheetId(state.formulaAddress?.sheet) + 1;
    const ref = this.referenceInfo(args[0], state);
    if (ref instanceof CellError) return ref;
    if (ref) return ref.sheetIndex + 1;
    return this.runFunction(args, state, this.metadata("SHEET"), (value) => {
      const text = String(webSheetFormulaRawValue(value) ?? "").trim();
      const index = state.model?.sheets?.findIndex((sheet) => sheet.name === text) ?? -1;
      return index >= 0 ? index + 1 : webSheetFormulaError(ErrorType.NA);
    });
  }

  sheets(ast, state) {
    const args = ast.args || [];
    if (args.length > 1) return webSheetFormulaError(ErrorType.NA);
    if (!args.length) return state.model?.sheets?.length || 0;
    const ref = this.referenceInfo(args[0], state);
    if (ref instanceof CellError) return ref;
    if (ref) return 1;
    return this.runFunction(args, state, this.metadata("SHEETS"), (value) => {
      if (value instanceof SimpleRangeValue) return 1;
      const text = String(webSheetFormulaRawValue(value) ?? "").trim();
      return (state.model?.sheets || []).some((sheet) => sheet.name === text) ? 1 : webSheetFormulaError(ErrorType.NA);
    });
  }

  cell(ast, state) {
    const args = ast.args || [];
    if (args.length < 1 || args.length > 2) return webSheetFormulaError(ErrorType.NA);
    const infoType = webSheetFormulaText(this.evaluateAst(args[0], state));
    if (infoType instanceof CellError) return infoType;
    const key = String(infoType || "").trim().toLocaleLowerCase();
    const at = computedPosition(args[1]) && referencePosition(this, args[1], state);
    if (isExternalSheet(at?.sheet)) {
      if (key === "row") return at.row + 1;
      if (key === "col") return at.col + 1;
      if (key === "contents") return externalRectangle(at, 1, 1);
      return webSheetFormulaError(ErrorType.REF);
    }
    const refRange = args[1]
      ? this.referenceInfo(args[1], state, at)
      : {
          sheetIndex: webSheetFormulaSheetIndexFromFormulaSheetId(state.formulaAddress?.sheet),
          top: Number(state.formulaAddress?.row || 0) + 1,
          left: Number(state.formulaAddress?.col || 0) + 1,
          bottom: Number(state.formulaAddress?.row || 0) + 1,
          right: Number(state.formulaAddress?.col || 0) + 1,
        };
    if (refRange instanceof CellError) return refRange;
    const ref = webSheetFormulaReferenceCell(refRange);
    if (!ref) return webSheetFormulaError(ErrorType.REF);
    const sheetId = getSheetId(ref.sheet.name);
    if (key === "address") return `$${columnName(ref.col)}$${ref.row}`;
    if (key === "col") return ref.col;
    if (key === "row") return ref.row;
    if (key === "contents") return formulaScalarValueForCell(ref.sheet, sheetId, ref.row, ref.col);
    if (key === "filename") return `${webSheetFormulaWorkbookFileName()}${ref.sheet.name || ""}`;
    if (key === "format") return webSheetFormulaCellInfoFormat(ref.cell);
    if (key === "type") return webSheetFormulaCellInfoType(ref.cell);
    if (key === "width") {
      const width = Number(ref.sheet.columns?.[ref.col - 1]?.width || ref.sheet.defaultColumnWidth || columnWidthToPixels(8.43));
      return Math.max(0, Math.round(width / 7));
    }
    if (key === "prefix") return "";
    if (key === "protect") return protectionAt(ref.sheet,ref.row,ref.col)?.locked === false ? 0 : 1;
    return webSheetFormulaError(ErrorType.VALUE);
  }

  info(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("INFO"), (typeText) => {
      const key = String(typeText || "").trim().toLocaleLowerCase();
      if (key === "system") return "mac";
      if (key === "release") return "WebSheet 0.1.0";
      if (key === "recalc") return "Automatic";
      if (key === "directory") return "";
      if (key === "numfile") return state.model?.sheets?.length || 0;
      if (key === "origin") return "$A:$A";
      if (key === "osversion") {
        if (typeof navigator !== "undefined" && navigator.platform) return navigator.platform;
        return "macOS";
      }
      return webSheetFormulaError(ErrorType.VALUE);
    });
  }

  row(ast, state) {
    const args = ast.args || [];
    if (args.length > 1) return webSheetFormulaError(ErrorType.NA);
    if (!args.length) return Number(state.formulaAddress?.row || 0) + 1;
    const ref = webSheetFormulaReferenceFromAstArg(args[0], state.formulaAddress);
    if (ref) return ref.top;
    const position = referencePosition(this,args[0],state);
    if (position?.spill && position.height > 1)
      return SimpleRangeValue.onlyValues(Array.from({ length: position.height }, (_, i) => [position.row + i + 1]));
    if (position) return position instanceof CellError ? position : position.row + 1;
    return this.runFunction(args, state, this.metadata("ROW"), (value) => {
      if (value instanceof SimpleRangeValue) return 1;
      return webSheetFormulaError(ErrorType.VALUE);
    });
  }

  column(ast, state) {
    const args = ast.args || [];
    if (args.length > 1) return webSheetFormulaError(ErrorType.NA);
    if (!args.length) return Number(state.formulaAddress?.col || 0) + 1;
    const ref = webSheetFormulaReferenceFromAstArg(args[0], state.formulaAddress);
    if (ref) return ref.left;
    const position = referencePosition(this,args[0],state);
    if (position?.spill && position.width > 1)
      return SimpleRangeValue.onlyValues([Array.from({ length: position.width }, (_, i) => position.col + i + 1)]);
    if (position) return position instanceof CellError ? position : position.col + 1;
    return this.runFunction(args, state, this.metadata("COLUMN"), (value) => {
      if (value instanceof SimpleRangeValue) return 1;
      return webSheetFormulaError(ErrorType.VALUE);
    });
  }

  dimension(ast, state, name, axis) {
    // A cached error has an address, even if its value cannot be read.
    const arg = unwrapArgument(ast.args[0]);
    let base = arg;
    while (["CWSINDEX", "CWSOFFSET", "CWSRANGE"].includes(base?.procedureName))
      base = unwrapArgument(base.args[0]);
    if (ast.args.length === 1 && base?.procedureName === "CWSEXTERNAL") {
      const at = referencePosition(this, arg, state);
      return at instanceof CellError ? at : at[axis];
    }
    return this.runFunction(ast.args, state, this.metadata(name), array =>
      Math.max(1, referenceDimensions(array)[axis]));
  }

  rows(ast, state) {
    return this.dimension(ast, state, "ROWS", "height");
  }

  columns(ast, state) {
    return this.dimension(ast, state, "COLUMNS", "width");
  }

  hyperlink(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("HYPERLINK"), (linkLocation, friendlyName) => {
      if (linkLocation instanceof CellError) return linkLocation;
      const fallback = webSheetFormulaText(linkLocation);
      if (friendlyName === WEBSHEET_FORMULA_NA_SENTINEL) return fallback;
      const text = webSheetFormulaText(friendlyName);
      return text instanceof CellError ? text : text;
    });
  }

  tFunction(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("T"), (value) => {
      if (value instanceof CellError) return value;
      const raw = webSheetFormulaRawValue(webSheetFormulaScalar(value));
      return typeof raw === "string" ? raw : "";
    });
  }

  lookup(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("LOOKUP"), classicLookup);
  }

  mmult(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MMULT"), (array1, array2) => {
      const result = webSheetFormulaMatrixMultiply(array1, array2);
      return result instanceof CellError ? result : SimpleRangeValue.onlyValues(result);
    });
  }

  mmultArraySize(ast, state) {
    const left = this.arraySizeForAst(ast.args?.[0], state);
    const right = this.arraySizeForAst(ast.args?.[1], state);
    if (!left || !right) return new ArraySize(1, 1);
    return new ArraySize(Math.max(1, right.width), Math.max(1, left.height));
  }

  mdeterm(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MDETERM"), (array) => webSheetFormulaMatrixDeterminant(array));
  }

  minverse(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MINVERSE"), (array) => {
      const result = webSheetFormulaMatrixInverse(array);
      return result instanceof CellError ? result : SimpleRangeValue.onlyValues(result);
    });
  }

  minverseArraySize(ast, state) {
    const size = this.arraySizeForAst(ast.args?.[0], state);
    return size ? new ArraySize(Math.max(1, size.width), Math.max(1, size.height)) : new ArraySize(1, 1);
  }

  munit(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MUNIT"), (dimension) => {
      const result = webSheetFormulaMatrixIdentity(dimension);
      return result instanceof CellError ? result : SimpleRangeValue.onlyValues(result);
    });
  }

  munitArraySize(ast, state) {
    let dimension = webSheetFormulaAstNumberLiteral(ast.args?.[0], 1);
    try {
      const evaluated = ast.args?.[0] ? this.evaluateAst(ast.args[0], state) : dimension;
      const raw = webSheetFormulaRawValue(webSheetFormulaScalar(evaluated));
      if (Number.isFinite(Number(raw))) dimension = Number(raw);
    } catch {
      // Literal fallback is enough for sizing before formula values are available.
    }
    const size = Math.max(1, Math.trunc(Number(dimension) || 1));
    return new ArraySize(size, size);
  }

  xlookup(ast, state, shape) {
    // Keep the original AST for dependency tracking. A failure in the
    // optional fallback belongs only to keys with no match, never to hits.
    const args = ast.args.slice();
    const optional = args[3];
    const address = shape === "address";
    const invalid = () => webSheetFormulaError(ErrorType.VALUE);
    let fallback;
    if (optional && optional.type !== "EMPTY") args[3] = { type: "EMPTY" };
    return this.runFunction(args, state, this.metadata("XLOOKUP"), (keys, lookup, results, _, matchMode, searchMode) => {
      const output = unwrapArgument(args[2]);
      const start = results.range?.start || originOf(output, state);
      const one = (key) => {
        const hit = xlookupSelection(args[0].type === "EMPTY" ? null : key, lookup, results, matchMode, searchMode);
        if (hit instanceof CellError) return hit;
        if (!hit) {
          if (!optional || optional.type === "EMPTY") return webSheetFormulaError(ErrorType.NA);
          if (address) {
            const ref = referencePosition(this, optional, state);
            if (ref) return ref;
            const value = this.evaluateAst(optional, state);
            return value instanceof CellError ? value : invalid();
          }
          if (fallback === undefined) {
            fallback = referenceArgument(this, optional, state);
            if (!(fallback instanceof SimpleRangeValue) && originOf(unwrapArgument(optional), state))
              fallback = SimpleRangeValue.onlyValues([[fallback]]);
          }
          return fallback;
        }
        if (!address) return readSelection(results, hit, !!start || computedPosition(output));
        const base = start || referencePosition(this, output, state);
        if (base instanceof CellError) return base;
        if (!base) return invalid();
        return { ...hit, sheet: base.sheet, row: base.row + hit.row, col: base.col + hit.col };
      };
      if (!(keys instanceof SimpleRangeValue)) return one(keys);
      if (keys.width() === 1 && keys.height() === 1) return one(keys.data[0][0]);
      if (address) return invalid();
      // Excel lifts a vector of keys over the lookup, without implicit
      // intersection at the formula's row or column. Nested arrays cannot spill.
      return SimpleRangeValue.onlyValues(keys.data.map(row => row.map(key => {
        const hit = one(key);
        return hit instanceof SimpleRangeValue ? hit.data[0][0] : hit;
      })));
    });
  }

  xlookupArraySize(ast, state) {
    const keys = this.arraySizeForAst(ast.args?.[0], state);
    if (keys && (keys.width > 1 || keys.height > 1)) return new ArraySize(keys.width, keys.height);
    const lookup = this.arraySizeForAst(ast.args?.[1], state);
    const result = this.arraySizeForAst(ast.args?.[2], state);
    const axis = xlookupAxis(lookup, result);
    if (axis === "rows") return new ArraySize(result.width, 1);
    if (axis === "columns") return new ArraySize(1, result.height);
    return new ArraySize(1, 1);
  }

  xmatch(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("XMATCH"), (lookupValue, lookupArray, matchMode, searchMode) => {
      const key = ast.args[0].type === "EMPTY" ? null : lookupValue;
      const match = webSheetFormulaLookupMatchIndex(key, lookupArray, matchMode, searchMode);
      if (match.error) return match.error;
      return match.index >= 0 ? match.index + 1 : webSheetFormulaError(ErrorType.NA);
    });
  }

  filter(ast, state) {
    if (ast.args.length > 3) return webSheetFormulaError(ErrorType.NA);
    return this.runFunction(ast.args.slice(0, 2), state, this.metadata("FILTER"), (array, include) => {
      // if_empty is lazy. A matching row must not inherit the fallback error.
      const empty = Symbol();
      const data = filterFormulaMatrix(webSheetFormulaMatrix(array), webSheetFormulaMatrix(include),
        ast.args.length === 3 ? empty : undefined);
      return data[0]?.[0] === empty ? this.evaluateAst(ast.args[2], state) : SimpleRangeValue.onlyValues(data);
    });
  }

  sort(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SORT"), (array, sortIndex, sortOrder, byCol) => {
      const data = webSheetFormulaMatrix(array);
      if (Math.abs(sortOrder) !== 1 || sortIndex < 1 || sortIndex > (byCol ? data.length : data[0].length))
        return webSheetFormulaError(ErrorType.VALUE);
      const order = sortOrder;
      const index = sortIndex - 1;
      if (!byCol) {
        const sortedRows = [...data].sort((left, right) => webSheetFormulaCompareForSort(left[index], right[index]) * order);
        return SimpleRangeValue.onlyValues(sortedRows);
      }
      const { width } = webSheetFormulaMatrixDimensions(data);
      const columns = Array.from({ length: width }, (_, colIndex) => data.map((row) => row[colIndex]));
      columns.sort((left, right) => webSheetFormulaCompareForSort(left[index], right[index]) * order);
      const result = data.map((_, rowIndex) => columns.map((column) => column[rowIndex]));
      return SimpleRangeValue.onlyValues(result);
    });
  }

  sortby(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SORTBY"), (array, ...sortArgs) => {
      const descriptors = [];
      const source = webSheetFormulaMatrix(array);
      let columns;
      const transpose = rows => rows[0].map((_, c) => rows.map(row => row[c]));
      for (let index = 0; index < sortArgs.length; index += 2) {
        const values = webSheetFormulaMatrix(sortArgs[index]);
        const order = Number(sortArgs[index + 1] ?? 1);
        const horizontal = values[0].length > 1;
        if (Math.abs(order) !== 1 || (columns != null && columns !== horizontal) ||
            (horizontal ? values.length !== 1 || values[0].length !== source[0].length : values.length !== source.length))
          return webSheetFormulaError(ErrorType.VALUE);
        columns = horizontal;
        descriptors.push({ data: horizontal ? transpose(values) : values, order });
      }
      const sorted = sortByFormulaMatrix(columns ? transpose(source) : source, descriptors);
      return SimpleRangeValue.onlyValues(columns ? transpose(sorted) : sorted);
    });
  }

  sortArraySize(ast, state) {
    return webSheetFormulaArraySizeFromFirstArg(ast, state, this);
  }

  unique(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("UNIQUE"), (array, byCol, exactlyOnce) => {
      const data = webSheetFormulaMatrix(array);
      if (!byCol) {
        const counts = new Map();
        data.forEach((row) => counts.set(webSheetFormulaRowKey(row), (counts.get(webSheetFormulaRowKey(row)) || 0) + 1));
        const seen = new Set();
        const result = [];
        for (const row of data) {
          const key = webSheetFormulaRowKey(row);
          if (exactlyOnce && counts.get(key) !== 1) continue;
          if (!exactlyOnce && seen.has(key)) continue;
          seen.add(key);
          result.push(row);
        }
        return SimpleRangeValue.onlyValues(result.length ? result : [[calculationError()]]);
      }
      const { width } = webSheetFormulaMatrixDimensions(data);
      const columns = Array.from({ length: width }, (_, colIndex) => data.map((row) => row[colIndex]));
      const counts = new Map();
      columns.forEach((column) => counts.set(webSheetFormulaRowKey(column), (counts.get(webSheetFormulaRowKey(column)) || 0) + 1));
      const seen = new Set();
      const uniqueColumns = [];
      for (const column of columns) {
        const key = webSheetFormulaRowKey(column);
        if (exactlyOnce && counts.get(key) !== 1) continue;
        if (!exactlyOnce && seen.has(key)) continue;
        seen.add(key);
        uniqueColumns.push(column);
      }
      const result = data.map((_, rowIndex) => uniqueColumns.map((column) => column[rowIndex]));
      return SimpleRangeValue.onlyValues(result.length && result[0]?.length ? result : [[calculationError()]]);
    });
  }

  uniqueArraySize(ast, state) {
    return webSheetFormulaArraySizeFromFirstArg(ast, state, this);
  }

  sequence(ast, interpreterState) {
    return this.runFunction(ast.args, interpreterState, this.metadata("SEQUENCE"), (rows, columns, start, step) => {
      const height = Math.trunc(Number(rows));
      const width = Math.trunc(Number(columns));
      if (!Number.isFinite(height) || !Number.isFinite(width) || height < 1 || width < 1) {
        return webSheetFormulaError(ErrorType.VALUE);
      }
      const first = Number(start ?? 1);
      const increment = Number(step ?? 1);
      if (!Number.isFinite(first) || !Number.isFinite(increment)) return webSheetFormulaError(ErrorType.VALUE);
      return SimpleRangeValue.onlyValues(sequenceFormulaMatrix(height, width, first, increment));
    });
  }

  sequenceArraySize(ast) {
    const height = Math.max(1, Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[0], 1)));
    const width = Math.max(1, Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[1], 1)));
    return new ArraySize(width, height);
  }

  betweenReferences(ast, context) {
    return betweenReferences(this,ast,context);
  }

  selectedReference(ast, context) {
    return selectedReference(this, ast, context);
  }

  indirect(ast, interpreterState, shape) {
    return this.runFunction(ast.args, interpreterState, this.metadata("INDIRECT"), (refText, a1) => {
      const origin = interpreterState.formulaAddress;
      const graph = this.dependencyGraph;
      const sheetName = graph.sheetMapping.getSheetName(origin.sheet);
      const model = state.model;
      const sheets = model?.sheets || [];
      const sheetIndex = sheets.findIndex(sheet => sheet.name === sheetName);
      const range = indirectArea(refText, a1, {
        model, sheetIndex, row: origin.row + 1, col: origin.col + 1,
      }, {
        columnName, decodeRange, maxRows: EXCEL_MAX_ROWS, maxCols: EXCEL_MAX_COLS,
        lookupName: (name, index) => validationDefinedName(name, sheets[index])
          ? decodeFormulaRangeForSheet(name, sheets[index], index) : null,
      });
      const target = range && graph.sheetMapping.getSheetId(sheets[range.sheetIndex]?.name);
      if (target == null) return webSheetFormulaError(ErrorType.REF);
      const start = { sheet: target, row: range.top - 1, col: range.left - 1 };
      if (range.spill) {
        if (range.top !== range.bottom || range.left !== range.right) return webSheetFormulaError(ErrorType.REF);
        // Text references have no static edge. Track the anchor even if
        // there is no current spill so a later edit can restore the range.
        observeReference(graph, referenceOwner(graph, origin), start, 1, 1);
        return this.spillAt(start, shape);
      }
      return graphRectangle(this, interpreterState, start,
        range.bottom-range.top+1, range.right-range.left+1, shape);
    });
  }

  indirectArraySize(ast, interpreterState) {
    const literal = webSheetFormulaAstStringLiteral(ast.args?.[0]);
    if (!literal) return new ArraySize(1, 1);
    // Only a literal finite A1 rectangle has a safe pre-evaluation size.
    // Dynamic targets and whole axes use the active range at evaluation.
    if (ast.args.length !== 1) return new ArraySize(1, 1);
    const range = indirectArea(literal, true, { model: state.model }, {
      columnName, decodeRange, maxRows: EXCEL_MAX_ROWS, maxCols: EXCEL_MAX_COLS,
    });
    return range && !range.spill && range.bottom - range.top + 1 < EXCEL_MAX_ROWS &&
        range.right - range.left + 1 < EXCEL_MAX_COLS
      ? new ArraySize(range.right - range.left + 1, range.bottom - range.top + 1)
      : new ArraySize(1, 1);
  }

  take(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TAKE"), (array, rows, columns) =>
      SimpleRangeValue.onlyValues(takeFormulaMatrix(webSheetFormulaMatrix(array), rows, columns)),
    );
  }

  drop(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DROP"), (array, rows, columns) =>
      SimpleRangeValue.onlyValues(dropFormulaMatrix(webSheetFormulaMatrix(array), rows, columns)),
    );
  }

  stackArrays(ast, state, stack) {
    if (!ast.args.length) return webSheetFormulaError(ErrorType.VALUE);
    // Each argument is a block, including a scalar error. Do not let
    // argument coercion abort the entire stack on a single bad value.
    const blocks = ast.args.map((arg) => webSheetFormulaMatrix(this.evaluateAst(arg, state)));
    return SimpleRangeValue.onlyValues(stack(blocks));
  }

  vstack(ast, state) {
    return this.stackArrays(ast, state, vstackFormulaMatrices);
  }

  hstack(ast, state) {
    return this.stackArrays(ast, state, hstackFormulaMatrices);
  }

  selectAxis(ast, state, choose) {
    if (ast.args.length < 2) return webSheetFormulaError(ErrorType.VALUE);
    const data = webSheetFormulaMatrix(this.evaluateAst(ast.args[0], state));
    const indices = [];
    for (const arg of ast.args.slice(1)) {
      const values = webSheetFormulaMatrix(this.evaluateAst(arg, state));
      if (values.length > 1 && values[0].length > 1) return webSheetFormulaError(ErrorType.VALUE);
      for (const item of values.flat()) {
        if (item instanceof CellError) return item;
        if (typeof item === "symbol" || !Number.isFinite(Number(item))) return webSheetFormulaError(ErrorType.VALUE);
        indices.push(Number(item));
      }
    }
    return SimpleRangeValue.onlyValues(choose(data, indices));
  }

  chooserows(ast, state) {
    return this.selectAxis(ast, state, chooseRowsFormulaMatrix);
  }

  choosecols(ast, state) {
    return this.selectAxis(ast, state, chooseColsFormulaMatrix);
  }

  flattenArray(ast, state, name, flatten) {
    if (!ast.args.length) return webSheetFormulaError(ErrorType.VALUE);
    const metadata = this.metadata(name);
    // The engine unwraps an error in a single-cell range. Consume the
    // source as data so ignore=2/3 can filter that case as well.
    const data = webSheetFormulaMatrix(this.evaluateAst(ast.args[0], state));
    return this.runFunction(ast.args.slice(1), state, { ...metadata, parameters: metadata.parameters.slice(1) },
      (ignore, scanByColumn) => ignore < 0 || ignore > 3 ? webSheetFormulaError(ErrorType.VALUE)
        : SimpleRangeValue.onlyValues(flatten(data, ignore, scanByColumn)));
  }

  tocol(ast, state) {
    return this.flattenArray(ast, state, "TOCOL", tocolFormulaMatrix);
  }

  torow(ast, state) {
    return this.flattenArray(ast, state, "TOROW", torowFormulaMatrix);
  }

  wraprows(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WRAPROWS"), (vector, wrapCount, padWith) =>
      SimpleRangeValue.onlyValues(wrapRowsFormulaMatrix(webSheetFormulaFlattenValues(vector).map(webSheetFormulaRawValue), wrapCount, padWith)),
    );
  }

  wrapcols(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WRAPCOLS"), (vector, wrapCount, padWith) =>
      SimpleRangeValue.onlyValues(wrapColsFormulaMatrix(webSheetFormulaFlattenValues(vector).map(webSheetFormulaRawValue), wrapCount, padWith)),
    );
  }

  expand(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EXPAND"), (array, rows, columns, padWith) =>
      SimpleRangeValue.onlyValues(expandFormulaMatrix(webSheetFormulaMatrix(array), rows, columns, padWith)),
    );
  }

  makearray(ast, state) {
    const rows = Math.max(1, Math.trunc(webSheetFormulaLetScalarNumber(webSheetFormulaLetAstValue(ast.args?.[0], state, this, new Map()))));
    const cols = Math.max(1, Math.trunc(webSheetFormulaLetScalarNumber(webSheetFormulaLetAstValue(ast.args?.[1], state, this, new Map()))));
    const lambdaAst = ast.args?.[2];
    const matrix = Array.from({ length: rows }, (_row, rowIndex) =>
      Array.from({ length: cols }, (_col, colIndex) => webSheetFormulaApplyLambda(lambdaAst, [rowIndex + 1, colIndex + 1], state, this)),
    );
    return SimpleRangeValue.onlyValues(matrix);
  }

  byrow(ast, state) {
    const data = webSheetFormulaMatrix(this.evaluateAst(ast.args?.[0], state));
    const lambdaAst = ast.args?.[1];
    return SimpleRangeValue.onlyValues(data.map((row) => [webSheetFormulaApplyLambda(lambdaAst, [SimpleRangeValue.onlyValues([row])], state, this)]));
  }

  bycol(ast, state) {
    const data = webSheetFormulaMatrix(this.evaluateAst(ast.args?.[0], state));
    const width = Math.max(0, ...data.map((row) => row.length));
    const output = Array.from({ length: width }, (_item, colIndex) => {
      const column = data.map((row) => [row[colIndex]]);
      return webSheetFormulaApplyLambda(ast.args?.[1], [SimpleRangeValue.onlyValues(column)], state, this);
    });
    return SimpleRangeValue.onlyValues([output]);
  }

  mapFunction(ast, state) {
    const lambdaAst = ast.args?.[ast.args.length - 1];
    const arrays = (ast.args || []).slice(0, -1).map((arg) => webSheetFormulaMatrix(this.evaluateAst(arg, state)));
    const height = Math.max(0, ...arrays.map((matrix) => matrix.length));
    const width = Math.max(0, ...arrays.flatMap((matrix) => matrix.map((row) => row.length)));
    const output = Array.from({ length: height }, (_row, rowIndex) =>
      Array.from({ length: width }, (_col, colIndex) =>
        webSheetFormulaApplyLambda(lambdaAst, arrays.map((matrix) => matrix[rowIndex]?.[colIndex]), state, this),
      ),
    );
    return SimpleRangeValue.onlyValues(output);
  }

  reduce(ast, state) {
    let accumulator = webSheetFormulaLetAstValue(ast.args?.[0], state, this, new Map());
    const values = webSheetFormulaFlattenValues(this.evaluateAst(ast.args?.[1], state));
    const lambdaAst = ast.args?.[2];
    for (const value of values) {
      accumulator = webSheetFormulaApplyLambda(lambdaAst, [accumulator, value], state, this);
      if (accumulator instanceof CellError) return accumulator;
    }
    return accumulator;
  }

  scan(ast, state) {
    let accumulator = webSheetFormulaLetAstValue(ast.args?.[0], state, this, new Map());
    const data = webSheetFormulaMatrix(this.runFunction([ast.args?.[1]], state, { parameters: [WEBSHEET_FORMULA_RANGE] }, (array) => array));
    const lambdaAst = ast.args?.[2];
    const output = data.map((row) => row.map((value) => {
      accumulator = webSheetFormulaApplyLambda(lambdaAst, [accumulator, value], state, this);
      return accumulator;
    }));
    return SimpleRangeValue.onlyValues(output);
  }

  dynamicArraySize(ast, state) {
    return webSheetFormulaArraySizeFromFirstArg(ast, state, this);
  }

  scanArraySize(ast, state) {
    const size = this.arraySizeForAst(ast.args?.[1], state);
    return size?.isRef ? new ArraySize(Math.max(1, size.width), Math.max(1, size.height)) : size;
  }

  takeArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    const rows = Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[1], base.height));
    const cols = Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[2], base.width));
    return new ArraySize(Math.max(1, Math.min(base.width, Math.abs(cols || base.width))), Math.max(1, Math.min(base.height, Math.abs(rows || base.height))));
  }

  dropArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    const rows = Math.abs(Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[1], 0)));
    const cols = Math.abs(Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[2], 0)));
    return new ArraySize(Math.max(1, base.width - cols), Math.max(1, base.height - rows));
  }

  vstackArraySize(ast, state) {
    const sizes = ast.args.map((arg) => this.arraySizeForAst(arg, state));
    return new ArraySize(Math.max(1, ...sizes.map((size) => size.width)), Math.max(1, sizes.reduce((sum, size) => sum + size.height, 0)));
  }

  hstackArraySize(ast, state) {
    const sizes = ast.args.map((arg) => this.arraySizeForAst(arg, state));
    return new ArraySize(Math.max(1, sizes.reduce((sum, size) => sum + size.width, 0)), Math.max(1, ...sizes.map((size) => size.height)));
  }

  chooserowsArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    return new ArraySize(Math.max(1, base.width), Math.max(1, ast.args.length - 1));
  }

  choosecolsArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    return new ArraySize(Math.max(1, ast.args.length - 1), Math.max(1, base.height));
  }

  tocolArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    return new ArraySize(1, Math.max(1, base.width * base.height));
  }

  torowArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    return new ArraySize(Math.max(1, base.width * base.height), 1);
  }

  wraprowsArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    const width = Math.max(1, Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[1], 1)));
    return new ArraySize(width, Math.max(1, Math.ceil((base.width * base.height) / width)));
  }

  wrapcolsArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    const height = Math.max(1, Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[1], 1)));
    return new ArraySize(Math.max(1, Math.ceil((base.width * base.height) / height)), height);
  }

  expandArraySize(ast, state) {
    const base = this.arraySizeForAst(ast.args?.[0], state);
    const height = Math.max(base.height, Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[1], base.height)));
    const width = Math.max(base.width, Math.trunc(webSheetFormulaAstNumberLiteral(ast.args?.[2], base.width)));
    return new ArraySize(width, height);
  }

  makearrayArraySize(ast) {
    return webSheetFormulaMakeArraySize(ast);
  }

  byrowArraySize(ast, state) {
    return webSheetFormulaByRowArraySize(ast, state, this);
  }

  bycolArraySize(ast, state) {
    return webSheetFormulaByColArraySize(ast, state, this);
  }

  convert(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CONVERT"), (number, fromUnit, toUnit) => {
      const fromKey = webSheetFormulaConvertUnitKey(fromUnit);
      const toKey = webSheetFormulaConvertUnitKey(toUnit);
      const temperature = webSheetFormulaConvertTemperature(number, fromKey, toKey);
      if (temperature != null) return temperature;
      const from = WEBSHEET_CONVERT_UNITS.get(fromKey);
      const to = WEBSHEET_CONVERT_UNITS.get(toKey);
      if (!from || !to || from[0] !== to[0]) return webSheetFormulaError(ErrorType.NA);
      return (number * from[1]) / to[1];
    });
  }

  networkdays(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NETWORKDAYS"), (startDate, endDate, holidays) =>
      webSheetFormulaNetworkDays(startDate, endDate, undefined, holidays),
    );
  }

  networkdaysIntl(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NETWORKDAYS.INTL"), (startDate, endDate, weekend, holidays) =>
      webSheetFormulaNetworkDays(startDate, endDate, weekend, holidays),
    );
  }

  workday(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WORKDAY"), (startDate, days, holidays) =>
      webSheetFormulaWorkday(startDate, days, undefined, holidays),
    );
  }

  workdayIntl(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WORKDAY.INTL"), (startDate, days, weekend, holidays) =>
      webSheetFormulaWorkday(startDate, days, weekend, holidays),
    );
  }

  datevalue(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DATEVALUE"), (dateText) => webSheetFormulaDateValue(dateText));
  }

  timevalue(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TIMEVALUE"), (timeText) => webSheetFormulaTimeValue(timeText));
  }

  hour(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("HOUR"), (serialNumber) => webSheetFormulaTimeUnit(serialNumber, "hour"));
  }

  minute(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MINUTE"), (serialNumber) => webSheetFormulaTimeUnit(serialNumber, "minute"));
  }

  second(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SECOND"), (serialNumber) => webSheetFormulaTimeUnit(serialNumber, "second"));
  }

  weekday(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WEEKDAY"), (serialNumber, returnType) =>
      webSheetFormulaWeekdayValue(serialNumber, returnType),
    );
  }

  weeknum(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("WEEKNUM"), (serialNumber, returnType) =>
      webSheetFormulaWeeknumValue(serialNumber, returnType),
    );
  }

  isoweeknum(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISOWEEKNUM"), (serialNumber) =>
      webSheetFormulaIsoWeeknumValue(serialNumber),
    );
  }

  edate(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EDATE"), (startDate, months) =>
      webSheetFormulaAddMonths(startDate, months, false),
    );
  }

  eomonth(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EOMONTH"), (startDate, months) =>
      webSheetFormulaAddMonths(startDate, months, true),
    );
  }

  days(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DAYS"), (endDate, startDate) => {
      const start = webSheetFormulaDateSerial(startDate);
      const end = webSheetFormulaDateSerial(endDate);
      if (start instanceof CellError) return start;
      if (end instanceof CellError) return end;
      return end - start;
    });
  }

  days360(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DAYS360"), (startDate, endDate, method) =>
      webSheetFormulaDays360(startDate, endDate, method),
    );
  }

  yearfrac(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("YEARFRAC"), (startDate, endDate, basis) => {
      const mode = Math.trunc(Number(basis) || 0);
      return mode < 0 || mode > 4 ? webSheetFormulaError(ErrorType.NUM) : webSheetFormulaYearFrac(startDate, endDate, mode);
    });
  }

  datedif(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DATEDIF"), (startDate, endDate, unit) => {
      const start = webSheetFormulaDateParts(startDate);
      const end = webSheetFormulaDateParts(endDate);
      if (start instanceof CellError) return start;
      if (end instanceof CellError) return end;
      const value = excelDatedif(start, end, String(unit || "").toUpperCase());
      return value == null ? webSheetFormulaError(ErrorType.NUM) : value;
    });
  }

  ceilingMath(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CEILING.MATH"), (number, significance, mode) =>
      webSheetFormulaCeilingMath(number, significance, mode),
    );
  }

  floorMath(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FLOOR.MATH"), (number, significance, mode) =>
      webSheetFormulaFloorMath(number, significance, mode),
    );
  }

  mround(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MROUND"), (number, multiple) =>
      webSheetFormulaMround(number, multiple),
    );
  }

  ceilingPrecise(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CEILING.PRECISE"), (number, significance) =>
      webSheetFormulaCeilingPrecise(number, significance),
    );
  }

  floorPrecise(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FLOOR.PRECISE"), (number, significance) =>
      webSheetFormulaFloorPrecise(number, significance),
    );
  }

  quotient(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("QUOTIENT"), (numerator, denominator) => {
      const left = Number(numerator);
      const right = Number(denominator);
      if (!Number.isFinite(left) || !Number.isFinite(right)) return webSheetFormulaError(ErrorType.VALUE);
      return right === 0 ? webSheetFormulaError(ErrorType.DIV_BY_ZERO) : Math.trunc(left / right);
    });
  }

  sign(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SIGN"), (number) => Math.sign(Number(number)) || 0);
  }

  pmt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PMT"), (rate, nper, pv, fv, type) =>
      webSheetFormulaPayment(rate, nper, pv, fv, type),
    );
  }

  pv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PV"), (rate, nper, pmt, fv, type) =>
      webSheetFormulaPresentValue(rate, nper, pmt, fv, type),
    );
  }

  fv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FV"), (rate, nper, pmt, pv, type) =>
      webSheetFormulaFutureValue(rate, nper, pmt, pv, type),
    );
  }

  nper(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NPER"), (rate, pmt, pv, fv, type) =>
      webSheetFormulaNper(rate, pmt, pv, fv, type),
    );
  }

  rate(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("RATE"), (nper, pmt, pv, fv, type, guess) =>
      webSheetFormulaRate(nper, pmt, pv, fv, type, guess),
    );
  }

  npv(ast, state) {
    return this.statistic(ast, state, "NPV", (rate, ...values) => webSheetFormulaNpv(rate, values), 1);
  }

  fvSchedule(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("FVSCHEDULE"), (principal, schedule) =>
      webSheetFormulaFvSchedule(principal, schedule),
    );
  }

  xnpv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("XNPV"), (rate, values, dates) =>
      webSheetFormulaXnpv(rate, values, dates),
    );
  }

  xirr(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("XIRR"), (values, dates, guess) =>
      webSheetFormulaXirr(values, dates, guess),
    );
  }

  irr(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IRR"), (values, guess) => webSheetFormulaIrr(values, guess));
  }

  mirr(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MIRR"), (values, financeRate, reinvestRate) =>
      webSheetFormulaMirr(values, financeRate, reinvestRate),
    );
  }

  db(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DB"), (cost, salvage, life, period, month) =>
      webSheetFormulaDb(cost, salvage, life, period, month),
    );
  }

  ddb(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DDB"), (cost, salvage, life, period, factor) =>
      webSheetFormulaDdb(cost, salvage, life, period, factor),
    );
  }

  vdb(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("VDB"), (cost, salvage, life, startPeriod, endPeriod, factor, noSwitch) =>
      webSheetFormulaVdb(cost, salvage, life, startPeriod, endPeriod, factor, noSwitch),
    );
  }

  amorlinc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("AMORLINC"), (cost, datePurchased, firstPeriod, salvage, period, rate, basis) =>
      webSheetFormulaAmorLinc(cost, datePurchased, firstPeriod, salvage, period, rate, basis),
    );
  }

  amordegrc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("AMORDEGRC"), (cost, datePurchased, firstPeriod, salvage, period, rate, basis) =>
      webSheetFormulaAmorDegrc(cost, datePurchased, firstPeriod, salvage, period, rate, basis),
    );
  }

  sln(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SLN"), (cost, salvage, life) =>
      webSheetFormulaSln(cost, salvage, life),
    );
  }

  syd(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("SYD"), (cost, salvage, life, per) =>
      webSheetFormulaSyd(cost, salvage, life, per),
    );
  }

  dollarde(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DOLLARDE"), (fractionalDollar, fraction) =>
      webSheetFormulaDollarDe(fractionalDollar, fraction),
    );
  }

  dollarfr(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DOLLARFR"), (decimalDollar, fraction) =>
      webSheetFormulaDollarFr(decimalDollar, fraction),
    );
  }

  rri(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("RRI"), (nper, pv, fv) =>
      webSheetFormulaRri(nper, pv, fv),
    );
  }

  pduration(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PDURATION"), (rate, pv, fv) =>
      webSheetFormulaPduration(rate, pv, fv),
    );
  }

  ispmt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ISPMT"), (rate, per, nper, pv) =>
      webSheetFormulaIspmt(rate, per, nper, pv),
    );
  }

  tbillEq(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TBILLEQ"), (settlement, maturity, discount) =>
      webSheetFormulaTbillEq(settlement, maturity, discount),
    );
  }

  tbillPrice(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TBILLPRICE"), (settlement, maturity, discount) =>
      webSheetFormulaTbillPrice(settlement, maturity, discount),
    );
  }

  tbillYield(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("TBILLYIELD"), (settlement, maturity, price) =>
      webSheetFormulaTbillYield(settlement, maturity, price),
    );
  }

  disc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DISC"), (settlement, maturity, pr, redemption, basis) =>
      webSheetFormulaDisc(settlement, maturity, pr, redemption, basis),
    );
  }

  priceDisc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PRICEDISC"), (settlement, maturity, discount, redemption, basis) =>
      webSheetFormulaPriceDisc(settlement, maturity, discount, redemption, basis),
    );
  }

  yieldDisc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("YIELDDISC"), (settlement, maturity, pr, redemption, basis) =>
      webSheetFormulaYieldDisc(settlement, maturity, pr, redemption, basis),
    );
  }

  intrate(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("INTRATE"), (settlement, maturity, investment, redemption, basis) =>
      webSheetFormulaIntrate(settlement, maturity, investment, redemption, basis),
    );
  }

  received(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("RECEIVED"), (settlement, maturity, investment, discount, basis) =>
      webSheetFormulaReceived(settlement, maturity, investment, discount, basis),
    );
  }

  accrint(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ACCRINT"), (issue, firstInterest, settlement, rate, par, frequency, basis, calcMethod) =>
      webSheetFormulaAccrint(issue, firstInterest, settlement, rate, par, frequency, basis, calcMethod),
    );
  }

  accrintM(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ACCRINTM"), (issue, settlement, rate, par, basis) =>
      webSheetFormulaAccrintM(issue, settlement, rate, par, basis),
    );
  }

  priceMat(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PRICEMAT"), (settlement, maturity, issue, rate, yld, basis) =>
      webSheetFormulaPriceMat(settlement, maturity, issue, rate, yld, basis),
    );
  }

  yieldMat(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("YIELDMAT"), (settlement, maturity, issue, rate, pr, basis) =>
      webSheetFormulaYieldMat(settlement, maturity, issue, rate, pr, basis),
    );
  }

  coupDayBs(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUPDAYBS"), (settlement, maturity, frequency, basis) =>
      webSheetFormulaCoupDayBs(settlement, maturity, frequency, basis),
    );
  }

  coupDays(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUPDAYS"), (settlement, maturity, frequency, basis) =>
      webSheetFormulaCoupDays(settlement, maturity, frequency, basis),
    );
  }

  coupDaysNc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUPDAYSNC"), (settlement, maturity, frequency, basis) =>
      webSheetFormulaCoupDaysNc(settlement, maturity, frequency, basis),
    );
  }

  coupNcd(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUPNCD"), (settlement, maturity, frequency, basis) =>
      webSheetFormulaCoupNcd(settlement, maturity, frequency, basis),
    );
  }

  coupPcd(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUPPCD"), (settlement, maturity, frequency, basis) =>
      webSheetFormulaCoupPcd(settlement, maturity, frequency, basis),
    );
  }

  coupNum(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COUPNUM"), (settlement, maturity, frequency, basis) =>
      webSheetFormulaCoupNum(settlement, maturity, frequency, basis),
    );
  }

  price(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PRICE"), (settlement, maturity, rate, yld, redemption, frequency, basis) =>
      webSheetFormulaSecurityPrice(settlement, maturity, rate, yld, redemption, frequency, basis),
    );
  }

  yieldSecurity(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("YIELD"), (settlement, maturity, rate, pr, redemption, frequency, basis) =>
      webSheetFormulaSecurityYield(settlement, maturity, rate, pr, redemption, frequency, basis),
    );
  }

  duration(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DURATION"), (settlement, maturity, coupon, yld, frequency, basis) =>
      webSheetFormulaSecurityDuration(settlement, maturity, coupon, yld, frequency, basis, false),
    );
  }

  mduration(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("MDURATION"), (settlement, maturity, coupon, yld, frequency, basis) =>
      webSheetFormulaSecurityDuration(settlement, maturity, coupon, yld, frequency, basis, true),
    );
  }

  ipmt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IPMT"), (rate, per, nper, pv, fv, type) =>
      webSheetFormulaIpmt(rate, per, nper, pv, fv, type),
    );
  }

  ppmt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("PPMT"), (rate, per, nper, pv, fv, type) =>
      webSheetFormulaPpmt(rate, per, nper, pv, fv, type),
    );
  }

  cumipmt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CUMIPMT"), (rate, nper, pv, start, end, type) =>
      webSheetFormulaCumulativePayment(rate, nper, pv, start, end, type, false),
    );
  }

  cumprinc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("CUMPRINC"), (rate, nper, pv, start, end, type) =>
      webSheetFormulaCumulativePayment(rate, nper, pv, start, end, type, true),
    );
  }

  effect(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("EFFECT"), (nominalRate, npery) => {
      const rate = Number(nominalRate);
      const periods = Math.trunc(Number(npery));
      return Number.isFinite(rate) && periods >= 1 ? ((1 + rate / periods) ** periods) - 1 : webSheetFormulaError(ErrorType.NUM);
    });
  }

  nominal(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("NOMINAL"), (effectRate, npery) => {
      const rate = Number(effectRate);
      const periods = Math.trunc(Number(npery));
      return Number.isFinite(rate) && rate > -1 && periods >= 1 ? periods * (((1 + rate) ** (1 / periods)) - 1) : webSheetFormulaError(ErrorType.NUM);
    });
  }

  roman(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ROMAN"), (number, form) => {
      const mode = Math.trunc(Number(form || 0));
      return mode < 0 || mode > 4 ? webSheetFormulaError(ErrorType.VALUE) : webSheetFormulaRoman(number);
    });
  }

  arabic(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("ARABIC"), (text) => webSheetFormulaArabic(text));
  }

  baseFunction(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BASE"), (number, radix, minLength) =>
      webSheetFormulaBase(number, radix, minLength),
    );
  }

  decimal(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DECIMAL"), (text, radix) => webSheetFormulaDecimal(text, radix));
  }

  dec2bin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DEC2BIN"), (number, places) => webSheetFormulaDecimalToSignedBase(number, 2, places));
  }

  dec2oct(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DEC2OCT"), (number, places) => webSheetFormulaDecimalToSignedBase(number, 8, places));
  }

  dec2hex(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DEC2HEX"), (number, places) => webSheetFormulaDecimalToSignedBase(number, 16, places));
  }

  bin2dec(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BIN2DEC"), (number) => webSheetFormulaConvertBase(number, 2, 10));
  }

  bin2oct(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BIN2OCT"), (number, places) => webSheetFormulaConvertBase(number, 2, 8, places));
  }

  bin2hex(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BIN2HEX"), (number, places) => webSheetFormulaConvertBase(number, 2, 16, places));
  }

  oct2bin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("OCT2BIN"), (number, places) => webSheetFormulaConvertBase(number, 8, 2, places));
  }

  oct2dec(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("OCT2DEC"), (number) => webSheetFormulaConvertBase(number, 8, 10));
  }

  oct2hex(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("OCT2HEX"), (number, places) => webSheetFormulaConvertBase(number, 8, 16, places));
  }

  hex2bin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("HEX2BIN"), (number, places) => webSheetFormulaConvertBase(number, 16, 2, places));
  }

  hex2oct(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("HEX2OCT"), (number, places) => webSheetFormulaConvertBase(number, 16, 8, places));
  }

  hex2dec(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("HEX2DEC"), (number) => webSheetFormulaConvertBase(number, 16, 10));
  }

  bitand(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BITAND"), (number1, number2) =>
      webSheetFormulaBitwise(number1, number2, (left, right) => left & right),
    );
  }

  bitor(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BITOR"), (number1, number2) =>
      webSheetFormulaBitwise(number1, number2, (left, right) => left | right),
    );
  }

  bitxor(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BITXOR"), (number1, number2) =>
      webSheetFormulaBitwise(number1, number2, (left, right) => left ^ right),
    );
  }

  bitlshift(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BITLSHIFT"), (number, shiftAmount) =>
      webSheetFormulaBitShift(number, shiftAmount, 1),
    );
  }

  bitrshift(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BITRSHIFT"), (number, shiftAmount) =>
      webSheetFormulaBitShift(number, shiftAmount, -1),
    );
  }

  delta(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("DELTA"), (number1, number2) => (number1 === number2 ? 1 : 0));
  }

  gestep(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("GESTEP"), (number, step) => (number >= step ? 1 : 0));
  }

  unichar(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("UNICHAR"), (number) => {
      const codePoint = Math.trunc(Number(number));
      try {
        return codePoint > 0 ? String.fromCodePoint(codePoint) : webSheetFormulaError(ErrorType.VALUE);
      } catch {
        return webSheetFormulaError(ErrorType.VALUE);
      }
    });
  }

  unicode(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("UNICODE"), (text) => {
      const value = String(text ?? "");
      return value ? value.codePointAt(0) : webSheetFormulaError(ErrorType.VALUE);
    });
  }

  complexFunction(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("COMPLEX"), (realNum, iNum, suffix) =>
      webSheetFormulaComplexText(realNum, iNum, suffix),
    );
  }

  imabs(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMABS"), (value) => webSheetFormulaImabs(value));
  }

  imreal(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMREAL"), (value) => {
      const complex = webSheetFormulaComplex(value);
      return complex instanceof CellError ? complex : complex.real;
    });
  }

  imaginary(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMAGINARY"), (value) => {
      const complex = webSheetFormulaComplex(value);
      return complex instanceof CellError ? complex : complex.imag;
    });
  }

  imsum(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMSUM"), (...values) => webSheetFormulaImsum(values));
  }

  improduct(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMPRODUCT"), (...values) => webSheetFormulaImproduct(values));
  }

  imsub(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMSUB"), (left, right) => {
      const a = webSheetFormulaComplex(left);
      const b = webSheetFormulaComplex(right);
      if (a instanceof CellError) return a;
      if (b instanceof CellError) return b;
      return webSheetFormulaComplexTextOrError({ real: a.real - b.real, imag: a.imag - b.imag });
    });
  }

  imdiv(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMDIV"), (left, right) => {
      const a = webSheetFormulaComplex(left);
      const b = webSheetFormulaComplex(right);
      if (a instanceof CellError) return a;
      if (b instanceof CellError) return b;
      const denominator = b.real ** 2 + b.imag ** 2;
      if (!denominator) return webSheetFormulaError(ErrorType.NUM);
      return dataAnalysisComplexText((a.real * b.real + a.imag * b.imag) / denominator, (a.imag * b.real - a.real * b.imag) / denominator);
    });
  }

  imconjugate(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMCONJUGATE"), (value) => {
      const complex = webSheetFormulaComplex(value);
      return complex instanceof CellError ? complex : dataAnalysisComplexText(complex.real, -complex.imag);
    });
  }

  imargument(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMARGUMENT"), (value) => {
      const complex = webSheetFormulaComplex(value);
      if (complex instanceof CellError) return complex;
      return complex.real === 0 && complex.imag === 0 ? webSheetFormulaError(ErrorType.DIV_BY_ZERO) : Math.atan2(complex.imag, complex.real);
    });
  }

  imexp(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMEXP"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => {
        const magnitude = Math.exp(real);
        return { real: magnitude * Math.cos(imag), imag: magnitude * Math.sin(imag) };
      }),
    );
  }

  imln(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMLN"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => {
        const magnitude = Math.hypot(real, imag);
        return magnitude ? { real: Math.log(magnitude), imag: Math.atan2(imag, real) } : webSheetFormulaError(ErrorType.NUM);
      }),
    );
  }

  imlog10(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMLOG10"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => {
        const magnitude = Math.hypot(real, imag);
        return magnitude ? { real: Math.log10(magnitude), imag: Math.atan2(imag, real) / Math.LN10 } : webSheetFormulaError(ErrorType.NUM);
      }),
    );
  }

  imlog2(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMLOG2"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => {
        const magnitude = Math.hypot(real, imag);
        return magnitude ? { real: Math.log2(magnitude), imag: Math.atan2(imag, real) / Math.LN2 } : webSheetFormulaError(ErrorType.NUM);
      }),
    );
  }

  impowerFunction(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMPOWER"), (value, number) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => {
        const exponent = Number(number);
        const magnitude = Math.hypot(real, imag);
        if (!Number.isFinite(exponent) || magnitude === 0) return webSheetFormulaError(ErrorType.NUM);
        const powered = magnitude ** exponent;
        const angle = Math.atan2(imag, real) * exponent;
        return { real: powered * Math.cos(angle), imag: powered * Math.sin(angle) };
      }),
    );
  }

  imsqrt(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMSQRT"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => {
        const magnitude = Math.hypot(real, imag);
        const angle = Math.atan2(imag, real) / 2;
        return { real: Math.sqrt(magnitude) * Math.cos(angle), imag: Math.sqrt(magnitude) * Math.sin(angle) };
      }),
    );
  }

  imsin(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMSIN"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => ({ real: Math.sin(real) * Math.cosh(imag), imag: Math.cos(real) * Math.sinh(imag) })),
    );
  }

  imcos(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMCOS"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => ({ real: Math.cos(real) * Math.cosh(imag), imag: -Math.sin(real) * Math.sinh(imag) })),
    );
  }

  imtan(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMTAN"), (value) => {
      const sin = webSheetFormulaComplex(value);
      if (sin instanceof CellError) return sin;
      const numerator = { real: Math.sin(sin.real) * Math.cosh(sin.imag), imag: Math.cos(sin.real) * Math.sinh(sin.imag) };
      const denominator = { real: Math.cos(sin.real) * Math.cosh(sin.imag), imag: -Math.sin(sin.real) * Math.sinh(sin.imag) };
      const result = webSheetFormulaComplexDivideValues(numerator, denominator);
      return webSheetFormulaComplexTextOrError(result);
    });
  }

  imsec(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMSEC"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) =>
        webSheetFormulaComplexDivideValues({ real: 1, imag: 0 }, { real: Math.cos(real) * Math.cosh(imag), imag: -Math.sin(real) * Math.sinh(imag) })),
    );
  }

  imcsc(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMCSC"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) =>
        webSheetFormulaComplexDivideValues({ real: 1, imag: 0 }, { real: Math.sin(real) * Math.cosh(imag), imag: Math.cos(real) * Math.sinh(imag) })),
    );
  }

  imcot(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMCOT"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => {
        const sin = { real: Math.sin(real) * Math.cosh(imag), imag: Math.cos(real) * Math.sinh(imag) };
        const cos = { real: Math.cos(real) * Math.cosh(imag), imag: -Math.sin(real) * Math.sinh(imag) };
        return webSheetFormulaComplexDivideValues(cos, sin);
      }),
    );
  }

  imsinh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMSINH"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => ({ real: Math.sinh(real) * Math.cos(imag), imag: Math.cosh(real) * Math.sin(imag) })),
    );
  }

  imcosh(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMCOSH"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) => ({ real: Math.cosh(real) * Math.cos(imag), imag: Math.sinh(real) * Math.sin(imag) })),
    );
  }

  imsech(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMSECH"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) =>
        webSheetFormulaComplexDivideValues({ real: 1, imag: 0 }, { real: Math.cosh(real) * Math.cos(imag), imag: Math.sinh(real) * Math.sin(imag) })),
    );
  }

  imcsch(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("IMCSCH"), (value) =>
      webSheetFormulaComplexUnary(value, ({ real, imag }) =>
        webSheetFormulaComplexDivideValues({ real: 1, imag: 0 }, { real: Math.sinh(real) * Math.cos(imag), imag: Math.cosh(real) * Math.sin(imag) })),
    );
  }

  besseli(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BESSELI"), (x, n) => webSheetFormulaBesselI(x, n));
  }

  besselj(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BESSELJ"), (x, n) => webSheetFormulaBesselJ(x, n));
  }

  besselk(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BESSELK"), (x, n) => webSheetFormulaBesselK(x, n));
  }

  bessely(ast, state) {
    return this.runFunction(ast.args, state, this.metadata("BESSELY"), (x, n) => webSheetFormulaBesselY(x, n));
  }

  database(ast, context) {
    return databaseFunction(this, ast, context);
  }
};
}

export {
  createWebSheetFormulaPluginClass,
};
