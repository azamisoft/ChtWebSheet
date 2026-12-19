import { numericText } from "./numeric-text.js";
import { CellError, ErrorType } from "hyperformula";

// Excel has no subnormal numbers. Apply this to operands before later
// operations can scale an underflowed value back to a nonzero result.
const minimum = 2.2250738585072014e-308;
export const normalizedNumber = (v) => (Math.abs(v) < minimum ? 0 : v);
const raw = (value) => value?.val ?? value;
export function excelPower(base, exponent) {
  const n = raw(base),
    p = raw(exponent);
  if (n === 0 && p === 0) return new CellError(ErrorType.NUM);
  if (n === 0 && p < 0) return new CellError(ErrorType.DIV_BY_ZERO);
  const value = n ** p;
  return Number.isFinite(value) ? normalizedNumber(value) : new CellError(ErrorType.NUM);
}

// Install on this workbook's interpreter only. HF implements ^ separately
// from POWER, so the two entry points have to share the same error rules.
const configured = new WeakSet();
export function configureArithmetic(helper) {
  if (configured.has(helper)) return;
  configured.add(helper);
  helper.pow = excelPower;
  // VALUE, numeric arguments and arithmetic operators enter through this
  // instance. Do not change the type of a cell or of an aggregate range.
  const coerce = helper.coerceToMaybeNumber.bind(helper);
  const mac = helper.config.nullDate.year === 1904;
  helper.coerceToMaybeNumber = (arg) => numericText(arg, mac) ?? coerce(arg);
  for (const name of ["multiply", "divide"]) {
    const original = helper[name];
    helper[name] = (a, b) => {
      const result = original(a, b);
      const value = raw(result);
      return typeof value === "number" && value !== 0 && Math.abs(value) < minimum ? 0 : result;
    };
  }
}

// Scaling by 10^309 to round to 15 digits overflows before an otherwise
// representable small result is returned. Round the mantissa instead.
export function configureRounding(engine) {
  const exporter = engine._exporter;
  const round = exporter.cellValueRounding.bind(exporter);
  exporter.cellValueRounding = (value) =>
    Math.abs(value) < 1e-294 || Math.abs(value) > 1e294
      ? normalizedNumber(Number(value.toPrecision(15)))
      : round(value);
}

export function integerBoundary(n) {
  if (!Number.isFinite(n)) return n;
  const rounded = Number(n.toPrecision(15));
  return Number.isSafeInteger(rounded) ? rounded : n;
}
