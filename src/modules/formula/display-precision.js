// Excel precision-as-displayed is a workbook calculation setting, not
// a change to the user's formula. Apply it before downstream dependencies
// read a numeric result. Do not coerce text, booleans or errors.
function places(section) {
  const fmt = section.replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, "");
  // Calendar serials, elapsed times, fractions, scientific notation and
  // General have no fixed number of decimal places.
  if (/[ymdhsge@/]/i.test(fmt) || !/[0#?]/.test(fmt)) return null;
  const decimals = fmt.match(/\.([0#?]+)/)?.[1]?.length ?? 0;
  const percent = (fmt.match(/%/g) || []).length;
  const thousands = fmt.match(/[0#?](,+)(?![0#?,])/)?.[1]?.length ?? 0;
  return decimals + percent * 2 - thousands * 3;
}

function precisionSections(format) {
  // Quoted or escaped semicolons are literals, not section separators.
  return format
    .replace(/"[^"]*"|\\./g, "")
    .split(";")
    .slice(0, 3);
}

export function roundDisplayed(value, format) {
  if (!Number.isFinite(value) || !format) return value;
  const sections = precisionSections(format);
  const section = sections[value < 0 ? 1 : value === 0 ? 2 : 0] ?? sections[0];
  const digits = places(section);
  if (digits == null) return value;
  const result = roundDecimal(value, digits);
  return Number.isFinite(result) ? result : value;
}

// Shift the decimal exponent, not the binary fraction. A 15-significant-digit
// operand removes arithmetic noise (e.g. 0.29 * 100) at integer boundaries.
// Keep the original cell unchanged if there are no digits to discard.
export function roundDecimal(value, places, mode = "ROUND") {
  if (!Number.isFinite(value) || !Number.isFinite(places) || value === 0) return value;
  const digits = Math.trunc(places);
  const [mantissa, exponent] = Math.abs(value).toExponential(14).split("e");
  const shift = Number(exponent) + digits;
  if (shift >= 15) return value;
  const shifted = shift < -1 ? 0 : Number(mantissa + "e" + shift);
  const whole = mode === "ROUNDUP" ? Math.ceil(shifted || 1)
    : mode === "ROUNDDOWN" ? Math.floor(shifted) : Math.round(shifted);
  return whole === 0 ? 0 : Math.sign(value) * Number(whole + "e" + -digits);
}

export function precisionInput(model, cell, input) {
  if (model?.calcProperties?.fullPrecision !== false || !cell?.numFmt) return input;
  if (typeof input === "number") return roundDisplayed(input, cell.numFmt);
  if (typeof input !== "string" || !input.startsWith("=")) return input;
  if (!precisionSections(cell.numFmt).some((section) => places(section) != null)) return input;
  return "=CWSDISPLAYPRECISION(" + input.slice(1) + ',"' + cell.numFmt.replaceAll('"', '""') + '")';
}
