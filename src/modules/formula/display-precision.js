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
  if (digits == null || digits > 15) return value;
  // Shift decimal exponents instead of multiplying binary fractions (1.005).
  const [mantissa, exponent = 0] = String(Math.abs(value)).split("e");
  const shifted = Number(mantissa + "e" + (+exponent + digits));
  if (!Number.isFinite(shifted) || shifted >= 1e16) return value;
  return Math.sign(value) * Number(Math.round(shifted) + "e" + -digits);
}

export function precisionInput(model, cell, input) {
  if (model?.calcProperties?.fullPrecision !== false || !cell?.numFmt) return input;
  if (typeof input === "number") return roundDisplayed(input, cell.numFmt);
  if (typeof input !== "string" || !input.startsWith("=")) return input;
  if (!precisionSections(cell.numFmt).some((section) => places(section) != null)) return input;
  return "=CWSDISPLAYPRECISION(" + input.slice(1) + ',"' + cell.numFmt.replaceAll('"', '""') + '")';
}
