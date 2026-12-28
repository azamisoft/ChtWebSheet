import { textCanvas } from "./text-wrap.js";
// Only the painted/printed string is width-dependent. Keep the value used
// by editing, clipboard, auto-fit, formula evaluation and XLSX untouched.
const formats = new Map();
function format(digits, scientific) {
  const key = scientific ? -digits : digits;
  if (!formats.has(key)) {
    formats.set(
      key,
      new Intl.NumberFormat(undefined, {
        useGrouping: false,
        notation: scientific ? "scientific" : "standard",
        maximumSignificantDigits: digits,
      }),
    );
  }
  return formats.get(key);
}

function exponential(value, digits) {
  const parts = format(digits, true).formatToParts(value);
  const separator = parts.findIndex((p) => p.type === "exponentSeparator");
  const mantissa = parts
    .slice(0, separator)
    .map((p) => p.value)
    .join("");
  const sign = parts.some((p) => p.type === "exponentMinusSign") ? "-" : "+";
  return mantissa + "E" + sign + parts.at(-1).value.padStart(2, "0");
}

// Reducing significant digits below the number of integer positions can
// silently change the order of magnitude. Switch to an explicit exponent.
export function fitGeneralNumber(text, value, width, measure) {
  if (!Number.isFinite(value) || measure(text) <= width) return text;
  const integerDigits = Math.abs(value) < 1 ? 1 : Math.floor(Math.log10(Math.abs(value))) + 1;
  for (const scientific of [false, true]) {
    let low = scientific ? 1 : integerDigits;
    let high = 15;
    let best = "";
    while (low <= high) {
      const digits = (low + high) >> 1;
      const candidate = scientific ? exponential(value, digits) : format(digits, false).format(value);
      if (measure(candidate) <= width) {
        best = candidate;
        low = digits + 1;
      } else high = digits - 1;
    }
    if (best) return best;
  }
  return "#".repeat(Math.max(1, Math.floor(width / Math.max(1, measure("#")))));
}

let printContext;
export function measuredNumber(context, font, text, number, width) {
  if (!Number.isFinite(number)) return text;
  if (!context) {
    context = printContext ??= textCanvas().getContext("2d");
    if (context.canvas) textCanvas(context.canvas);
  }
  context.save();
  try {
    context.font = font;
    return fitGeneralNumber(text, number, width, (s) => context.measureText(s).width);
  } finally {
    context.restore();
  }
}
