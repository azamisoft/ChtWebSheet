import { calendarLiteral, parseDuration } from "./calendar.js";

// Parse a complete scalar. Currency markers belong at an edge, never
// between digits. Only NUMBERVALUE explicitly supplies its own separators.
const decimalLiteral = /^(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
const currencyMark = /[¥￥$€£]/u;

function finite(text, sign, percents) {
  if (!decimalLiteral.test(text)) return null;
  const n = (sign * Number(text)) / 100 ** percents;
  return Number.isFinite(n) ? n : null;
}

export function parseAmount(input) {
  if (typeof input !== "string" && typeof input !== "number") return null;
  let text = String(input).trim();
  if (!text || /[\r\n]/.test(text)) return null;
  let sign = 1;
  let signed = false;
  if (text.startsWith("(") && text.endsWith(")")) {
    signed = true;
    sign = -1;
    text = text.slice(1, -1).trim();
  }
  const takeSign = () => {
    if (!signed && /^[+−-]/.test(text)) {
      signed = true;
      sign = text[0] === "+" ? 1 : -1;
      text = text.slice(1).trimStart();
    }
  };
  takeSign();
  let currency = "";
  if (text && currencyMark.test(text[0])) {
    currency = text[0];
    text = text.slice(1).trimStart();
    takeSign();
  } else if (text && currencyMark.test(text.at(-1))) {
    currency = text.at(-1);
    text = text.slice(0, -1).trimEnd();
  }
  if (currency === "￥") currency = "¥";
  if (currency && !signed && text.endsWith("-")) {
    sign = -1;
    text = text.slice(0, -1).trimEnd();
  }
  const percent = text.endsWith("%");
  if (percent) {
    if (currency) return null;
    text = text.slice(0, -1).trimEnd();
  }
  const usedGrouping = text.includes(",");
  if (usedGrouping && !/^\d{1,3}(?:,\d{3})+(?:\.\d*)?(?:e[+-]?\d+)?$/i.test(text)) return null;
  const number = finite(text.replaceAll(",", ""), sign, percent ? 1 : 0);
  return number === null ? null : { number, currency, percent, usedGrouping };
}

// NUMBERVALUE ignores spaces and grouping in the integral part, and
// permits repeated percent suffixes. VALUE and cell input are stricter.
export function separatedNumber(input, decimalSeparator, groupSeparator) {
  let text = String(input ?? "").replace(/\s+/gu, "");
  if (!text) return 0;
  const decimal = String(decimalSeparator || ".")[0];
  const group = String(groupSeparator || ",")[0];
  const suffix = text.match(/%+$/)?.[0] || "";
  if (suffix) text = text.slice(0, -suffix.length);
  const sign = /^[−-]/.test(text) ? -1 : 1;
  text = text.replace(/^[+−-]/, "");
  const parts = text.split(decimal);
  if (parts.length > 2 || parts[1]?.includes(group)) return null;
  if (decimal !== group) parts[0] = parts[0].replaceAll(group, "");
  if (decimal !== "." && parts.some((s) => s.includes("."))) return null;
  return finite(parts.join("."), sign, suffix.length);
}

// Infer display precision from the typed mantissa. Exponents move the
// decimal point, while parentheses and trailing zeros retain their meaning.
export function enteredPercentFormat(text) {
  const match = /(?:\.(\d*))?(?:e([+-]?\d+))?\s*%\s*\)?$/i.exec(text);
  if (!match) return;
  const places = Math.min(15, Math.max(0, (match[1]?.length || 0) - Number(match[2] || 0)));
  return places ? "0." + "0".repeat(places) + "%" : "0%";
}

// Only text entered into the editor takes the percentage shortcut. The
// workbook, formulas, and native clipboard already use fractional units.
export function enteredAmount(amount, format) {
  const { number, currency, percent } = amount;
  if (currency || percent || Math.abs(number) < 1 || !format?.includes("%")) return number;
  const sections = format.replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, "").split(";");
  const active = number < 0 && sections.length > 1 ? sections[1] : sections[0];
  return active.includes("%") ? number / 100 : number;
}

// Preserve typed text in the model. Only numeric operators and functions
// request this conversion. A null result leaves native coercion in charge.
export function numericText(input, mac, locale = globalThis.navigator?.language) {
  if (typeof input !== "string" || !/\d/.test(input)) return null;
  const text = input.trim();
  const amount = parseAmount(text);
  if (amount) return amount.number;
  if (!/[:/年.-]/u.test(text)) return null;
  return calendarLiteral(text, mac, locale)?.serial ?? parseDuration(text);
}
