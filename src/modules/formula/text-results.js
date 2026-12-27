import { CellError, ErrorType, SimpleRangeValue } from "hyperformula";
import { errorCode } from "./excel-values.js";

const limit = 32767;
const invalid = () => new CellError(ErrorType.VALUE);
const checked = (text) => (text.length > limit ? invalid() : text);

// Conversions happen on the typed operand. Converting both operands to JS
// strings first would make numeric text indistinguishable from a number.
export function scalarText(value) {
  if (value instanceof CellError) return value;
  if (value == null || typeof value === "symbol") return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  const raw = value.val ?? value;
  if (typeof raw !== "number") return String(raw);
  const rounded = Number(raw.toPrecision(15));
  return String(Number.isFinite(rounded) ? rounded : raw);
}

export function concatenatePair(left, right) {
  const a = scalarText(left);
  if (a instanceof CellError) return a;
  const b = scalarText(right);
  if (b instanceof CellError) return b;
  return a.length + b.length > limit ? invalid() : a + b;
}

const matrix = (value) => (value instanceof SimpleRangeValue ? value.data : [[value]]);

// Delimiters form a repeating row-major sequence. A skipped blank must
// consume neither a slot nor a delimiter. Whole-axis references may have
// many more slots than the engine stores, including gaps between rows.
export function joinText(delimiter, ignoreEmpty, items, dimensions) {
  const separators = [];
  const shape = dimensions(delimiter);
  for (const [r, row] of matrix(delimiter).entries()) {
    for (const [c, value] of row.entries()) {
      const text = scalarText(value);
      if (text instanceof CellError) return text;
      if (text) separators.push({ at: r * shape.width + c, text });
    }
  }
  let slots = 0,
    index = 0,
    offset = 0,
    output = "";
  function append(text, count = 1) {
    if (count <= 0 || (ignoreEmpty && !text)) return;
    const end = slots + count - 1;
    // Walk only nonempty separators. Every iteration consumes at least
    // one character of the output budget, even on a full worksheet axis.
    while (separators.length && offset + separators[index].at < end) {
      const next = separators[index].text;
      if (output.length + next.length > limit) return invalid();
      output += next;
      if (++index === separators.length) {
        index = 0;
        offset += shape.width * shape.height;
      }
    }
    slots += count;
    if (output.length + text.length > limit) return invalid();
    output += text;
  }
  for (const item of items) {
    const rows = matrix(item);
    const { width, height } = dimensions(item);
    for (const row of rows) {
      for (const value of row) {
        const text = scalarText(value);
        if (text instanceof CellError) return text;
        const error = append(text);
        if (error) return error;
      }
      const error = append("", width - row.length);
      if (error) return error;
    }
    const error = append("", width * (height - rows.length));
    if (error) return error;
  }
  return output;
}

export function valueText(value, format) {
  if (format !== 0 && format !== 1) return invalid();
  if (value instanceof CellError) return errorCode(value) ?? "#VALUE!";
  if (format && typeof value === "string") return checked('"' + value.replaceAll('"', '""') + '"');
  return checked(scalarText(value));
}

export function arrayText(value, format, dimensions) {
  if (format !== 0 && format !== 1) return invalid();
  const { width, height } = dimensions(value);
  // Even all-empty inputs require a separator between adjacent cells.
  if ((width * height - 1) * (format ? 1 : 2) + 2 * format > limit) return invalid();
  const rows = matrix(value);
  let output = format ? "{" : "";
  for (let r = 0; r < height; r++) {
    for (let c = 0; c < width; c++) {
      const text = valueText(rows[r]?.[c], format);
      if (text instanceof CellError) return text;
      const between = !r && !c ? "" : format ? (c ? "," : ";") : ", ";
      if (output.length + between.length + text.length + format > limit) return invalid();
      output += between + text;
    }
  }
  return output + (format ? "}" : "");
}

export function repeatText(text, times) {
  if (!Number.isFinite(times) || times < 0) return invalid();
  const count = Math.trunc(times);
  if (!text) return "";
  return count * text.length > limit ? invalid() : text.repeat(count);
}

export function replaceText(source, position, count, text) {
  const start = Math.trunc(position) - 1;
  if (start < 0 || count < 0) return invalid();
  return checked(source.slice(0, start) + text + source.slice(start + Math.trunc(count)));
}

// Literal matching also keeps "$&", "$1" and other JS replacement tokens
// intact. Stop before a large expansion can allocate an oversized result.
export function substituteText(source, search, replacement, occurrence) {
  const target = occurrence == null ? 0 : Math.trunc(occurrence);
  if (occurrence != null && target < 1) return invalid();
  if (!search) return source;
  let output = "",
    from = 0,
    count = 0;
  for (let i = source.indexOf(search); i >= 0; i = source.indexOf(search, i + search.length)) {
    if (target && ++count !== target) continue;
    if (output.length + i - from + replacement.length > limit) return invalid();
    output += source.slice(from, i) + replacement;
    from = i + search.length;
    if (target) break;
  }
  return checked(output + source.slice(from));
}
