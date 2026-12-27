// Mask table fields and literal strings without shifting token offsets.
// Preserve sheet tokens (including doubled apostrophes) and the final
// bracket of an external workbook qualifier so it cannot become local.
export function referenceContext(source) {
  if (!source.includes("[") && !source.includes('"')) return source;
  let result = "",
    depth = 0,
    quote = "";
  for (let i = 0; i < source.length; i++) {
    const c = source[i];
    if (depth) {
      if (c === "'" && /[[\]'#@]/.test(source[i + 1])) {
        result += "??";
        i++;
        continue;
      }
      if (c === "[") depth++;
      if (c === "]") depth--;
      result += depth ? "?" : "]";
    } else if (quote) {
      result += quote === '"' ? "?" : c;
      if (c === quote) {
        if (source[i + 1] === c) {
          result += quote === '"' ? "?" : c;
          i++;
        } else quote = "";
      }
    } else {
      if (c === "[") depth++;
      if (c === '"' || c === "'") quote = c;
      result += depth || quote === '"' ? "?" : c;
    }
  }
  return result;
}
