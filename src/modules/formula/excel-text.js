// Normalize only the narrow kana block. Whole-string NFKC would also change
// circled numbers, Roman numerals and compatibility ideographs in names.
const wide = new Map();
const narrow = new Map();
function pair(half, full) {
  wide.set(half, full);
  narrow.set(full, half);
}
pair(" ", "　");
for (let c = 0x21; c <= 0x7e; c++) pair(String.fromCharCode(c), String.fromCharCode(c + 0xfee0));
for (let c = 0xff61; c <= 0xff9d; c++) {
  const kana = String.fromCharCode(c);
  pair(kana, kana.normalize("NFKC"));
  for (const mark of ["ﾞ", "ﾟ"]) {
    const composed = (kana + mark).normalize("NFKC");
    if (composed.length === 1) pair(kana + mark, composed);
  }
}
pair("ﾞ", "゛");
pair("ﾟ", "゜");
narrow.set("\u3099", "ﾞ");
narrow.set("\u309a", "ﾟ");

export function convertJapaneseWidth(text, toWide) {
  const map = toWide ? wide : narrow;
  const pattern = toWide ? /[\uff61-\uff9d][ﾞﾟ]|[\s\S]/gu : /[\s\S]/gu;
  return text.replace(
    pattern,
    (s) => map.get(s) ?? (s.length === 2 && toWide ? (wide.get(s[0]) ?? s[0]) + (wide.get(s[1]) ?? s[1]) : s),
  );
}

export function phoneticReading(text, runs) {
  let start = 0,
    reading = "";
  for (const run of [...(runs || [])].sort((a, b) => a.start - b.start)) {
    if (!run.text || run.start < start || run.end <= run.start || run.end > text.length) continue;
    reading += text.slice(start, run.start) + run.text;
    start = run.end;
  }
  return reading + text.slice(start);
}

// Japanese DBCS offsets are one-based. When a boundary divides a
// double-byte character, Excel substitutes a space for its remaining byte.
function width(ch) {
  const code = ch.codePointAt(0);
  return code < 128 || (code >= 0xff61 && code <= 0xff9f) ? 1 : 2;
}
export function byteLength(text) {
  let n = 0;
  for (const ch of text) n += width(ch);
  return n;
}
function slice(text, from, until) {
  let start = 0,
    result = "";
  for (const ch of text) {
    const end = start + width(ch);
    if (start >= until) break;
    if (end > from) result += start < from || end > until ? " " : ch;
    start = end;
  }
  return result;
}

export function wildcardPattern(search, escapeOrdinary = false) {
  return wildcardSegments(search, escapeOrdinary).join(".*");
}

export function wildcardSegments(search, escapeOrdinary = false) {
  const segments = [];
  let star = false;
  let source = "";
  for (let i = 0; i < search.length; i++) {
    let ch = search[i];
    if (ch === "*") {
      if (!star) segments.push(source);
      source = "";
      star = true;
      continue;
    }
    star = false;
    if (ch === "?") {
      source += ".";
      continue;
    }
    if (ch === "~" && i + 1 < search.length && (escapeOrdinary || /[~*?]/.test(search[i + 1]))) {
      ch = search[++i];
    }
    source += ch.replace(/[.*+?^$()|[\]\\]/g, "\\$&");
  }
  segments.push(source);
  return segments;
}

export function byteOperation(name, args, invalid, searchPattern) {
  const [a, b, c, d] = args;
  if (name === "LENB") return byteLength(a);
  if (name === "LEFTB") return b < 0 ? invalid : slice(a, 0, b);
  if (name === "RIGHTB") return b < 0 ? invalid : slice(a, Math.max(0, byteLength(a) - b), Infinity);
  if (name === "MIDB" || name === "REPLACEB") {
    if (b < 1 || c < 0) return invalid;
    return name === "MIDB"
      ? slice(a, b - 1, b - 1 + c)
      : slice(a, 0, b - 1) + d + slice(a, b - 1 + c, Infinity);
  }
  if (c < 1 || c > byteLength(b) + 1) return invalid;
  let pos = 0,
    index = 0;
  for (const ch of b) {
    if (pos >= c - 1) break;
    pos += width(ch);
    index += ch.length;
  }
  const tail = b.slice(index);
  const at = name === "FINDB" ? tail.indexOf(a) : searchPattern(wildcardPattern(a), tail);
  return at < 0 || at == null ? invalid : pos + byteLength(tail.slice(0, at)) + 1;
}
