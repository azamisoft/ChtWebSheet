import { createPCRE2, FLAGS } from "pcre2-wasm";

let engine;
// Compiled from the embedded WASM bytes, including in an offline HTML workbook.
// If an environment disables WASM, keep other workbook functions available.
export const regexReady = createPCRE2().then(
  (instance) => {
    engine = instance;
  },
  () => {
    engine = null;
  },
);
const limits = { matchLimit: 100000, depthLimit: 500 };
export function wildcardSearch(pattern, subject) {
  if (!engine) return -1;
  try {
    return engine.match(pattern, subject, FLAGS.UTF | FLAGS.CASELESS | FLAGS.DOTALL, limits)?.index ?? -1;
  } catch {
    return -1;
  }
}

function expansion(replacement, match) {
  return replacement.replace(/\$(\$|\d{1,2}|\{\d{1,2}\})/g, (_, ref) => {
    if (ref === "$") return "$";
    const n = Number(ref.replace(/[{}]/g, ""));
    return n === 0 ? match.match : (match.groups[n - 1] ?? "");
  });
}
function replace(regex, text, replacement, occurrence, invalid) {
  let wanted = occurrence;
  if (wanted < 0) {
    wanted = regex.count(text, limits) + wanted + 1;
    if (wanted < 1) return text;
  }
  let out = "",
    end = 0,
    i = 0;
  for (const match of regex.matchAllIterator(text, limits)) {
    if (wanted && ++i !== wanted) continue;
    out += text.slice(end, match.index) + expansion(replacement, match);
    if (out.length > 32767) return invalid;
    end = match.index + match.match.length;
    if (wanted) break;
  }
  return out.length + text.length - end > 32767 ? invalid : out + text.slice(end);
}
export function regexValue(name, args, invalid, missing) {
  const [text, pattern, mode = 0, occurrence = 0] = args;
  const insensitive = args[name === "REGEXTEST" ? 2 : name === "REGEXEXTRACT" ? 3 : 4] ?? 0;
  if (!engine || (insensitive !== 0 && insensitive !== 1)) return invalid;
  let regex;
  try {
    regex = engine.compile(pattern, FLAGS.UTF | (insensitive ? FLAGS.CASELESS : 0));
    if (name === "REGEXTEST") return regex.test(text, limits);
    if (name === "REGEXREPLACE") return replace(regex, text, mode, occurrence, invalid);
    if (mode === 1) {
      const matches = regex.matchAll(text, limits).map((m) => m.match);
      return matches.length ? [matches] : missing;
    }
    if (mode !== 0 && mode !== 2) return invalid;
    const match = regex.match(text, limits);
    if (!match) return missing;
    if (!mode) return match.match;
    return match.groups.length ? [match.groups.map((s) => s ?? "")] : missing;
  } catch {
    return invalid;
  } finally {
    regex?.destroy();
  }
}
