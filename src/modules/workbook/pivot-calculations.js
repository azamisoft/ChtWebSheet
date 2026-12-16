// Expressions are arithmetic over report members. Persist field indexes, never
// executable source. This keeps references stable across renames and moves.
export function compileCalculation(text, names, item = false) {
  const tokens = [],
    refs = new Set();
  const parts =
    text
      .trim()
      .replace(/^=/, "")
      .match(/\[(?:[^\]]|\]\])+\]|\d*\.?\d+(?:e[-+]?\d+)?|[()+*/-]|\S/gi) || [];
  if (parts.length > 256) throw Error();
  const stack = [];
  const rank = { "+": 1, "-": 1, "*": 2, "/": 2, neg: 3 };
  let need = true;
  for (let t of parts) {
    if (t === "(" && need) stack.push(t);
    else if (t === ")" && !need) {
      while (stack.length && stack.at(-1) !== "(") tokens.push(stack.pop());
      if (stack.pop() !== "(") throw Error();
    } else if (need && (t === "-" || t === "+")) {
      if (t === "-") stack.push("neg");
    } else if (!need && Object.hasOwn(rank, t)) {
      while (rank[stack.at(-1)] >= rank[t]) tokens.push(stack.pop());
      stack.push(t);
      need = true;
    } else if (need) {
      if (t.startsWith("[") && t.endsWith("]")) {
        const name = t.slice(1, -1).replaceAll("]]", "]").toLowerCase();
        const id = names.findIndex((n) => String(n).toLowerCase() === name);
        if (id < 0) throw Error();
        const ref = item ? name : id;
        tokens.push({ ref });
        refs.add(ref);
      } else if (Number.isFinite(Number(t))) tokens.push(Number(t));
      else throw Error();
      need = false;
    } else throw Error();
  }
  if (need || !refs.size || stack.includes("(")) throw Error();
  return tokens.concat(stack.reverse());
}
export function calculate(tokens, read) {
  const vals = [];
  for (const t of tokens) {
    if (typeof t === "number") vals.push(t);
    else if (typeof t === "object") vals.push(read(t.ref));
    else {
      const b = vals.pop(),
        a = t === "neg" ? 0 : vals.pop();
      if (!Number.isFinite(a) || !Number.isFinite(b)) return "#VALUE!";
      if (t === "/" && b === 0) return "#DIV/0!";
      vals.push(t === "*" ? a * b : t === "/" ? a / b : t === "+" ? a + b : a - b);
    }
  }
  return vals.length === 1 && Number.isFinite(vals[0]) ? vals[0] : "#VALUE!";
}

export function validCalculation(tokens, ref) {
  if (!Array.isArray(tokens) || tokens.length > 256) return false;
  let depth = 0,
    found = false;
  for (const t of tokens) {
    if (Number.isFinite(t)) depth++;
    else if (t && typeof t === "object" && ref(t.ref)) {
      found = true;
      depth++;
    } else if (t === "neg" && depth > 0) continue;
    else if (["+", "-", "*", "/"].includes(t) && depth >= 2) depth--;
    else return false;
  }
  return depth === 1 && found;
}
