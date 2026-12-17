// Postfix instructions are data. Only {ref} tokens carry source identities,
// so moving a field never requires rewriting expression text.
const rank = { "=": 1, "<>": 1, ">": 1, "<": 1, ">=": 1, "<=": 1, "+": 2, "-": 2, "*": 3, "/": 3, "^": 4 };
const arity = {
  IF: [2, 3],
  IFERROR: [2, 2],
  ROUND: [2, 2],
  ROUNDUP: [2, 2],
  ROUNDDOWN: [2, 2],
  ABS: [1, 1],
  INT: [1, 1],
  SQRT: [1, 1],
  POWER: [2, 2],
  MOD: [2, 2],
  MIN: [1, 255],
  MAX: [1, 255],
  SUM: [1, 255],
  PRODUCT: [1, 255],
  AVERAGE: [1, 255],
  AND: [1, 255],
  OR: [1, 255],
  NOT: [1, 1],
};
function signature(t) {
  const [, name, n] = /^([A-Z]+):(\d+)$/.exec(t) || [];
  const bounds = arity[name];
  return bounds && +n >= bounds[0] && +n <= bounds[1] ? [name, +n] : null;
}
export function compileCalculation(text, names, item = false) {
  const parts =
    text
      .trim()
      .replace(/^=/, "")
      .match(/\[(?:[^\]]|\]\])+\]|\d*\.?\d+(?:e[-+]?\d+)?|>=|<=|<>|[A-Za-z]+|\S/gi) || [];
  if (parts.length > 1024) throw Error("Expression too long");
  let pos = 0;
  const tokens = [];
  function requireToken(t) {
    if (parts[pos++] !== t) throw Error("Invalid calculation");
  }
  function parse(min) {
    const t = parts[pos++];
    if (t === "(") {
      parse(1);
      requireToken(")");
    } else if (t === "-" || t === "+") {
      parse(5);
      if (t === "-") tokens.push("neg");
    } else if (t?.startsWith("[") && t.endsWith("]")) {
      const key = t.slice(1, -1).replaceAll("]]", "]").toLowerCase();
      const id = names.findIndex((n) => String(n).toLowerCase() === key);
      if (id < 0) throw Error("Unknown reference");
      tokens.push({ ref: item ? key : id });
    } else if (Number.isFinite(Number(t))) tokens.push(Number(t));
    else if (t && Object.hasOwn(arity, t.toUpperCase())) {
      requireToken("(");
      let n = 0;
      do {
        if (n) pos++;
        parse(1);
        n++;
      } while (parts[pos] === ",");
      requireToken(")");
      tokens.push(t.toUpperCase() + ":" + n);
    } else throw Error("Invalid operand");
    while (Object.hasOwn(rank, parts[pos]) && rank[parts[pos]] >= min) {
      const op = parts[pos++];
      parse(rank[op] + 1);
      tokens.push(op);
    }
  }
  parse(1);
  if (pos !== parts.length || !validCalculation(tokens, () => true)) throw Error("Invalid calculation");
  return tokens;
}
function operation(op, x) {
  const [a, b, c] = x;
  if (op === "IFERROR") return Number.isFinite(a) ? a : b;
  if (op === "IF") return Number.isFinite(a) ? (a ? b : (c ?? 0)) : a;
  if (!x.every(Number.isFinite))
    return x.find((v) => typeof v === "string" && v.startsWith("#")) || "#VALUE!";
  switch (op) {
    case "neg":
      return -a;
    case "+":
      return a + b;
    case "-":
      return a - b;
    case "*":
      return a * b;
    case "/":
      return b ? a / b : "#DIV/0!";
    case "MOD":
      return b ? a - b * Math.floor(a / b) : "#DIV/0!";
    case "POWER":
    case "^":
      return a ** b;
    case ">":
      return +(a > b);
    case "<":
      return +(a < b);
    case ">=":
      return +(a >= b);
    case "<=":
      return +(a <= b);
    case "=":
      return +(a === b);
    case "<>":
      return +(a !== b);
    case "ABS":
      return Math.abs(a);
    case "INT":
      return Math.floor(a);
    case "SQRT":
      return Math.sqrt(a);
    case "AND":
      return +x.every(Boolean);
    case "OR":
      return +x.some(Boolean);
    case "NOT":
      return +!a;
    case "ROUND":
    case "ROUNDUP":
    case "ROUNDDOWN": {
      const scale = 10 ** Math.trunc(b);
      const v = Number((Math.abs(a) * scale).toPrecision(15));
      return (
        (Math.sign(a) * (op === "ROUND" ? Math.round(v) : op === "ROUNDUP" ? Math.ceil(v) : Math.floor(v))) /
        scale
      );
    }
    case "SUM":
    case "AVERAGE":
      return x.reduce((s, v) => s + v, 0) / (op === "SUM" ? 1 : x.length);
    case "PRODUCT":
      return x.reduce((s, v) => s * v, 1);
    case "MIN":
      return Math.min(...x);
    case "MAX":
      return Math.max(...x);
    default:
      return "#VALUE!";
  }
}
function fold(tokens, ref, apply, literal) {
  const vals = [];
  for (const t of tokens) {
    if (typeof t === "number") vals.push(literal(t));
    else if (t && typeof t === "object") vals.push(ref(t.ref));
    else {
      const [op, n] = signature(t) || [t, t === "neg" ? 1 : 2];
      vals.push(apply(op, vals.splice(-n)));
    }
  }
  return vals[0];
}
export function calculate(tokens, read) {
  return fold(
    tokens,
    read,
    (op, args) => {
      const result = operation(op, args);
      return typeof result === "number" && !Number.isFinite(result) ? "#NUM!" : result;
    },
    (v) => v,
  );
}
export function excelCalculation(tokens, ref) {
  return fold(
    tokens,
    ref,
    (op, args) =>
      op === "neg"
        ? "(-" + args[0] + ")"
        : Object.hasOwn(rank, op)
          ? "(" + args.join(op) + ")"
          : op + "(" + args.join(",") + ")",
    String,
  );
}
export function validCalculation(tokens, ref) {
  if (!Array.isArray(tokens) || tokens.length > 1024) return false;
  let depth = 0,
    found = false;
  for (const t of tokens) {
    if (Number.isFinite(t)) depth++;
    else if (t && typeof t === "object" && Object.hasOwn(t, "ref") && ref(t.ref)) {
      found = true;
      depth++;
    } else if (typeof t === "string") {
      const n = signature(t)?.[1] ?? (t === "neg" ? 1 : Object.hasOwn(rank, t) ? 2 : 0);
      if (!n || n > depth) return false;
      depth += 1 - n;
    } else return false;
  }
  return found && depth === 1;
}
// Dependencies take priority. Within each independent set preserve the
// user-selected calculation order for deterministic Excel cache output.
export function orderedItems(items = []) {
  const key = (field, name) => JSON.stringify([field, name.toLowerCase()]);
  const byName = new Map(items.map((it) => [key(it.field, it.caption), it]));
  if (byName.size !== items.length) throw Error("Duplicate calculated item");
  const pending = new Set(),
    done = new Set();
  function visit(it) {
    if (done.has(it)) return;
    if (pending.has(it)) throw Error("Circular calculated item");
    pending.add(it);
    for (const t of it.calc)
      if (typeof t === "object") {
        const dep = byName.get(key(it.field, t.ref));
        if (dep) visit(dep);
      }
    pending.delete(it);
    done.add(it);
  }
  items.forEach(visit);
  return [...done];
}
