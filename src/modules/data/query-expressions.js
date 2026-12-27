// Parse a local data expression into closures. No dynamic code or connector
// dispatch. A failed step throws before the preview or destination is replaced.
const operators = new Map(
  Object.entries({
    or: 1,
    "||": 1,
    and: 2,
    "&&": 2,
    "=": 3,
    "==": 3,
    "<>": 3,
    ">": 3,
    "<": 3,
    ">=": 3,
    "<=": 3,
    "&": 4,
    "+": 5,
    "-": 5,
    "*": 6,
    "/": 6,
  }),
);
const id = (s) => String(s).toLowerCase();
function reject(token) {
  throw new Error("M / DAX — " + (token ?? "…"));
}
function numeric(v) {
  if (v === null || v === "") return 0;
  return Number.isFinite(+v) ? +v : reject(v);
}
// DAX loose comparisons coerce BLANK to the neutral value of the other
// operand. M null and DAX strict equality do not have that coercion.
function daxDefault(other) {
  return typeof other === "string" ? "" : typeof other === "boolean" ? false : 0;
}
function binary(op, l, r, dax) {
  if (!dax && !["=", "==", "<>", "and", "or", "&&", "||"].includes(op)) {
    const right = r();
    if (l == null || right == null) return null;
    r = () => right;
  }
  if (dax && ["=", "==", "<>", "<", ">", "<=", ">="].includes(op)) {
    let right = r() ?? null;
    l ??= null;
    if (op !== "==") {
      l ??= daxDefault(right);
      right ??= daxDefault(l);
    }
    r = () => right;
  }
  switch (op) {
    case "and":
    case "&&":
      return l && r();
    case "or":
    case "||":
      return l || r();
    case "=":
    case "==":
      return l === r();
    case "<>":
      return l !== r();
    case "<=":
      return l <= r();
    case ">=":
      return l >= r();
    case "<":
      return l < r();
    case ">":
      return l > r();
    case "&":
      return String(l) + r();
    case "+":
      return numeric(l) + numeric(r());
    case "-":
      return numeric(l) - numeric(r());
    case "*":
      return numeric(l) * numeric(r());
    case "/":
      return numeric(numeric(l) / numeric(r()));
    default:
      return reject(op);
  }
}
function dataset(columns, rows, name) {
  if (new Set(columns.map(id)).size !== columns.length || !columns.every((c) => typeof c === "string" && c))
    reject("Columns");
  if (rows.some((r) => !Array.isArray(r) || r.length !== columns.length)) reject("Rows");
  return { columns, rows, name };
}
const tab = (t) => (Array.isArray(t?.columns) && Array.isArray(t?.rows) ? t : reject("Table"));
function col(t, key) {
  const i = t.columns.findIndex((c) => id(c) === id(key));
  if (i < 0) reject(key);
  return i;
}
function at(t, r, c) {
  return r[col(t, c)];
}
function get(t, key) {
  return t.rows.map((r) => at(t, r, key));
}
function aggregate(op, items) {
  const values = items.filter((x) => x != null);
  if (op === "count") return values.length;
  if (op === "distinctcount") return new Set(items).size;
  if (!values.length) return null;
  if (op === "max" || op === "min") return values.reduce((a, b) => (a > b === (op === "max") ? a : b));
  const total = values.reduce((a, b) => a + numeric(b), 0);
  return op === "average" ? total / values.length : total;
}
function roundEven(n) {
  const low = Math.floor(n);
  return n - low === 0.5 ? low + Math.abs(low % 2) : Math.round(n);
}
function convert(v, kind) {
  if (v == null) return null;
  switch (id(kind)) {
    case "int64.type": {
      const n = roundEven(numeric(v));
      // Refuse lossy integers in the JS number model.
      return Number.isSafeInteger(n) ? n : reject(v);
    }
    case "number":
    case "currency.type":
    case "number.type":
      return numeric(v);
    case "text":
    case "text.type":
      return String(v);
    case "logical":
      return /^(true|false)$/i.test(v) ? id(v) === "true" : reject(v);
    default:
      return reject(kind);
  }
}
function transform(op, args) {
  if (op === "#table") return dataset(...args);
  if (op === "table.combine") {
    const cols = [...new Set(args[0].flatMap((t) => tab(t).columns))];
    return dataset(
      cols,
      args[0].flatMap((t) => t.rows.map((r) => cols.map((c) => r[t.columns.indexOf(c)] ?? null))),
    );
  }
  const [source, b, c] = args,
    t = tab(source),
    { columns: cols, rows } = t;
  const select = (keys) => keys.map((k) => col(t, k));
  const keep = (rs) => dataset(cols, rs, t.name);
  switch (op) {
    case "table.nestedjoin":
    case "table.join": {
      const right = tab(c),
        li = select([b].flat()),
        ri = [args[3]].flat().map((k) => col(right, k));
      const nested = op === "table.nestedjoin";
      const mode = args[nested ? 5 : 4] ?? (nested ? "leftouter" : "inner");
      const kind =
        typeof mode === "number"
          ? [
              "inner",
              "leftouter",
              "rightouter",
              "fullouter",
              "leftanti",
              "rightanti",
              "leftsemi",
              "rightsemi",
            ][mode]
          : mode;
      if (
        !li.length ||
        li.length !== ri.length ||
        args.length > (nested ? 6 : 5) ||
        ![
          "leftouter",
          "inner",
          "leftanti",
          "leftsemi",
          "fullouter",
          "rightouter",
          "rightanti",
          "rightsemi",
        ].includes(kind)
      )
        reject(op);
      if (new Set(li).size !== li.length || new Set(ri).size !== ri.length) reject(op);
      const key = (r, idx) => JSON.stringify(idx.map((i) => r[i]));
      if (kind === "rightsemi" || kind === "rightanti") {
        // Filter by existence, not multiplicity. Retain duplicates and order on the selected side.
        const present = new Set(rows.map((r) => key(r, li)));
        const kept = right.rows.filter((r) => present.has(key(r, ri)) === (kind === "rightsemi"));
        if (!nested) return dataset(right.columns, kept, right.name);
        const matches = new Map();
        for (const r of kept) {
          const k = key(r, ri);
          if (!matches.has(k)) matches.set(k, []);
          matches.get(k).push(r);
        }
        return dataset(
          [...cols, args[4]],
          Array.from(matches.values(), (group) => [
            ...cols.map(() => null),
            dataset(right.columns, group, right.name),
          ]),
        );
      }
      const index = new Map(),
        seen = new Set(),
        output = [];
      for (const r of right.rows) {
        const k = key(r, ri);
        if (!index.has(k)) index.set(k, []);
        index.get(k).push(r);
      }
      const shared = new Map(
        ri.flatMap((n, j) => (id(right.columns[n]) === id(cols[li[j]]) ? [[n, li[j]]] : [])),
      );
      const extra = right.columns.flatMap((_, i) => (shared.has(i) ? [] : [i]));
      const emit = (left, hits) => {
        if (nested) output.push([...left, dataset(right.columns, hits, right.name)]);
        else if (!hits.length) output.push([...left, ...extra.map(() => null)]);
        else
          for (const hit of hits) {
            const merged = left.slice();
            for (const [src, dst] of shared) merged[dst] ??= hit[src];
            output.push([...merged, ...extra.map((i) => hit[i])]);
          }
      };
      for (const r of rows) {
        const k = key(r, li),
          hits = index.get(k) || [];
        seen.add(k);
        if (kind === "leftanti" || kind === "leftsemi") {
          if (!!hits.length === (kind === "leftsemi")) nested ? emit(r, hits) : output.push(r);
        } else if (hits.length || kind === "leftouter" || kind === "fullouter") emit(r, hits);
      }
      if (kind === "rightouter" || kind === "fullouter")
        for (const [k, hits] of index)
          if (!seen.has(k))
            emit(
              cols.map(() => null),
              hits,
            );
      return dataset(
        nested
          ? [...cols, args[4]]
          : kind.startsWith("lefta") || kind === "leftsemi"
            ? cols
            : [...cols, ...extra.map((i) => right.columns[i])],
        output,
      );
    }
    case "table.expandtablecolumn": {
      const key = col(t, b),
        fields = [c].flat(),
        headers = args[3] || fields;
      if (fields.length !== headers.length) reject(op);
      const replace = (r, items) => [...r.slice(0, key), ...items, ...r.slice(key + 1)];
      return dataset(
        replace(cols, headers),
        rows.flatMap((row) => {
          const nested = tab(row[key]);
          const indexes = fields.map((h) => col(nested, h));
          return nested.rows.length
            ? nested.rows.map((r) =>
                replace(
                  row,
                  indexes.map((i) => r[i]),
                ),
              )
            : [
                replace(
                  row,
                  fields.map(() => null),
                ),
              ];
        }),
      );
    }
    case "table.addindexcolumn": {
      const step = numeric(args[3] ?? 1),
        start = numeric(c ?? 0);
      return dataset(
        [...cols, b],
        rows.map((r, i) => [...r, start + i * step]),
      );
    }
    case "table.filldown":
    case "table.fillup": {
      const next = rows.map((r) => r.slice());
      const ordered = op === "table.fillup" ? next.slice().reverse() : next;
      for (const i of select([b].flat())) {
        let prior = null;
        for (const r of ordered)
          if (r[i] == null) r[i] = prior;
          else prior = r[i];
      }
      return keep(next);
    }
    case "table.unpivot":
    case "table.unpivotothercolumns": {
      const keys = select([b].flat());
      const idx = cols.map((_, i) => i);
      const values = idx.filter((i) => keys.includes(i) === (op === "table.unpivot"));
      const dims = idx.filter((i) => !values.includes(i));
      return dataset(
        [...dims.map((i) => cols[i]), c, args[3]],
        rows.flatMap((r) =>
          values.filter((i) => r[i] != null).map((i) => [...dims.map((j) => r[j]), cols[i], r[i]]),
        ),
      );
    }
    case "table.selectrows":
      return keep(rows.filter((r) => b({ t, r })));
    case "table.lastn":
    case "table.removelastn": {
      const count = b ?? 1;
      if (!Number.isInteger(count) || count < 0) reject(op);
      const first = Math.max(0, rows.length - count);
      return keep(op === "table.lastn" ? rows.slice(first) : rows.slice(0, first));
    }
    case "table.reverserows":
      return keep([...rows].reverse());
    case "table.firstn":
      return keep(rows.slice(0, numeric(b)));
    case "table.skip":
      return keep(rows.slice(numeric(b ?? 1)));
    case "table.rowcount":
      return rows.length;
    case "table.promoteheaders":
      return rows.length ? dataset(rows[0].map(String), rows.slice(1)) : t;
    case "table.addcolumn":
      return dataset(
        [...cols, b],
        rows.map((r) => [...r, c({ t, r })]),
      );
    case "table.removecolumns":
    case "table.selectcolumns": {
      const idx = select([b].flat());
      const keys = op === "table.removecolumns" ? cols.map((_, i) => i).filter((i) => !idx.includes(i)) : idx;
      return dataset(
        keys.map((i) => cols[i]),
        rows.map((r) => keys.map((i) => r[i])),
      );
    }
    case "table.renamecolumns":
    case "table.transformcolumntypes": {
      const next = [...cols],
        changes = new Map();
      for (const [name, value] of Array.isArray(b[0]) ? b : [b]) {
        const i = col(t, name);
        if (op === "table.renamecolumns") next[i] = value;
        else changes.set(i, value);
      }
      return dataset(
        next,
        changes.size
          ? rows.map((r) => r.map((v, i) => (changes.has(i) ? convert(v, changes.get(i)) : v)))
          : rows,
      );
    }
    case "table.group":
    case "table.distinct": {
      const keys = [b ?? cols].flat(),
        idx = select(keys),
        groups = new Map();
      for (const row of rows) {
        const tuple = idx.map((i) => row[i]),
          key = JSON.stringify(tuple);
        if (!groups.has(key)) groups.set(key, { tuple, rs: [] });
        groups.get(key).rs.push(row);
      }
      if (op === "table.distinct") return keep(Array.from(groups.values(), (g) => g.rs[0]));
      return dataset(
        [...keys, ...c.map((x) => x[0])],
        Array.from(groups.values(), (g) => [...g.tuple, ...c.map((x) => x[1]({ t: keep(g.rs) }))]),
      );
    }
    case "table.sort": {
      const spec = typeof b === "string" ? [[b]] : Array.isArray(b[0]) ? b : [b];
      const sort = spec.map(([key, d]) => [col(t, key), d ?? 1]);
      return keep(
        rows.slice().sort((a, b) => {
          for (const [i, d] of sort) if (a[i] !== b[i]) return a[i] > b[i] ? d : -d;
          return 0;
        }),
      );
    }
    default:
      return reject(op);
  }
}
function invoke(op, args, ctx) {
  const arg = (i) => args[i]?.(ctx);
  if (op === "if") return arg(0) ? arg(1) : (arg(2) ?? null);
  if (op === "coalesce") {
    for (const fn of args) {
      const result = fn(ctx);
      if (result != null) return result;
    }
    return null;
  }
  if (op === "isblank") return arg(0) == null;
  if (op === "topn") {
    const n = Math.trunc(numeric(arg(0))),
      t = tab(arg(1));
    const order = [];
    for (let i = 2; i < args.length; i += 2) {
      const direction = arg(i + 1) ?? 0;
      if (![1, 0, true, false].includes(direction)) reject(op);
      order.push({ by: args[i], sign: direction ? 1 : -1 });
    }
    if (!order.length || !Number.isFinite(n)) reject(op);
    if (n <= 0) return dataset(t.columns, [], t.name);
    const ranked = t.rows.map((r) => ({ r, keys: order.map(({ by }) => by({ ...ctx, t, r })) }));
    // Avoid JS coercing text to a number for one pair and comparing it as
    // text for the next. Otherwise ties at the cutoff depend on input order.
    const rank = (value) =>
      value == null
        ? 0
        : typeof value === "number"
          ? 1
          : typeof value === "string"
            ? 2
            : typeof value === "boolean"
              ? 3
              : reject(op);
    const collator = new Intl.Collator(undefined, { sensitivity: "accent" });
    const compare = (a, b) => {
      for (let i = 0; i < order.length; i++) {
        const x = a.keys[i],
          y = b.keys[i];
        if (x === y) continue;
        const c = rank(x) - rank(y) || (typeof x === "string" ? collator.compare(x, y) : Math.sign(x - y));
        if (c) return order[i].sign * c;
      }
      return 0;
    };
    ranked.sort(compare);
    let end = n;
    while (end < ranked.length && compare(ranked[end - 1], ranked[end]) === 0) end++;
    return dataset(
      t.columns,
      ranked.slice(0, end).map((x) => x.r),
      t.name,
    );
  }
  if (["union", "intersect", "except"].includes(op)) {
    const tables = args.map((fn) => tab(fn(ctx)));
    const first = tables[0];
    if (
      tables.length < 2 ||
      (op !== "union" && tables.length !== 2) ||
      tables.some((t) => t.columns.length !== first.columns.length)
    )
      reject(op);
    const rowKey = (r) => JSON.stringify(r.map((v) => (typeof v === "string" ? v.toLowerCase() : v)));
    if (op === "union")
      return dataset(
        first.columns,
        tables.flatMap((t) => t.rows),
      );
    const match = new Set(tables[1].rows.map(rowKey));
    return dataset(
      first.columns,
      first.rows.filter((r) => match.has(rowKey(r)) === (op === "intersect")),
      first.name,
    );
  }
  if (op === "selectedvalue" || op === "hasonevalue" || op === "values") {
    const list = arg(0);
    if (!Array.isArray(list)) reject(op);
    const distinct = [...new Set(list)];
    if (op === "values")
      return dataset(
        [args[0].column || "Value"],
        distinct.map((v) => [v]),
      );
    return op === "hasonevalue"
      ? distinct.length === 1
      : distinct.length === 1
        ? distinct[0]
        : (arg(1) ?? null);
  }
  if (op === "summarizecolumns") {
    const groups = [];
    while (args[groups.length]?.column) groups.push(args[groups.length]);
    if (
      !groups.length ||
      groups.some((g) => g.table !== groups[0].table) ||
      (args.length - groups.length) % 2
    )
      reject(op);
    const source = tab(ctx.lookup(groups[0].table, ctx)),
      rows = new Map();
    const offsets = groups.map((g) => col(source, g.column));
    for (const r of source.rows) {
      const key = offsets.map((i) => r[i]);
      rows.set(JSON.stringify(key), key);
    }
    const names = [],
      calcs = [];
    for (let i = groups.length; i < args.length; i += 2) {
      names.push(arg(i));
      calcs.push(args[i + 1]);
    }
    const result = [];
    for (const keys of rows.values()) {
      const filters = groups.map((g, i) =>
        Object.assign((scope) => g(scope) === keys[i], { fields: [id(JSON.stringify([g.table, g.column]))] }),
      );
      const vals = calcs.map((f) => f({ ...ctx, filters: [...ctx.filters, ...filters] }));
      if (!vals.length || vals.some((v) => v != null)) result.push([...keys, ...vals]);
    }
    return dataset([...groups.map((g) => g.column), ...names], result);
  }
  if (op === "divide") return numeric(arg(1)) === 0 ? (arg(2) ?? null) : numeric(arg(0)) / numeric(arg(1));
  if (op === "calculate") {
    // Replace inherited column filters, not peer arguments of this call.
    // KEEPFILTERS opts into intersection on the same field.
    const incoming = args.slice(1);
    const overwritten = new Set(incoming.filter((f) => !f.keep).flatMap((f) => f.fields));
    const retained = ctx.filters.filter(
      (f) => !f.fields.length || !f.fields.every((k) => overwritten.has(k)),
    );
    return args[0]({ ...ctx, filters: [...retained, ...incoming] });
  }
  if (op === "related") return arg(0);
  if (op === "row")
    return dataset(
      args.filter((_, i) => !(i % 2)).map((f) => f(ctx)),
      [args.filter((_, i) => i % 2).map((f) => f(ctx))],
    );
  const a = arg(0);
  if (
    op === "filter" ||
    op === "addcolumns" ||
    op === "selectcolumns" ||
    /^(sum|count|min|max|average)x$/.test(op)
  ) {
    const t = tab(a),
      evalAt = (r, i) => args[i]({ ...ctx, t, r });
    if (op === "filter")
      return dataset(
        t.columns,
        t.rows.filter((r) => evalAt(r, 1)),
        t.name,
      );
    if (op.endsWith("x"))
      return aggregate(
        op.slice(0, -1),
        t.rows.map((r) => evalAt(r, 1)),
      );
    const keep = op === "addcolumns";
    const keys = args.map((_, i) => i).filter((i) => i % 2);
    return dataset(
      [...(keep ? t.columns : []), ...keys.map(arg)],
      t.rows.map((r) => [...(keep ? r : []), ...keys.map((i) => evalAt(r, i + 1))]),
    );
  }
  if (op.startsWith("table.") || op === "#table")
    return transform(op, [a, ...args.slice(1).map((f) => f(ctx))]);
  if (op === "list.count" || op === "list.nonnullcount") {
    if (!Array.isArray(a)) reject(op);
    return op === "list.count" ? a.length : a.filter((v) => v != null).length;
  }
  if (/^(list\.)?(sum|average|count|max|min|distinctcount)$/.test(op)) {
    if (!Array.isArray(a)) reject(op);
    return aggregate(op.split(".").at(-1), a);
  }
  switch (op) {
    case "countrows":
      return tab(a).rows.length || null;
    case "text.upper":
    case "upper":
      return String(a).toUpperCase();
    case "text.lower":
    case "lower":
      return String(a).toLowerCase();
    case "text.trim":
    case "trim":
      return String(a).trim();
    case "text.contains":
      return String(a).includes(arg(1));
    case "text.from":
      return String(a);
    case "number.from":
    case "value":
      return numeric(a);
    case "int64.from":
      return args.length === 1 ? convert(a, "int64.type") : reject(op);
    case "number.round": {
      if (a == null) return null;
      const places = numeric(arg(1) ?? 0);
      if (!Number.isInteger(places) || args.length > 2) return reject(op);
      const factor = 10 ** places;
      return numeric(roundEven(numeric(a) * factor) / factor);
    }
    case "round":
      return +numeric(a).toFixed(arg(1) ?? 0);
    case "abs":
      return Math.abs(numeric(a));
    default:
      return reject(op);
  }
}
function parse(text, dax) {
  const tokens = [],
    lex =
      /\s+|\/\/[^\n]*|\/\*[\s\S]*?\*\/|#?"(?:""|[^"])*"|'(?:''|[^'])*'|\[(?:[^\]]|\]\])+\]|(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?|#?[\p{L}_][\p{L}\p{N}_.]*|>=|<=|<>|==|&&|\|\||./gu;
  for (const [s] of text.matchAll(lex))
    if (s.trim() && !s.startsWith("//") && !s.startsWith("/*")) tokens.push(s);
  let i = 0;
  const peek = () => id(tokens[i]),
    take = () => tokens[i++] ?? reject(),
    accept = (s) => peek() === s && !!take(),
    expect = (s) => accept(s) || reject(tokens[i]);
  const name = (s) =>
    s.startsWith('#"')
      ? s.slice(2, -1).replaceAll('""', '"')
      : s.startsWith("'")
        ? s.slice(1, -1).replaceAll("''", "'")
        : s;
  const field = (s) => s.slice(1, -1).replaceAll("]]", "]");
  function list(end, calculate = false) {
    const items = [];
    if (!accept(end)) {
      do {
        const start = i;
        const f = expr();
        if (calculate && items.length) {
          // Work on parsed tokens so that strings such as "Table[Key]"
          // are never treated as references or filter targets.
          f.fields = [];
          for (let n = start; n < i; n++) {
            if (!tokens[n].startsWith("[")) continue;
            const table = n > start && /^[\p{L}_']/u.test(tokens[n - 1]) ? name(tokens[n - 1]) : "";
            f.fields.push(id(JSON.stringify([table, field(tokens[n])])));
          }
        }
        items.push(f);
      } while (accept(","));
      expect(end);
    }
    return items;
  }
  function primary() {
    if (dax && peek() === "var") {
      const bindings = [];
      while (accept("var")) {
        const key = id(take());
        expect("=");
        bindings.push([key, expr()]);
      }
      expect("return");
      const body = expr();
      return (ctx) => {
        const vars = new Map(ctx.vars),
          scope = { ...ctx, vars };
        for (const [k, f] of bindings) vars.set(k, f(scope));
        return body(scope);
      };
    }
    if (accept("let")) {
      const steps = [];
      do {
        const key = name(take());
        expect("=");
        steps.push([key, expr()]);
      } while (accept(","));
      expect("in");
      const result = expr();
      return (ctx) => {
        const env = new Map(ctx.env),
          scope = { ...ctx, env };
        for (const [k, f] of steps) env.set(k, f(scope));
        return result(scope);
      };
    }
    if (accept("each")) {
      const f = expr();
      return (ctx) => (row) => f({ ...ctx, ...row });
    }
    if (!dax && accept("if")) {
      const cond = expr();
      expect("then");
      const yes = expr();
      expect("else");
      const no = expr();
      return (ctx) => (cond(ctx) ? yes(ctx) : no(ctx));
    }
    if (accept("(")) {
      const f = expr();
      expect(")");
      return f;
    }
    if (accept("{")) {
      const items = list("}");
      return (ctx) => items.map((f) => f(ctx));
    }
    if (accept("-")) {
      const f = primary();
      return (ctx) => {
        const v = f(ctx);
        return !dax && v == null ? null : -numeric(v);
      };
    }
    if (accept("not")) {
      const f = primary();
      return (ctx) => !f(ctx);
    }
    const s = take(),
      k = name(s),
      op = id(k);
    if (s.startsWith('"')) return () => s.slice(1, -1).replaceAll('""', '"');
    if (Number.isFinite(+s)) return () => +s;
    if (dax && ["blank", "true", "false"].includes(op) && accept("(")) {
      expect(")");
      return () => (op === "blank" ? null : op === "true");
    }
    if (op === "true" || op === "false") return () => op === "true";
    if (op === "null") return () => null;
    if (!dax && op.startsWith("joinkind.")) return () => op.slice(9);
    if (op === "type") {
      accept("nullable");
      const kind = take();
      return () => kind;
    }
    if (op.endsWith(".type")) return () => k;
    if (dax && (op === "asc" || op === "desc")) return () => +(op === "asc");
    if (op === "order.descending" || op === "order.ascending")
      return () => (op === "order.descending" ? -1 : 1);
    if (s.startsWith("["))
      return (ctx) => {
        if (dax && measures.has(id(field(s)))) return measure(id(field(s)), ctx);
        return ctx.r ? at(ctx.t, ctx.r, field(s)) : get(tab(ctx.t), field(s));
      };
    if (accept("(")) {
      const args = list(")", dax && op === "calculate");
      if (dax && op === "keepfilters") {
        if (args.length !== 1) reject(op);
        return Object.assign(args[0], { keep: true });
      }
      if (op === "excel.currentworkbook") {
        expect("{");
        const m = take().match(/^\[\s*Name\s*=\s*"((?:[^"]|"")+)"\s*\]$/i);
        expect("}");
        expect("[content]");
        return (ctx) => ctx.lookup(m?.[1]?.replaceAll('""', '"') ?? reject(s), ctx);
      }
      return (ctx) => invoke(op, args, ctx);
    }
    if (tokens[i]?.startsWith("[")) {
      const c = field(take());
      return Object.assign(
        (ctx) => {
          if (!dax) return get(tab(ctx.lookup(k, ctx)), c);
          if (measures.has(id(c))) return measure(id(c), ctx);
          if (ctx.r) return at(ctx.t, ctx.r, id(ctx.t.name) === op ? c : k + "." + c);
          return get(tab(ctx.lookup(k, ctx)), c);
        },
        { column: c, table: k },
      );
    }
    return (ctx) => (dax && ctx.vars?.has(op) ? ctx.vars.get(op) : ctx.lookup(k, ctx));
  }
  function expr(min = 1) {
    let left = primary();
    while (operators.get(peek()) >= min) {
      const op = id(take()),
        l = left,
        r = expr(operators.get(op) + 1);
      left = (ctx) => binary(op, l(ctx), () => r(ctx), dax);
    }
    return left;
  }
  const measures = new Map(),
    running = new Set();
  function measure(key, ctx) {
    if (running.has(key)) reject("Cycle: " + key);
    running.add(key);
    try {
      // Measures inherit row context as filters. Variables inside a measure
      // are private to that invocation.
      const filters = [...ctx.filters];
      if (ctx.r && ctx.t?.name)
        ctx.t.columns.forEach((name, i) => {
          const v = ctx.r[i],
            table = ctx.t.name;
          filters.push(
            Object.assign(
              ({ t, r }) => at(t, r, id(t.name) === id(table) ? name : table + "." + name) === v,
              { fields: [id(JSON.stringify([table, name]))] },
            ),
          );
        });
      return measures.get(key)({ ...ctx, t: null, r: null, filters, vars: new Map() });
    } finally {
      running.delete(key);
    }
  }
  if (dax && accept("define")) {
    do {
      expect("measure");
      const table = name(take()),
        token = take();
      if (!table || !token.startsWith("[")) reject(token);
      expect("=");
      const key = id(field(token));
      if (measures.has(key)) reject(key);
      measures.set(key, expr());
    } while (peek() === "measure");
    expect("evaluate");
  } else if (dax) accept("evaluate");
  const result = expr();
  accept(";");
  if (i !== tokens.length) reject(tokens[i]);
  return result;
}

export function dataExpression({ language, expression }, source, table, programs = []) {
  const dax = language === "DAX",
    busy = new Set(),
    cache = new Map();
  const ctx = {
    filters: [],
    env: new Map([["Source", source]]),
    lookup(k, scope) {
      if (scope.env.has(k)) return scope.env.get(k);
      if (!cache.has(k)) {
        if (busy.has(k)) reject("Cycle: " + k);
        busy.add(k);
        const query = !dax && programs.find((p) => p.name === k);
        const t = query ? parse(query.expression, false)(ctx) : table(k, dax);
        if (!t) reject(k);
        cache.set(k, dataset(t.columns, t.rows, k));
        busy.delete(k);
      }
      const t = cache.get(k);
      if (!scope.filters.length) return t;
      return {
        ...t,
        rows: t.rows.filter((r) => scope.filters.every((f) => f({ ...scope, t, r, filters: [] }))),
      };
    },
  };
  const value = parse(expression, dax)(ctx);
  const out = value?.columns ? tab(value) : dataset(["Value"], [[value]]);
  if (
    out.rows.some((row) => row.some((v) => v != null && !["string", "number", "boolean"].includes(typeof v)))
  )
    reject("Type");
  return out;
}
