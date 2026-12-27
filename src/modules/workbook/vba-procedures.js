// User-started VBA only. Never evaluate JavaScript, access the host or bind events.
const key = (s) => s.toLowerCase();
export function procedureModule(lines, name, split) {
  const procedures = new Map(),
    loose = [];
  let proc = null,
    scopes = [];
  for (let line of lines) {
    const decl = line.match(
      /^(?:(?:Private|Public|Static)\s+)?(Sub|Function)\s+([\w\u0080-\uffff]+)\s*(?:\((.*)\))?(?:\s+As\s+\w+)?$/i,
    );
    if (decl) {
      const params = decl[3]?.trim()
        ? split(decl[3]).map((arg) =>
            arg.match(/^(?:(Optional)\s+)?(?:(ByVal|ByRef)\s+)?(\w+)(?:\s+As\s+(\w+))?(?:\s*=\s*(.+))?$/i),
          )
        : [];
      if (proc || params.some((p) => !p) || new Set(params.map((p) => key(p[3]))).size !== params.length)
        throw Error(line);
      proc = { name: key(decl[2]), kind: key(decl[1]), params, lines: [] };
      if (procedures.has(proc.name)) throw Error(line);
      procedures.set(proc.name, proc);
      scopes = [];
      continue;
    }
    if (/^End\s+(Sub|Function)$/i.test(line)) {
      proc = null;
      scopes = [];
      continue;
    }
    if (/^End\s+With$/i.test(line)) {
      if (!scopes.pop()) throw Error(line);
      continue;
    }
    const parent = scopes.at(-1);
    if (parent)
      line = line.replace(/"(?:[^"]|"")*"|(^|[\s(=,+*/&-])\.(?=[a-z_])/gi, (s, sep) =>
        sep == null ? s : sep + parent + ".",
      );
    const withTarget = line.match(/^With\s+(.+)$/i);
    if (withTarget) {
      scopes.push(withTarget[1]);
      continue;
    }
    (proc?.lines ?? loose).push(line);
  }
  const entry = procedures.get(key(name || "")) || [...procedures.values()].find((p) => p.kind === "sub");
  return { procedures, lines: entry?.lines ?? loose };
}

// Keep a separate stack frame for locals. ByRef copies back only assignable names.
export function callProcedure(proc, args, ctx, { evaluate, execute, range }) {
  if (!proc || args.length > proc.params.length || ctx.depth >= 48 || ++ctx.calls > 10000)
    throw Error("VBA: " + (proc?.name || "Call"));
  const frame = Object.create(null),
    caller = ctx.variables;
  // Resolve argument names before evaluating expressions. Preserve omitted
  // positional slots and never reinterpret := inside a quoted string.
  const bound = new Map();
  let named = false;
  for (const [position, expression] of args.entries()) {
    const match = /^(\w+)\s*:=\s*(.+)$/.exec(expression);
    if (!match && named) throw Error(proc.name + " positional argument after named argument");
    named ||= !!match;
    const slot = match ? proc.params.findIndex((p) => key(p[3]) === key(match[1])) : position;
    if (slot < 0 || bound.has(slot)) throw Error(proc.name + " invalid argument " + expression);
    bound.set(slot, match?.[2] ?? expression);
  }
  proc.params.forEach((p, i) => {
    const supplied = bound.get(i),
      value = supplied || p?.[5];
    if (!p || (!supplied && !p[1])) throw Error(proc.name + " argument " + (i + 1));
    const name = key(p[3]);
    frame[name] = !value ? "" : /^range$/i.test(p[4]) ? range(value, ctx) : evaluate(value, ctx);
    // Alias live caller slots, so two ByRef arguments pointing to the
    // same variable see each other's updates, including nested calls.
    if (
      supplied &&
      !/^byval$/i.test(p[2]) &&
      /^\w+$/.test(supplied) &&
      !/^(true|false|\d+)$/i.test(supplied) &&
      Object.hasOwn(caller, key(supplied))
    ) {
      const slot = key(supplied);
      Object.defineProperty(frame, name, {
        enumerable: true,
        configurable: true,
        get: () => caller[slot],
        set: (v) => {
          caller[slot] = v;
        },
      });
    }
  });
  ctx.depth++;
  ctx.variables = frame;
  try {
    execute(proc.lines, ctx);
  } finally {
    ctx.variables = caller;
    ctx.depth--;
  }
  return frame[proc.name] ?? "";
}
