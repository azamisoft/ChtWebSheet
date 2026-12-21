// Dependencies discovered while evaluating a text address belong to one
// HyperFormula instance. Never put private dependency expressions in cells.

const runs = new WeakMap();
const id = (a) => a.sheet + ":" + a.row + ":" + a.col;
function run(graph) {
  if (!runs.has(graph))
    runs.set(graph, { pending: new Map(), bound: new Map(), invalid: new Map(), affected: null });
  return runs.get(graph);
}
function column(col) {
  let result = "";
  for (let n = col + 1; n; n = Math.floor((n - 1) / 26))
    result = String.fromCharCode(65 + ((n - 1) % 26)) + result;
  return result;
}
const label = (r, c) => column(c) + (r + 1);
// Formula addresses used for relative translation are virtual while a
// database predicate runs. Attach its runtime reads to the real D-function
// instead. The interpreter may create fresh contexts for nested calls.
export function withReferenceOwner(graph, owner, evaluate) {
  const tracker = run(graph);
  const previous = tracker.owner;
  tracker.owner = previous ?? owner;
  try {
    return evaluate();
  } finally {
    tracker.owner = previous;
  }
}

export function referenceOwner(graph, at) {
  return runs.get(graph)?.owner ?? at;
}

export function observeReference(graph, at, start, h, w) {
  // A scalar named expression has no editable worksheet address.
  if (at.sheet < 0) return false;
  const tracker = run(graph),
    key = id(at);
  let entry = tracker.pending.get(key);
  if (!entry) tracker.pending.set(key, (entry = { at, refs: new Set() }));
  const prefix =
    start.sheet === at.sheet
      ? ""
      : "'" + graph.sheetMapping.getSheetName(start.sheet).replaceAll("'", "''") + "'!";
  // Keep full axes open. A later edit can populate a previously unused
  // column of a translated row (or a new row in a referenced column).
  if (h === Infinity || w === Infinity) {
    const ref = prefix + (h === Infinity
      ? column(start.col) + ":" + column(start.col + w - 1)
      : (start.row + 1) + ":" + (start.row + h));
    entry.refs.add(ref);
    return tracker.bound.get(key)?.refs.has(ref) ?? false;
  }
  const end = h === 1 && w === 1 ? "" : ":" + label(start.row + h - 1, start.col + w - 1);
  entry.refs.add(prefix + label(start.row, start.col) + end);
}

// The cell supplies only the *name*. A compiled workbook definition can
// depend on selector cells as well as its current rectangle. Install that
// expression as a graph argument and resolve its address on the next pass.
// Never parse formula text supplied by an INDIRECT argument.
export function observeNamedReference(graph, at, expression, resolve) {
  if (at.sheet < 0) return;
  const tracker = run(graph), key = id(at);
  let entry = tracker.pending.get(key);
  if (!entry) tracker.pending.set(key, (entry = { at, refs: new Set() }));
  entry.names ??= new Set();
  entry.names.add(expression);
  const binding = tracker.bound.get(key);
  const index = binding?.names?.get(expression);
  const node = binding?.args?.[index];
  if (!node || binding.resolving.has(expression)) return;
  binding.resolving.add(expression);
  try {
    return resolve(node);
  } finally {
    binding.resolving.delete(expression);
  }
}

export function registerTracking(Plugin, any) {
  Plugin.prototype.tracked = function (ast, context) {
    const at = context.formulaAddress,
      tracker = run(this.dependencyGraph);
    tracker.pending.set(id(at), { at, refs: new Set() });
    // Expose only the requested reference AST for this evaluation.
    // Evaluating unused arguments as data would also read unused errors.
    const binding = tracker.bound.get(id(at));
    if (!binding?.names) return this.evaluateAst(ast.args[0], context);
    binding.args = ast.args;
    try {
      return this.evaluateAst(ast.args[0], context);
    } finally {
      delete binding.args;
    }
  };
  return {
    method: "tracked",
    parameters: [any],
    repeatLastArgs: 1,
    vectorizationForbidden: true,
    isVolatile: true,
  };
}

// The numeric result is insufficient for metadata dependencies. Retain
// the identity actually seen by each reader, separate from both its
// result and the cache we later serialize. Never persist these receipts.
export function observeFormulaIdentity(graph, at, ast, ref, text) {
  if (!ref || !graph || !at) return;
  const tracker = run(graph);
  tracker.identities ??= new Map();
  const key = id(at);
  if (!tracker.identities.has(key)) tracker.identities.set(key, new Map());
  tracker.identities.get(key).set(ast, {
    sheet: ref.sheet, key: ref.row + ":" + ref.col, text,
    observed: text ? ref.cell?.formula || "" : !!ref.cell?.formula,
  });
}

// A criterion expression is run for each record. Two different expressions
// can return the same first-row Boolean and therefore cause no normal
// dependency notification. Invalidate just the formulas using that predicate.
export function observePredicate(graph, reader, source) {
  const tracker = run(graph);
  tracker.predicates ??= new Map();
  let readers = tracker.predicates.get(id(source));
  if (!readers) tracker.predicates.set(id(source), readers = new Map());
  readers.set(id(reader), reader);
  tracker.sourcesByReader ??= new Map();
  let sources = tracker.sourcesByReader.get(id(reader));
  if (!sources) tracker.sourcesByReader.set(id(reader), sources = new Set());
  sources.add(id(source));
}

function forgetPredicates(tracker, key) {
  if (!tracker?.predicates) return;
  for (const source of tracker.sourcesByReader.get(key) || []) {
    const readers = tracker.predicates.get(source);
    readers.delete(key);
    if (!readers.size) tracker.predicates.delete(source);
  }
  tracker.sourcesByReader.delete(key);
  tracker.refresh?.delete(key);
}

// Runtime uncertainty is tied to one evaluation. Keep it separate from
// permanently unknown calls and non-converging dynamic dependencies.
export function unverifiedCalculation(graph, at) {
  const tracker = run(graph);
  tracker.unverified ??= new Map();
  tracker.unverified.set(id(at), at);
  tracker.affected = null;
}

export function resetFormulaReads(graph, at) {
  const tracker = runs.get(graph);
  tracker?.identities?.delete(id(at));
  forgetPredicates(tracker, id(at));
  if (tracker?.unverified?.delete(id(at))) tracker.affected = null;
}

export function formulaReadsCurrent(hf, at) {
  const reads = runs.get(hf?.dependencyGraph)?.identities?.get(id(at));
  if (!reads) return true;
  for (const {sheet, key, text, observed} of reads.values()) {
    const formula = sheet.cells[key]?.formula || "";
    if ((text ? formula : !!formula) !== observed) return false;
  }
  return true;
}

export function forgetCalculation(hf, at) {
  const state = runs.get(hf?.dependencyGraph);
  if (!state) return;
  if (state.validated) state.edits.set(id(at), at);
  const key = id(at);
  const readers = state.predicates?.get(key);
  if (readers) {
    state.refresh ??= new Map();
    for (const [k, reader] of readers) state.refresh.set(k, reader);
  }
  forgetPredicates(state, key);
  state.identities?.delete(key);
  state.pending.delete(key);
  state.bound.delete(key);
  state.invalid.delete(key);
  state.unverified?.delete(key);
  state.affected = null;
}

export function settleReferences(hf) {
  const graph = hf.dependencyGraph,
    tracker = runs.get(graph);
  if (!tracker) return;
  tracker.affected = null;
  if (tracker.refresh?.size) {
    const readers = [...tracker.refresh.values()];
    tracker.refresh.clear();
    hf.batch(() => {
      for (const at of readers) {
        const formula = hf.getCellFormula(at);
        if (!formula) continue;
        // A scalar database call can be the root without a CWSCELL wrapper.
        resetFormulaReads(graph, at);
        hf.setCellContents(at, [[formula]]);
      }
    });
  }
  // A cyclic vertex is not evaluated, so a selector edit cannot clear its
  // former edge by itself. Detach only the cyclic runtime edges and let
  // the original formulas discover their current targets again.
  const cyclic = [];
  for (const [key, item] of tracker.bound) {
    if (item.signature && hf.getCellValue(item.at)?.type === "CYCLE") {
      cyclic.push(item);
      tracker.bound.delete(key);
      tracker.pending.delete(key);
    }
  }
  if (cyclic.length)
    hf.batch(() => {
      for (const { at, source } of cyclic) hf.setCellContents(at, [[source]]);
    });
  const seen = new Map();
  while (tracker.pending.size) {
    const pending = tracker.pending;
    tracker.pending = new Map();
    const changes = [];
    for (const [key, { at, refs, names }] of pending) {
      const previous = tracker.bound.get(key);
      const ordered = [...refs].sort();
      const expressions = names ? [...names].sort() : [];
      const signature = ordered.concat(expressions).join(",");
      if ((previous?.signature ?? "") === signature) continue;
      const source = previous?.source ?? hf.getCellFormula(at);
      if (!source) continue;
      if (!seen.has(key)) seen.set(key, new Set());
      if (seen.get(key).has(signature)) {
        tracker.invalid.set(key, at);
        continue;
      }
      seen.get(key).add(signature);
      const binding = { source, signature, at, refs };
      if (expressions.length) {
        // Argument zero is the original formula, followed by range edges.
        binding.names = new Map(expressions.map((ref, i) => [ref, ordered.length + i + 1]));
        binding.resolving = new Set();
      }
      tracker.bound.set(key, binding);
      changes.push([at, signature ? "=CWSTRACK(" + source.slice(1) + "," + signature + ")" : source]);
    }
    if (!changes.length) break;
    hf.batch(() => {
      for (const [at, formula] of changes) hf.setCellContents(at, [[formula]]);
    });
  }
}

// Inspect parsed calls once per edited graph, not the displayed error
// strings. IFERROR can mask missing function implementations in precedents.
function hasUnknownCall(node, registered, scope) {
  if (!node || typeof node !== "object") return false;
  // Array literals contain rows of expressions. Inspect each member before
  // trusting an aggregate or its IFERROR / IFNA dependents.
  if (Array.isArray(node)) return node.some((entry) => hasUnknownCall(entry, registered, scope));
  const name = node.procedureName,
    args = node.args || [];
  if (name === "CWSNAMED" || name === "CWSINVOKE") {
    const named = new Set(scope);
    named.add(args[0]?.value?.toUpperCase());
    if (hasUnknownCall(args[1], registered, named)) return true;
    return args.slice(2).some((arg) => hasUnknownCall(arg, registered, scope));
  }
  if (name === "LET" || name === "LAMBDA") {
    const local = new Set(scope);
    for (let i = 0; i < args.length - 1; i += name === "LET" ? 2 : 1) {
      if (name === "LET" && hasUnknownCall(args[i + 1], registered, local)) return true;
      local.add(args[i]?.expressionName?.toUpperCase().replace(/^_XLOP\./, ""));
    }
    return hasUnknownCall(args.at(-1), registered, local);
  }
  if (name && !registered.has(name) && !scope?.has(name)) return true;
  return (
    args.some((arg) => hasUnknownCall(arg, registered, scope)) ||
    hasUnknownCall(node.left, registered, scope) ||
    hasUnknownCall(node.right, registered, scope) ||
    hasUnknownCall(node.expression, registered, scope)
  );
}

function auditCalls(hf, model, tracker) {
  tracker.registered ??= new Set(hf.getRegisteredFunctionNames());
  const check = (at) => {
    if (hasUnknownCall(hf.dependencyGraph.getCell(at)?.formula, tracker.registered))
      tracker.invalid.set(id(at), at);
  };
  if (tracker.validated) {
    for (const at of tracker.edits.values()) check(at);
    tracker.edits.clear();
    return;
  }
  for (const sheet of model.sheets) {
    const sheetId = hf.getSheetId(sheet.name);
    if (sheetId == null) continue;
    for (const cell of Object.values(sheet.cells)) {
      if (cell.formula?.includes("(")) check({ sheet: sheetId, row: cell.row - 1, col: cell.col - 1 });
    }
  }
  tracker.edits = new Map();
  tracker.validated = true;
}

// Projected values have no formula edge back to their master in the
// engine. Retain the rectangles, not a second copy of the derived cells.
export function setSpillDependencies(hf, rectangles) {
  const tracker = run(hf.dependencyGraph);
  tracker.spills = rectangles;
  tracker.affected = null;
}

export function trustedCalculation(hf, at, model) {
  const tracker = run(hf.dependencyGraph);
  if (!tracker.validated || tracker.edits.size) auditCalls(hf, model, tracker);
  if (!tracker.invalid.size && !tracker.unverified?.size) return true;
  if (!tracker.affected) {
    const pending = [...tracker.invalid.values(), ...(tracker.unverified?.values() ?? [])],
      visited = new Set();
    for (const address of pending) {
      const key = address.start ? id(address.start) + "-" + id(address.end) : id(address);
      if (visited.has(key)) continue;
      visited.add(key);
      const spill = tracker.spills?.get(key);
      if (spill) {
        for (let row = 0; row < spill.height; row++) {
          for (let col = 0; col < spill.width; col++) {
            if (row || col) pending.push({sheet: address.sheet, row: address.row + row, col: address.col + col});
          }
        }
      }
      for (const dependent of hf.getCellDependents(address)) pending.push(dependent);
    }
    tracker.affected = visited;
  }
  return !tracker.affected.has(id(at));
}
