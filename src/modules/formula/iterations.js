// HyperFormula marks cycles before evaluation. Reduce just the strongly
// connected components to scalar inputs in this transient graph. Rebuild
// from the unchanged source cells on edit so a broken cycle is detached.
const outcomes = new WeakMap();
const id = (a) => a.sheet + ":" + a.row + ":" + a.col;
export function iterationStatus(hf, address) {
  return outcomes.get(hf)?.get(id(address));
}
// Postorder on the transposed graph puts each component's dependencies
// ahead of its consumers. Neither pass consumes the JS call stack.
export function cycleComponents(nodes) {
  const reverse = new Map(),
    order = [],
    seen = new Set(),
    result = [];
  for (const n of nodes.values()) reverse.set(n, []);
  for (const n of nodes.values()) for (const child of n.deps) reverse.get(child).push(n);
  for (const start of nodes.values()) {
    if (seen.has(start)) continue;
    seen.add(start);
    const stack = [{ node: start, i: 0 }];
    while (stack.length) {
      const frame = stack.at(-1),
        links = reverse.get(frame.node);
      if (frame.i === links.length) {
        order.push(stack.pop().node);
        continue;
      }
      const child = links[frame.i++];
      if (!seen.has(child)) {
        seen.add(child);
        stack.push({ node: child, i: 0 });
      }
    }
  }
  seen.clear();
  while (order.length) {
    const start = order.pop();
    if (seen.has(start)) continue;
    const group = [],
      stack = [start];
    while (stack.length) {
      const n = stack.pop();
      if (seen.has(n)) continue;
      seen.add(n);
      group.push(n);
      for (const child of n.deps) stack.push(child);
    }
    if (group.length > 1 || start.deps.has(start)) result.push(group);
  }
  return result;
}
const scalar = (value) => Number.isFinite(value) || typeof value === "string" || typeof value === "boolean";
const literal = (value) => (typeof value === "string" ? "'" + value : value);
// Iterations only need edges between candidate cycle cells. Expanding an
// entire column through the range-vertex graph visits every ordinary input
// and repeatedly visits overlapping prefixes. Index just the candidates.
export function connectIterationRanges(nodes, precedents) {
  const sheets = new Map(),
    ranges = new Map();
  for (const n of nodes.values()) {
    const key = n.at.sheet;
    if (!sheets.has(key)) sheets.set(key, []);
    sheets.get(key).push(n);
  }
  for (const list of sheets.values()) list.sort((a, b) => a.at.row - b.at.row || a.at.col - b.at.col);
  for (const n of nodes.values())
    for (const ref of precedents(n.at)) {
      if (!ref.start) {
        const dep = nodes.get(id(ref));
        if (dep) n.deps.add(dep);
        continue;
      }
      const { start, end } = ref;
      const key = id(start) + "-" + id(end);
      let found = ranges.get(key);
      if (!found) {
        found = [];
        const list = sheets.get(start.sheet) || [];
        let lo = 0,
          hi = list.length;
        while (lo < hi) {
          const mid = Math.floor((lo + hi) / 2);
          if (list[mid].at.row < start.row) lo = mid + 1;
          else hi = mid;
        }
        for (let i = lo; i < list.length && list[i].at.row <= end.row; i++) {
          const other = list[i];
          if (other.at.col >= start.col && other.at.col <= end.col) found.push(other);
        }
        ranges.set(key, found);
      }
      for (const dep of found) n.deps.add(dep);
    }
}

// calculateFormula() always parses relative to A1. Parse once at the
// original address so ROW, COLUMN and computed references keep their origin.
function step(hf, n) {
  const compiled = (n.compiled ??= hf._parser.parse(n.formula, n.at));
  if (compiled.errors.length) throw Error("Invalid iterative formula");
  const value = hf.evaluator.runAndForget(compiled.ast, n.at, compiled.dependencies);
  return hf._exporter.exportScalarOrRange(value);
}
export function iterateFormulas(hf, model) {
  const calc = model.calcProperties;
  if (!calc?.iterate) return;
  const nodes = new Map(),
    result = new Map();
  outcomes.set(hf, result);
  for (const sheet of model.sheets) {
    const sheetId = hf.getSheetId(sheet.name);
    for (const c of Object.values(sheet.cells)) {
      if (!c.formula) continue;
      const at = { sheet: sheetId, row: c.row - 1, col: c.col - 1 };
      if (hf.getCellValue(at)?.type !== "CYCLE") continue;
      nodes.set(id(at), {
        at,
        formula: hf.getCellFormula(at),
        deps: new Set(),
        value: scalar(c.cached) ? c.cached : 0,
      });
    }
  }
  connectIterationRanges(nodes, (at) => hf.getCellPrecedents(at));
  for (const group of cycleComponents(nodes)) {
    const put = (n, v) => hf.setCellContents(n.at, [[v]]);
    hf.batch(() => group.forEach((n) => put(n, literal(n.value))));
    let ok = false;
    try {
      outer: for (let i = 0; i < (calc.iterateCount ?? 100); i++) {
        let delta = 0;
        for (const n of group) {
          const value = step(hf, n);
          if (!scalar(value)) break outer;
          if (n.value !== value) {
            const change =
              Number.isFinite(value) && Number.isFinite(n.value) ? Math.abs(n.value - value) : Infinity;
            delta = Math.max(delta, change);
            put(n, literal(value));
          }
          n.value = value;
        }
        if (delta <= (calc.iterateDelta ?? 0.001)) {
          ok = true;
          break;
        }
      }
    } catch {
      ok = false;
    }
    for (const n of group) {
      result.set(id(n.at), ok ? "converged" : "failed");
      if (!ok) put(n, "=#NUM!");
    }
  }
}
