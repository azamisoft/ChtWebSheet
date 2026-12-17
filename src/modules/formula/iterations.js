// HyperFormula marks cycles before evaluation. Reduce just the strongly
// connected components to numeric inputs in this transient graph. Rebuild
// from the unchanged source cells on edit so a broken cycle is detached.
const outcomes = new WeakMap();
const id = (a) => a.sheet + ":" + a.row + ":" + a.col;
export function iterationStatus(hf, address) {
  return outcomes.get(hf)?.get(id(address));
}
function components(nodes) {
  let serial = 0;
  const active = [],
    groups = [];
  function visit(n) {
    n.low = n.index = ++serial;
    n.active = true;
    active.push(n);
    for (const dep of n.deps) {
      if (!dep.index) {
        visit(dep);
        n.low = Math.min(n.low, dep.low);
      } else if (dep.active) n.low = Math.min(n.low, dep.index);
    }
    if (n.index !== n.low) return;
    const group = [];
    do {
      const curr = active.pop();
      curr.active = false;
      group.push(curr);
    } while (group.at(-1) !== n);
    if (group.length > 1 || n.deps.has(n)) groups.push(group.reverse());
  }
  for (const n of nodes.values()) if (!n.index) visit(n);
  return groups;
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
        value: Number.isFinite(c.cached) ? c.cached : 0,
      });
    }
  }
  for (const n of nodes.values()) {
    const stack = hf.getCellPrecedents(n.at);
    while (stack.length) {
      const ref = stack.pop();
      if (ref.start) stack.push(...hf.getCellPrecedents(ref));
      else if (nodes.has(id(ref))) n.deps.add(nodes.get(id(ref)));
    }
  }
  for (const group of components(nodes)) {
    const put = (n, v) => hf.setCellContents(n.at, [[v]]);
    hf.batch(() => group.forEach((n) => put(n, n.value)));
    let ok = false;
    try {
      outer: for (let i = 0; i < (calc.iterateCount ?? 100); i++) {
        let delta = 0;
        for (const n of group) {
          const value = hf.calculateFormula(n.formula, n.at.sheet);
          if (!Number.isFinite(value)) break outer;
          delta = Math.max(delta, Math.abs(n.value - value));
          if (n.value !== value) put(n, value);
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
