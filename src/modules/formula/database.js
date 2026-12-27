// Database functions consume typed cells. A quoted field is always a label,
// even when the label happens to look like a number.
import { CellError, EmptyValue, ErrorType, SimpleRangeValue } from "hyperformula";
import { EXCEL_MAX_COLS, EXCEL_MAX_ROWS } from "../../app-core.js";
import { observeReference, observePredicate, unverifiedCalculation, withReferenceOwner, referenceOwner } from "./calculation-state.js";
import {
  webSheetFormulaCriteriaMatcher as match,
  webSheetFormulaRawValue as raw,
  webSheetFormulaVariance as variance,
} from "./calculations.js";

const bad = () => new CellError(ErrorType.VALUE);
const blank = (value) => value === EmptyValue || value == null;
const key = (v) => (blank(v) ? "" : String(raw(v)).toUpperCase());
const scalar = (v) => raw(v instanceof SimpleRangeValue ? v.data[0]?.[0] : v);

// Each predicate is evaluated at its original position translated by the
// record offset. Keep absolute addresses fixed. The engine already tracks
// the database itself and the original criteria range. Add edges to any
// additional cells the translated references can read.
function observeCriteria(plugin, at, node, origin, rows, source) {
  if (!node) return true;
  // An ARRAY node has a list of rows, each a list of expressions. Walk
  // every member, including references inside a function in an array.
  if (Array.isArray(node)) return node.every((n) => observeCriteria(plugin, at, n, origin, rows, source));
  if (node.type === "COLUMN_RANGE" || node.type === "ROW_RANGE") {
    const columns = node.type === "COLUMN_RANGE";
    const axis = columns ? "col" : "row";
    const resolve = columns ? "toSimpleColumnAddress" : "toSimpleRowAddress";
    const last = { ...origin, row: origin.row + rows - 1 };
    const points = [node.start, node.end].flatMap((p) => [p[resolve](origin), p[resolve](last)]);
    const sheet = points[0].sheet;
    const start = Math.min(...points.map((p) => p[axis]));
    const end = Math.max(...points.map((p) => p[axis]));
    if (points.some((p) => p.sheet !== sheet) || start < 0 || end >= (columns ? EXCEL_MAX_COLS : EXCEL_MAX_ROWS))
      return false;
    const anchor = { sheet, col: 0, row: 0, [axis]: start };
    const size = end - start + 1;
    observeReference(plugin.dependencyGraph, at, anchor, columns ? Infinity : size, columns ? size : Infinity);
    return true;
  }
  if (node.type === "CELL_REFERENCE" || node.type === "CELL_RANGE") {
    const a = node.reference || node.start,
      b = node.end || a;
    const last = { ...origin, row: origin.row + rows - 1 };
    const points = [
      a.toSimpleCellAddress(origin),
      b.toSimpleCellAddress(origin),
      a.toSimpleCellAddress(last),
      b.toSimpleCellAddress(last),
    ];
    const start = {
      sheet: points[0].sheet,
      row: Math.min(...points.map((p) => p.row)),
      col: Math.min(...points.map((p) => p.col)),
    };
    const bottom = Math.max(...points.map((p) => p.row)),
      right = Math.max(...points.map((p) => p.col));
    if (
      points.some((p) => p.sheet !== start.sheet) ||
      start.row < 0 ||
      bottom >= EXCEL_MAX_ROWS ||
      start.col < 0 ||
      right >= EXCEL_MAX_COLS
    )
      return false;
    if (
      source &&
      start.sheet === source.start.sheet &&
      start.row >= source.start.row &&
      start.col >= source.start.col &&
      bottom <= source.end.row &&
      right <= source.end.col
    )
      return true;
    if (points[0].row !== points[2].row || points[1].row !== points[3].row)
      observeReference(plugin.dependencyGraph, at, start, bottom - start.row + 1, right - start.col + 1);
    return true;
  }
  return (
    (node.args || []).every((n) => observeCriteria(plugin, at, n, origin, rows, source)) &&
    [node.left, node.right, node.expression].every(
      (n) => !n || observeCriteria(plugin, at, n, origin, rows, source),
    )
  );
}

function predicate(plugin, ctx, criteria, r, c, db) {
  const origin = criteria.range?.start;
  if (!origin) return bad();
  const addr = { sheet: origin.sheet, row: origin.row + r, col: origin.col + c };
  const owner = referenceOwner(plugin.dependencyGraph, ctx.formulaAddress);
  observePredicate(plugin.dependencyGraph, owner, addr);
  let expr = plugin.dependencyGraph.getCell(addr)?.formula;
  if (!expr) return bad();
  // The stored predicate may have graph-only edges for its first record.
  // Each virtual record needs its own addresses, never those cached edges.
  while (expr.procedureName === "CWSTRACK" || expr.procedureName === "CWSCELL") expr = expr.args[0];
  if (!observeCriteria(plugin, owner, expr, addr, db.height() - 1, db.range)) {
    unverifiedCalculation(plugin.dependencyGraph, owner);
    return bad();
  }
  return (_, index) => {
    const result = withReferenceOwner(plugin.dependencyGraph, owner, () =>
      plugin.evaluateAst(expr, { ...ctx, formulaAddress: { ...addr, row: addr.row + index } }),
    );
    if (result instanceof CellError) return result;
    // A scalar reducer can consume an array, but a predicate returning
    // multiple answers has no verified Boolean per record.
    if (result instanceof SimpleRangeValue) unverifiedCalculation(plugin.dependencyGraph, owner);
    if (typeof result !== "boolean") return bad();
    return result;
  };
}

function compile(plugin, ctx, db, criteria, headers) {
  const [labels, ...rows] = criteria.data;
  const columns = labels.map((h) => (blank(h) ? -1 : headers.indexOf(key(h))));
  const tests = [];
  for (const [i, row] of rows.entries()) {
    const all = [];
    for (const [j, cell] of row.entries()) {
      if (blank(cell) || cell === "") continue;
      const col = columns[j];
      if (col < 0) {
        const fn = predicate(plugin, ctx, criteria, i + 1, j, db);
        if (fn instanceof CellError) return fn;
        all.push(fn);
      } else {
        if (cell instanceof CellError) return cell;
        // Unqualified text has prefix semantics only in database criteria.
        const test = match(cell, { database: true });
        all.push((record) => test(record[col]));
      }
    }
    tests.push(all);
  }
  return (record, index) => {
    for (const group of tests) {
      let accepted = true;
      for (const test of group) {
        const ok = test(record, index);
        if (ok instanceof CellError) return ok;
        if (!ok) {
          accepted = false;
          break;
        }
      }
      if (accepted) return true;
    }
    return false;
  };
}

function aggregate(fn, values) {
  if (fn === "DGET") {
    if (values.length > 1) return new CellError(ErrorType.NUM);
    if (!values.length) return bad();
    return blank(values[0]) ? 0 : values[0];
  }
  if (fn === "DCOUNTA") return values.filter((v) => !blank(v)).length;
  const numbers = [];
  for (const v of values) {
    if (v instanceof CellError && fn !== "DCOUNT") return v;
    if (Number.isFinite(v)) numbers.push(v);
  }
  switch (fn) {
    case "DCOUNT":
      return numbers.length;
    case "DSUM":
      return numbers.reduce((a, n) => a + n, 0);
    case "DAVERAGE":
      return numbers.length
        ? numbers.reduce((a, n) => a + n, 0) / numbers.length
        : new CellError(ErrorType.DIV_BY_ZERO);
    case "DMIN":
      return numbers.length ? numbers.reduce((a, n) => Math.min(a, n)) : 0;
    case "DMAX":
      return numbers.length ? numbers.reduce((a, n) => Math.max(a, n)) : 0;
    case "DPRODUCT":
      return numbers.length ? numbers.reduce((a, n) => a * n, 1) : 0;
    case "DVAR":
    case "DVARP":
    case "DSTDEV":
    case "DSTDEVP": {
      const result = variance(numbers, !fn.endsWith("P"));
      return result instanceof CellError || fn.startsWith("DVAR") ? result : Math.sqrt(result);
    }
    default:
      return bad();
  }
}

export function databaseFunction(plugin, ast, ctx) {
  const fn = ast.procedureName;
  if (ast.args.length !== 3) return new CellError(ErrorType.NA);
  const [source, selector, filter] = ast.args;
  const db = plugin.evaluateAst(source, ctx),
    criteria = plugin.evaluateAst(filter, ctx);
  if (db instanceof CellError) return db;
  if (criteria instanceof CellError) return criteria;
  if (
    !(db instanceof SimpleRangeValue) ||
    db.height() < 2 ||
    !(criteria instanceof SimpleRangeValue) ||
    criteria.height() < 2
  )
    return bad();
  const headers = db.data[0].map(key);
  const omitted = selector.type === "EMPTY" && (fn === "DCOUNT" || fn === "DCOUNTA");
  let column;
  if (!omitted) {
    const field = scalar(plugin.evaluateAst(selector, ctx));
    if (field instanceof CellError) return field;
    column =
      typeof field === "string" ? headers.indexOf(key(field)) : Number.isInteger(field) ? field - 1 : -1;
    if (column < 0 || column >= headers.length) return bad();
  }
  const test = compile(plugin, ctx, db, criteria, headers);
  if (test instanceof CellError) return test;
  const values = [];
  for (let i = 1; i < db.height(); i++) {
    const row = db.data[i],
      ok = test(row, i - 1);
    if (ok instanceof CellError) return ok;
    if (ok) values.push(omitted ? 1 : raw(row[column]));
  }
  return aggregate(fn, values);
}
