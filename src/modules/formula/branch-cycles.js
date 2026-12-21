import { ErrorType } from "hyperformula";
import { deferResultReads } from "./reference-compiler.js";

// HyperFormula creates graph edges before a condition can choose a result.
// Only revisit actual cycles. In those formulas turn result-arm addresses
// into runtime reads, leaving selectors, strings and the XLSX source alone.
const conditional = /\b(?:IF|CHOOSE|IFERROR|IFNA)\s*\(/i;

export function resolveBranchCycles(hf, model, edited) {
  // An ordinary incremental edit cannot introduce a new static cycle
  // unless the edited cell itself is part of it.
  if (edited) {
    const sheet = hf.getSheetId(edited.sheet.name);
    if (sheet == null) return;
    const at = { sheet, row: edited.row - 1, col: edited.col - 1 };
    if (hf.getCellValue(at)?.type !== ErrorType.CYCLE) return;
  }
  const changes = [];
  for (const tab of model.sheets) {
    const sheet = hf.getSheetId(tab.name);
    if (sheet == null) continue;
    for (const cell of Object.values(tab.cells)) {
      if (!cell.formula || !conditional.test(cell.formula)) continue;
      const at = { sheet, row: cell.row - 1, col: cell.col - 1 };
      if (hf.getCellValue(at)?.type !== ErrorType.CYCLE) continue;
      const source = hf.getCellFormula(at);
      // The tracker already knows how to detach a runtime cycle.
      if (!source || /^=CWSTRACK\(/i.test(source)) continue;
      const lazy = deferResultReads(source);
      if (lazy !== source) changes.push([at, lazy]);
    }
  }
  if (changes.length)
    hf.batch(() => {
      for (const [at, formula] of changes) hf.setCellContents(at, [[formula]]);
    });
}
