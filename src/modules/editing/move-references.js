import { qualifyMovedNames } from "../formula/named-references.js";
import { transformReferences } from "../formula/reference-transform.js";
import { formulaReferenceTokensInText } from "../formula/dialogs-and-names.js";
import { columnName, columnNumber } from "../ui/help-and-utilities.js";
import { quoteSheetNameForFormula } from "../ui/ribbon-and-links.js";
import { unquoteSheetName } from "../workbook/formulas-and-sheet-tabs.js";

function movedArea(body, { from, to, transpose }) {
  const result = [];
  for (const address of body.split(":")) {
    const m = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/i.exec(address);
    if (!m) return null;
    const row = Number(m[4]),
      col = columnNumber(m[2]);
    // A partially touched rectangular reference still names its original
    // area. A move redirects a complete area, regardless of $ markers.
    if (row < from.top || row > from.bottom || col < from.left || col > from.right) return null;
    const dr = row - from.top,
      dc = col - from.left;
    const x = to.left + (transpose ? dr : dc);
    const y = to.top + (transpose ? dc : dr);
    result.push(m[1] + columnName(x) + m[3] + y);
  }
  return result.join(":");
}

export function moveFormulaReferences(formula, move, owner, carried = false) {
  const { from, to, sourceName, targetName } = move;
  const originalOwner = carried ? from.sheetIndex : owner;
  const result = transformReferences(formula, formulaReferenceTokensInText(formula), (token) => {
    const local = !token.sheetToken;
    const source = local
      ? originalOwner === from.sheetIndex
      : unquoteSheetName(token.sheetToken).toLowerCase() === sourceName.toLowerCase();
    if (!source) return token.text;
    const moved = movedArea(token.body, move);
    if (!moved && !(local && carried && owner !== originalOwner)) return token.text;
    const nextIndex = moved ? to.sheetIndex : from.sheetIndex;
    const prefix =
      nextIndex === owner && (local || from.sheetIndex !== to.sheetIndex)
        ? ""
        : quoteSheetNameForFormula(moved ? targetName : sourceName) + "!";
    return prefix + (moved || token.body);
  });
  return carried && owner !== originalOwner
    ? qualifyMovedNames(result, quoteSheetNameForFormula(sourceName) + "!", move.localNames)
    : result;
}
