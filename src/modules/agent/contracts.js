import { normalizeSemantic } from "../../rag-export/recognition.js";
import { createBlankSheet } from "../ui/sheet-protection-and-translation.js";
import { registerExcelMatch } from "../formula/plugin.js";
import { declaredTableRanges, withDeclaredTableRanges } from "./declared-table-ranges.js";
// Feature module; shared bindings are imported explicitly.
import {
  CWS_AGENT_CONTRACT_RANGE_OPS,
  CWS_AGENT_MAX_COLUMN_WIDTH,
  CWS_AGENT_MAX_FORMAT_CELLS,
  CWS_AGENT_MAX_OPS,
  CWS_AGENT_MAX_ROW_HEIGHT,
  CWS_AGENT_MAX_WORKBOOK_TEMPLATE_CELLS,
  CWS_AGENT_MAX_WORKBOOK_TEMPLATE_SHEETS,
  CWS_AGENT_MIN_COLUMN_WIDTH,
  CWS_AGENT_MIN_ROW_HEIGHT,
  CWS_AGENT_PROGRESSIVE_PREVIEW_DELAY_MS,
  EXCEL_MAX_COLS,
  EXCEL_MAX_ROWS,
  HyperFormula,
  WEBSHEET_FORMULA_TRANSLATIONS,
  WebSheetFormulaPlugin,
  cellStyleInternPools,
  cwsAgentOperationSources,
  state,
} from "../../app-core.js";
import {
  cwsAgentBorderPreset,
  cwsAgentCellValue,
  cwsAgentColumnValue,
  cwsAgentMatrixValues,
  cwsAgentNumberFormat,
  cwsAgentNumberFormatLabel,
  cwsAgentPlainObject,
  cwsAgentPositiveInteger,
  cwsAgentRangeForOp,
  cwsAgentSheetIndexForOp,
  cwsAgentSortKeyColumn,
  cwsAgentSortRangeForOp,
  cwsAgentSparklineAxis,
  cwsAgentSparklineSourceRangeForOp,
  cwsAgentSparklineType,
  cwsAgentStylePatch,
  normalizeCwsAgentActivateSheetOp,
  normalizeCwsAgentAddShapeOp,
  normalizeCwsAgentAddSheetOp,
  normalizeCwsAgentAdvancedFilterOp,
  normalizeCwsAgentAppendCommentOp,
  normalizeCwsAgentAutoFitColumnsOp,
  normalizeCwsAgentAutoFitRowsOp,
  normalizeCwsAgentClearAutoFilterOp,
  normalizeCwsAgentClearCommentOp,
  normalizeCwsAgentClearDataValidationOp,
  normalizeCwsAgentClearFilterCriteriaOp,
  normalizeCwsAgentClearFreezePanesOp,
  normalizeCwsAgentClearHeaderFooterOp,
  normalizeCwsAgentClearHyperlinkOp,
  normalizeCwsAgentClearNamedRangeOp,
  normalizeCwsAgentClearNoteOp,
  normalizeCwsAgentClearPrintAreaOp,
  normalizeCwsAgentClearPrintTitlesOp,
  normalizeCwsAgentClearQuickAnalysisOp,
  normalizeCwsAgentClearRangeOp,
  normalizeCwsAgentClearSubtotalsOp,
  normalizeCwsAgentColumnsOp,
  normalizeCwsAgentConsolidateOp,
  normalizeCwsAgentCopyMoveRangeOp,
  normalizeCwsAgentCreateChartOp,
  normalizeCwsAgentCreateForecastSheetOp,
  normalizeCwsAgentCreatePivotTableOp,
  normalizeCwsAgentCreateTableOp,
  normalizeCwsAgentDataTableOp,
  normalizeCwsAgentDeleteSheetOp,
  normalizeCwsAgentDuplicateSheetOp,
  normalizeCwsAgentFindReplaceOp,
  normalizeCwsAgentGoalSeekOp,
  normalizeCwsAgentHeaderHiddenOp,
  normalizeCwsAgentMergeCellsOp,
  normalizeCwsAgentMoveSheetOp,
  normalizeCwsAgentOutlineOp,
  normalizeCwsAgentPageBreakOp,
  normalizeCwsAgentProtectSheetOp,
  normalizeCwsAgentRemoveDuplicatesOp,
  normalizeCwsAgentRenameSheetOp,
  normalizeCwsAgentResetPageBreaksOp,
  normalizeCwsAgentRowsOp,
  normalizeCwsAgentSelectRangeOp,
  normalizeCwsAgentSetAutoFilterOp,
  normalizeCwsAgentSetColumnWidthOp,
  normalizeCwsAgentSetCommentOp,
  normalizeCwsAgentSetDataValidationOp,
  normalizeCwsAgentSetFilterCriteriaOp,
  normalizeCwsAgentSetFreezePanesOp,
  normalizeCwsAgentSetHeaderFooterOp,
  normalizeCwsAgentSetHyperlinkOp,
  normalizeCwsAgentSetNamedRangeOp,
  normalizeCwsAgentSetNoteOp,
  normalizeCwsAgentSetPageMarginsOp,
  normalizeCwsAgentSetPageOrientationOp,
  normalizeCwsAgentSetPageScaleOp,
  normalizeCwsAgentSetPageThemeOp,
  normalizeCwsAgentSetPaperSizeOp,
  normalizeCwsAgentSetPrintAreaOp,
  normalizeCwsAgentSetPrintOptionsOp,
  normalizeCwsAgentSetPrintTitlesOp,
  normalizeCwsAgentSetQuickAnalysisOp,
  normalizeCwsAgentSetQuickAnalysisTotalOp,
  normalizeCwsAgentSetRowHeightOp,
  normalizeCwsAgentSetShapeTextOp,
  normalizeCwsAgentExistingShapeEditOp,
  normalizeCwsAgentSetSheetViewOp,
  normalizeCwsAgentSetSubtotalOp,
  normalizeCwsAgentSheetTabColorOp,
  normalizeCwsAgentSheetVisibilityOp,
  normalizeCwsAgentTextToColumnsOp,
  normalizeCwsAgentUnmergeCellsOp,
  normalizeCwsAgentUnprotectSheetOp,
} from "./normalization.js";
import {
  applyCwsAgentOp,
  cwsAgentCellProtectionPatch,
  cwsAgentClampDimension,
  cwsAgentHeaderMode,
  cwsAgentParseCellAddress,
  cwsAgentParseRangeAddress,
  cwsAgentSortDirection,
} from "./operations.js";
import {
  uniqueSheetNameWithBase,
} from "../drawing/charts-and-insertion.js";
import {
  lineShapeSegmentsInSheetPixels,
} from "../drawing/transforms-and-connectors.js";
import {
  rangeToLabel,
  updateSelectionUi,
} from "../editing/pointers-and-formula-evaluation.js";
import {
  imageBoxToPixels,
  updateFormulaBarForSelection,
} from "../editing/selection-and-cell-text.js";
import {
  applyHistoryEntry,
  captureSheetsForHistory,
  cloneDefinedNames,
  cloneJsonLikeValue,
  cwsAgentCaptureWorkbookSheetsSnapshot,
  cwsAgentRestoreWorkbookSheetsSnapshot,
  pushHistory,
  restoreSheetsFromHistory,
} from "../editing/structure-and-history.js";
import {
  setStatus,
} from "../ui/help-and-utilities.js";
import {
  buildFormulaEngine,
  isSheetVisible,
  renderWorkbook,
} from "../workbook/formulas-and-sheet-tabs.js";
import {
  beginCwsAgentPreviewPersistence,
  currentWorkbookSnapshot,
  persistenceAvailable,
  scheduleWorkbookPersistence,
  writePersistedWorkbookSnapshot,
} from "../workbook/import-model.js";
import {
  compactSheetStyleOnlyCellsToStyleRanges,
} from "../workbook/saving-and-export.js";


function registerWebSheetFormulaPlugin() {
  if (typeof HyperFormula.getFunctionPlugin === "function" && HyperFormula.getFunctionPlugin("TEXTJOIN")) return;
  try {
    HyperFormula.registerFunctionPlugin(WebSheetFormulaPlugin, WEBSHEET_FORMULA_TRANSLATIONS);
    registerExcelMatch(HyperFormula);
  } catch (error) {
    console.warn("WebSheet formula plugin registration skipped:", error);
  }
}



function resetCellStyleInternPools() {
  cellStyleInternPools.css.clear();
  cellStyleInternPools.borderSide.clear();
  cellStyleInternPools.borders.clear();
}



function applyCwsAgentOps(ops = [], options = {}) {
  if (!Array.isArray(ops)) {
    throw new Error("Agent 操作が正しくありません。");
  }
  if (!state.model) {
    throw new Error("ブックが開かれていません。");
  }
  if (ops.length > CWS_AGENT_MAX_OPS) {
    throw new Error(`一度に適用できる Agent 操作は${CWS_AGENT_MAX_OPS}件までです。`);
  }

  if (!options.keepPreview) {
    clearCwsAgentPreview({ restore: true, quiet: true });
  }
  const normalizedOps = normalizeCwsAgentOpsBatch(ops, options);
  const declarations = declaredTableRanges();
  const results = withDeclaredTableRanges(declarations, () => normalizedOps.map((op) => applyCwsAgentOp(op)));
  validateCwsAgentAppliedBranchGeometry(normalizedOps, results);
  if (results.length) {
    setStatus(`CWS Agent: ${results.map((result) => result.address).join(", ")} を更新しました。`);
  }
  return { ok: true, applied: results.length, results };
}



function previewCwsAgentOps(ops = [], options = {}) {
  if (!Array.isArray(ops)) {
    throw new Error("Agent 操作が正しくありません。");
  }
  if (!state.model) {
    throw new Error("ブックが開かれていません。");
  }
  if (ops.length > CWS_AGENT_MAX_OPS) {
    throw new Error(`一度にプレビューできる Agent 操作は${CWS_AGENT_MAX_OPS}件までです。`);
  }

  clearCwsAgentPreview({ restore: true, quiet: true });
  let workbookSheetsBefore = cwsAgentOpsMayChangeSheetStructure(ops) ? cwsAgentCaptureWorkbookSheetsSnapshot() : null;
  const normalizedOps = normalizeCwsAgentOpsBatch(ops, options);
  const sheetIndexes = state.model.sheets.map((_sheet, index) => index);
  beginCwsAgentPreviewPersistence();
  const sheetsBefore = captureSheetsForHistory(sheetIndexes);
  const structureMark = cwsAgentSheetStructureMark();
  const definedNamesBefore = cloneDefinedNames(state.model.definedNames);
  const activeSheetBefore = state.activeSheetIndex;
  const selectionBefore = cwsAgentCloneRange(state.selectionRange);
  const selectionBeforeRanges = cwsAgentCloneRanges(state.selectionRanges);
  const revisionSnapshot = cwsAgentWorkbookRevisionSnapshot();

  try {
    const declarations = declaredTableRanges();
    const results = withCwsAgentPreviewMutation(() => withDeclaredTableRanges(declarations, () => normalizedOps.map((op) => applyCwsAgentOp(op))), revisionSnapshot);
    validateCwsAgentAppliedBranchGeometry(normalizedOps, results);
    workbookSheetsBefore = cwsAgentWorkbookSheetsBeforeForStructure(workbookSheetsBefore, sheetsBefore, structureMark);
    const afterSheetIndexes = sheetIndexes.filter((index) => state.model?.sheets?.[index]);
    const workbookSheetsAfter = workbookSheetsBefore ? cwsAgentCaptureWorkbookSheetsSnapshot() : null;
    const historyEntry = {
      sheetIndex: state.activeSheetIndex,
      sheetsBefore,
      sheetsAfter: captureSheetsForHistory(afterSheetIndexes),
      definedNamesBefore,
      definedNamesAfter: cloneDefinedNames(state.model.definedNames),
      selectionBefore,
      selectionAfter: cwsAgentCloneRange(state.selectionRange),
      selectionBeforeRanges,
      selectionAfterRanges: cwsAgentCloneRanges(state.selectionRanges),
      activeSheetBefore,
      activeSheetAfter: state.activeSheetIndex,
      ...(workbookSheetsBefore ? { workbookSheetsBefore, workbookSheetsAfter } : {}),
      label: "CWS Agent プレビュー",
    };
    const previewId = `cws-agent-preview-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
    state.cwsAgentPreview = {
      id: previewId,
      messageId: String(options.messageId || ""),
      model: state.model,
      historyEntry,
      results,
      ops: normalizedOps,
      visible: true,
    };
    cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
    setStatus("CWS Agent: 変更プレビューを表示しています。");
    return { ok: true, previewId, visible: true, applied: results.length, results };
  } catch (error) {
    state.cwsAgentPersistenceSnapshot = null;
    cwsAgentRestoreSheetsBeforePreview(workbookSheetsBefore, sheetsBefore, structureMark);
    state.model.definedNames = cloneDefinedNames(definedNamesBefore);
    state.activeSheetIndex = Math.max(0, Math.min(activeSheetBefore, state.model.sheets.length - 1));
    cwsAgentRestoreSelectionSnapshot(selectionBefore, selectionBeforeRanges, state.activeSheetIndex);
    state.hf = buildFormulaEngine(state.model);
    cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
    renderWorkbook();
    updateSelectionUi();
    updateFormulaBarForSelection();
    throw error;
  }
}



async function previewCwsAgentOpsProgressively(ops = [], options = {}) {
  if (!Array.isArray(ops)) {
    throw new Error("Agent 操作が正しくありません。");
  }
  if (!state.model) {
    throw new Error("ブックが開かれていません。");
  }
  if (ops.length > CWS_AGENT_MAX_OPS) {
    throw new Error(`一度にプレビューできる Agent 操作は${CWS_AGENT_MAX_OPS}件までです。`);
  }

  clearCwsAgentPreview({ restore: true, quiet: true });
  let workbookSheetsBefore = cwsAgentOpsMayChangeSheetStructure(ops) ? cwsAgentCaptureWorkbookSheetsSnapshot() : null;
  const normalizedOps = normalizeCwsAgentOpsBatch(ops, options);
  const sheetIndexes = state.model.sheets.map((_sheet, index) => index);
  beginCwsAgentPreviewPersistence();
  const sheetsBefore = captureSheetsForHistory(sheetIndexes);
  const structureMark = cwsAgentSheetStructureMark();
  const definedNamesBefore = cloneDefinedNames(state.model.definedNames);
  const activeSheetBefore = state.activeSheetIndex;
  const selectionBefore = cwsAgentCloneRange(state.selectionRange);
  const selectionBeforeRanges = cwsAgentCloneRanges(state.selectionRanges);
  const revisionSnapshot = cwsAgentWorkbookRevisionSnapshot();
  const declarations = declaredTableRanges();
  const results = [];
  const wasRestoringHistory = state.isRestoringHistory;
  // The workbook this preview is made on. Another one may be opened while the
  // animation waits; nothing is then written into it or rolled back in it.
  const model = state.model;

  try {
    state.isRestoringHistory = true;
    for (let index = 0; index < normalizedOps.length; index += 1) {
      const result = withDeclaredTableRanges(declarations, () => applyCwsAgentOp(normalizedOps[index]));
      results.push(result);
      cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
      renderCwsAgentProgressivePreviewStep();
      if (typeof options.onProgress === "function") {
        options.onProgress({
          index: index + 1,
          total: normalizedOps.length,
          result,
          results: results.slice(),
        });
      }
      if (index < normalizedOps.length - 1) {
        await cwsAgentDelay(cwsAgentProgressivePreviewDelayMs(options));
        if (state.model !== model) throw cwsAgentPreviewWorkbookReplaced();
        cwsAgentKeepForeignWorkbookRevision(revisionSnapshot);
      }
    }
    validateCwsAgentAppliedBranchGeometry(normalizedOps, results);
    workbookSheetsBefore = cwsAgentWorkbookSheetsBeforeForStructure(workbookSheetsBefore, sheetsBefore, structureMark);
  } catch (error) {
    if (state.model !== model) throw error;
    state.cwsAgentPersistenceSnapshot = null;
    cwsAgentRestoreSheetsBeforePreview(workbookSheetsBefore, sheetsBefore, structureMark);
    state.model.definedNames = cloneDefinedNames(definedNamesBefore);
    state.activeSheetIndex = Math.max(0, Math.min(activeSheetBefore, state.model.sheets.length - 1));
    cwsAgentRestoreSelectionSnapshot(selectionBefore, selectionBeforeRanges, state.activeSheetIndex);
    state.hf = buildFormulaEngine(state.model);
    renderWorkbook();
    updateSelectionUi();
    updateFormulaBarForSelection();
    throw error;
  } finally {
    state.isRestoringHistory = wasRestoringHistory;
    if (state.model === model) cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
  }

  const afterSheetIndexes = sheetIndexes.filter((index) => state.model?.sheets?.[index]);
  const workbookSheetsAfter = workbookSheetsBefore ? cwsAgentCaptureWorkbookSheetsSnapshot() : null;
  const historyEntry = {
    sheetIndex: state.activeSheetIndex,
    sheetsBefore,
    sheetsAfter: captureSheetsForHistory(afterSheetIndexes),
    definedNamesBefore,
    definedNamesAfter: cloneDefinedNames(state.model.definedNames),
    selectionBefore,
    selectionAfter: cwsAgentCloneRange(state.selectionRange),
    selectionBeforeRanges,
    selectionAfterRanges: cwsAgentCloneRanges(state.selectionRanges),
    activeSheetBefore,
    activeSheetAfter: state.activeSheetIndex,
    ...(workbookSheetsBefore ? { workbookSheetsBefore, workbookSheetsAfter } : {}),
    label: "CWS Agent プレビュー",
  };
  const previewId = `cws-agent-preview-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  state.cwsAgentPreview = {
    id: previewId,
    messageId: String(options.messageId || ""),
    model: state.model,
    historyEntry,
    results,
    ops: normalizedOps,
    visible: true,
  };
  cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
  setStatus("CWS Agent: 変更プレビューを表示しています。");
  return { ok: true, previewId, visible: true, applied: results.length, results };
}



async function appendCwsAgentPreviewOpsProgressively(ops = [], options = {}) {
  if (!Array.isArray(ops)) {
    throw new Error("Agent 操作が正しくありません。");
  }
  if (!state.model) {
    throw new Error("ブックが開かれていません。");
  }
  if (!cwsAgentCurrentPreview() || (options.messageId && state.cwsAgentPreview.messageId !== String(options.messageId))) {
    return previewCwsAgentOpsProgressively(ops, options);
  }

  const preview = state.cwsAgentPreview;
  const existingResults = Array.isArray(preview.results) ? preview.results : [];
  const existingOps = Array.isArray(preview.ops) ? preview.ops : [];
  if (existingResults.length + ops.length > CWS_AGENT_MAX_OPS) {
    throw new Error(`一度にプレビューできる Agent 操作は${CWS_AGENT_MAX_OPS}件までです。`);
  }
  if (preview.visible === false) {
    applyHistoryEntry(preview.historyEntry, "redo");
    preview.visible = true;
  }

  const normalizedOps = normalizeCwsAgentOpsBatch(ops, {
    ...options,
    existingOps,
    indexOffset: existingOps.length,
  });
  const declarations = declaredTableRanges(existingOps);
  const baseline = preview.historyEntry;
  const revisionSnapshot = cwsAgentWorkbookRevisionSnapshot();
  const results = [];
  const wasRestoringHistory = state.isRestoringHistory;
  // Any chunk may add, remove, rename or reorder sheets. From then on the
  // whole preview needs workbook-level snapshots for hide/show, undo/redo
  // and rollback, not only the per-sheet ones of the first chunk.
  const structureMark = cwsAgentSheetStructureMark();
  let workbookSheetsBefore = baseline.workbookSheetsBefore || null;
  const model = state.model;

  try {
    state.isRestoringHistory = true;
    for (let index = 0; index < normalizedOps.length; index += 1) {
      const result = withDeclaredTableRanges(declarations, () => applyCwsAgentOp(normalizedOps[index]));
      results.push(result);
      cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
      renderCwsAgentProgressivePreviewStep();
      if (typeof options.onProgress === "function") {
        options.onProgress({
          index: index + 1,
          total: normalizedOps.length,
          result,
          results: results.slice(),
        });
      }
      if (index < normalizedOps.length - 1) {
        await cwsAgentDelay(cwsAgentProgressivePreviewDelayMs(options));
        if (state.model !== model) throw cwsAgentPreviewWorkbookReplaced();
        cwsAgentKeepForeignWorkbookRevision(revisionSnapshot);
      }
    }
    validateCwsAgentAppliedBranchGeometry(existingOps.concat(normalizedOps), existingResults.concat(results));
    workbookSheetsBefore = cwsAgentWorkbookSheetsBeforeForStructure(workbookSheetsBefore, baseline.sheetsBefore, structureMark);
  } catch (error) {
    if (state.model !== model) {
      cwsAgentCurrentPreview();
      throw error;
    }
    cwsAgentRestoreSheetsBeforePreview(workbookSheetsBefore, baseline.sheetsBefore || [], structureMark);
    state.model.definedNames = cloneDefinedNames(baseline.definedNamesBefore);
    state.activeSheetIndex = Math.max(0, Math.min(Number(baseline.activeSheetBefore) || 0, state.model.sheets.length - 1));
    cwsAgentRestoreSelectionSnapshot(baseline.selectionBefore, baseline.selectionBeforeRanges, state.activeSheetIndex);
    state.hf = buildFormulaEngine(state.model);
    state.cwsAgentPreview = null;
    state.cwsAgentPersistenceSnapshot = null;
    renderWorkbook();
    updateSelectionUi();
    updateFormulaBarForSelection();
    throw error;
  } finally {
    state.isRestoringHistory = wasRestoringHistory;
    if (state.model === model) cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
  }

  const afterSheetIndexes = state.model.sheets.map((_sheet, index) => index);
  preview.results = existingResults.concat(results);
  preview.ops = existingOps.concat(normalizedOps);
  const sheetsAfter = captureSheetsForHistory(afterSheetIndexes);
  preview.historyEntry = {
    ...baseline,
    sheetsAfter,
    definedNamesAfter: cloneDefinedNames(state.model.definedNames),
    selectionAfter: cwsAgentCloneRange(state.selectionRange),
    selectionAfterRanges: cwsAgentCloneRanges(state.selectionRanges),
    activeSheetAfter: state.activeSheetIndex,
    // The workbook-level "after" must describe every chunk applied so far. The
    // per-sheet snapshots just taken cover every sheet, so they are reused.
    ...(workbookSheetsBefore ? {
      workbookSheetsBefore,
      workbookSheetsAfter: cwsAgentWorkbookSheetsFromSheetSnapshots(sheetsAfter) || cwsAgentCaptureWorkbookSheetsSnapshot(),
    } : {}),
  };
  cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
  setStatus("CWS Agent: 変更プレビューを表示しています。");
  return {
    ok: true,
    previewId: preview.id,
    visible: true,
    applied: preview.results.length,
    appended: results.length,
    results: preview.results,
    appendedResults: results,
  };
}



// Identity, order and names of the live sheets. A difference means per-sheet
// snapshots can no longer describe the change, whichever operation caused it.
function cwsAgentSheetStructureMark() {
  return (state.model?.sheets || []).map((sheet) => ({ sheet, name: sheet?.name }));
}



function cwsAgentSheetStructureChanged(mark) {
  const sheets = state.model?.sheets || [];
  return !Array.isArray(mark)
    || mark.length !== sheets.length
    || mark.some((item, index) => item.sheet !== sheets[index] || item.name !== sheets[index]?.name);
}



// The per-sheet "before" snapshots of a preview cover every sheet that existed
// when it started, so together they are its whole-workbook "before".
function cwsAgentWorkbookSheetsFromSheetSnapshots(snapshots) {
  const ordered = (Array.isArray(snapshots) ? snapshots : []).slice().sort((left, right) => left.index - right.index);
  if (!ordered.length || ordered.some((item, index) => item.index !== index || !item.sheet)) return null;
  return ordered.map((item) => item.sheet);
}



function cwsAgentWorkbookSheetsBeforeForStructure(workbookSheetsBefore, sheetsBefore, structureMark) {
  if (workbookSheetsBefore || !cwsAgentSheetStructureChanged(structureMark)) return workbookSheetsBefore || null;
  const derived = cwsAgentWorkbookSheetsFromSheetSnapshots(sheetsBefore);
  if (!derived) throw new Error("シート構成の変更を元に戻すための情報がありません。");
  return derived;
}



function cwsAgentRestoreSheetsBeforePreview(workbookSheetsBefore, sheetsBefore, structureMark) {
  const snapshot = workbookSheetsBefore
    || (cwsAgentSheetStructureChanged(structureMark) ? cwsAgentWorkbookSheetsFromSheetSnapshots(sheetsBefore) : null);
  if (snapshot) cwsAgentRestoreWorkbookSheetsSnapshot(snapshot);
  else restoreSheetsFromHistory(sheetsBefore || []);
}



// A revision that moved while the progressive preview was waiting is a manual
// edit. Keep it; restoring the Agent's own snapshot would hide it from recovery.
function cwsAgentKeepForeignWorkbookRevision(revisionSnapshot) {
  if (revisionSnapshot && state.workbookRevision !== revisionSnapshot.workbookRevision) {
    revisionSnapshot.workbookRevision = state.workbookRevision;
  }
}



// The meaning (heading, table, label) an operation states for what it writes.
function withCwsAgentOpSemantic(op, source) {
  const semantic = normalizeSemantic(source?.semantic);
  if (semantic && ["addShape", "setCell", "setRange", "setBorders", "createTable"].includes(op.type)) op.semantic = semantic;
  return op;
}

// Preflight the sequence against a private tab list. Only names, order and
// visibility are projected. Cells and the live calculation graph stay untouched.
function projectAgentSheetOperation(op) {
  const { sheets } = state.model;
  const at = op.sheetIndex;
  switch (op.type) {
    case "addSheet":
    case "duplicateSheet": {
      const added = op.type === "addSheet" ? createBlankSheet(op.name)
        : { ...sheets[op.sourceSheetIndex], state: "visible", name: op.name };
      sheets.splice(op.index, 0, added);
      state.activeSheetIndex = op.index;
      break;
    }
    case "createWorkbookTemplate": {
      const index = op.replaceWorkbook ? 0 : state.activeSheetIndex + 1;
      sheets.splice(index, op.replaceWorkbook ? sheets.length : 0, ...op.sheets.map(s => createBlankSheet(s.name)));
      state.activeSheetIndex = index;
      break;
    }
    case "renameSheet":
      sheets[at] = { ...sheets[at], name: op.newName };
      state.activeSheetIndex = at;
      break;
    case "moveSheet": {
      const index = op.beforeIndex - Number(op.beforeIndex > op.sourceSheetIndex);
      sheets.splice(index, 0, ...sheets.splice(op.sourceSheetIndex, 1));
      state.activeSheetIndex = index;
      break;
    }
    case "deleteSheet": {
      const active = sheets[state.activeSheetIndex];
      sheets.splice(at, 1);
      const index = sheets.indexOf(active);
      state.activeSheetIndex = index >= 0 ? index : Math.min(at, sheets.length - 1);
      break;
    }
    case "activateSheet":
      state.activeSheetIndex = at;
      break;
    case "hideSheet":
    case "unhideSheet":
      sheets[at] = { ...sheets[at], state: op.type === "hideSheet" ? "hidden" : "visible" };
      break;
  }
  if (!isSheetVisible(sheets[state.activeSheetIndex])) state.activeSheetIndex = sheets.findIndex(isSheetVisible);
}

function normalizeCwsAgentOpsBatch(ops = [], options = {}) {
  const indexOffset = Math.max(0, Math.floor(Number(options.indexOffset) || 0));
  const project = ops.length > 1 && cwsAgentOpsMayChangeSheetStructure(ops);
  const { model, activeSheetIndex } = state;
  const normalizedOps = [];
  try {
    if (project) state.model = { ...model, sheets: model.sheets.slice() };
    ops.forEach((source, i) => {
      const index = indexOffset + i;
      const op = withCwsAgentOpSemantic(normalizeCwsAgentOp(source, index), source);
      normalizedOps.push(op);
      if (!project) return;
      // Resolve again on execution, including structural commands. A tab
      // that followed the moved or deleted tab may now be at its old index.
      if (i) cwsAgentOperationSources.set(op, { source: cloneJsonLikeValue(source), index });
      projectAgentSheetOperation(op);
    });
  } finally {
    if (project) {
      state.model = model;
      state.activeSheetIndex = activeSheetIndex;
    }
  }
  const contractOps = Array.isArray(options.existingOps)
    ? options.existingOps.concat(normalizedOps)
    : normalizedOps;
  validateCwsAgentOpsContract(contractOps, options);
  return normalizedOps;
}



function cwsAgentDirectedRuns(sheet, image) {
  const runs = [];
  for (const [start,end] of lineShapeSegmentsInSheetPixels(sheet,image)) {
    const dx=end.x-start.x, dy=end.y-start.y;
    if (Math.abs(dx)<0.01 && Math.abs(dy)<0.01) continue;
    const axis=Math.abs(dx)<0.01?'y':Math.abs(dy)<0.01?'x':null;
    const previous=runs.at(-1);
    if (axis && previous?.axis===axis && (previous.end[axis]-previous.start[axis])*(end[axis]-start[axis])>0) previous.end=end;
    else runs.push({start,end,axis});
  }
  return runs;
}

function cwsAgentAmbiguousDirectedLane(a,b) {
  const samePort=(p,q)=>p.imageId===q.imageId && p.site===q.site;
  for (const [i,x] of a.runs.entries()) for (const [j,y] of b.runs.entries()) {
    if (!x.axis || x.axis!==y.axis) continue;
    const axis=x.axis, cross=axis==='x'?'y':'x';
    if (Math.abs(x.start[cross]-y.start[cross])>0.5) continue;
    const low=Math.max(Math.min(x.start[axis],x.end[axis]),Math.min(y.start[axis],y.end[axis]));
    const high=Math.min(Math.max(x.start[axis],x.end[axis]),Math.max(y.start[axis],y.end[axis]));
    if (high-low<=0.5) continue;
    const sameDirection=(x.end[axis]-x.start[axis])*(y.end[axis]-y.start[axis])>0;
    const fanOut=i===0 && j===0 && samePort(a.connection.start,b.connection.start);
    const fanIn=i===a.runs.length-1 && j===b.runs.length-1 && samePort(a.connection.end,b.connection.end);
    if (!(sameDirection && (fanOut || fanIn))) return true;
  }
  return false;
}

function cwsAgentVerifyDirectedConnectors(ops,results) {
  const bySheet=new Map();
  for (const [i,op] of ops.entries()) {
    if (op.type!=='addShape' || !op.fromShape || !op.toShape || op.style?.lineEndArrow!==true) continue;
    const sheet=state.model.sheets.find(s=>s.images?.some(img=>img.id===results[i]?.shapeId));
    const image=sheet?.images?.find(img=>img.id===results[i]?.shapeId);
    const connection=image?.shape?.connections;
    if (!connection?.start || !connection.end || !image.shape.lineEndArrow) throw new Error(`接続線の向き・接続先を検証できません: ${op.fromShape} → ${op.toShape}`);
    const runs=cwsAgentDirectedRuns(sheet,image);
    if (!runs.length) throw new Error(`接続線が表示されません: ${op.fromShape} → ${op.toShape}`);
    const expected=op.style.elbowBend;
    if (expected!==undefined && image.shape.adjust?.bend!==Number(expected)) throw new Error(`接続線の折れ位置が保存値と異なります: ${op.fromShape} → ${op.toShape}`);
    const line={connection,runs,from:op.fromShape,to:op.toShape};
    const earlier=bySheet.get(sheet)??[];
    for (const peer of earlier) if (cwsAgentAmbiguousDirectedLane(line,peer))
      throw new Error(`表示された接続線の経路が重なっています: ${line.from} → ${line.to}, ${peer.from} → ${peer.to}`);
    earlier.push(line);bySheet.set(sheet,earlier);
  }
}

function validateCwsAgentAppliedBranchGeometry(ops, results) {
  cwsAgentVerifyDirectedConnectors(ops,results);
  for (let index = 0; index < ops.length; index += 1) {
    const op = ops[index];
    if (!op.branchRelation) continue;
    const sheet = state.model.sheets.find(candidate => candidate.images?.some(image => image.id === results[index]?.shapeId));
    const images = sheet?.images || [];
    const label = images.find(image => image.id === results[index]?.shapeId);
    // A shape is named by its name, or by its id where no shape bears that name: the tool
    // loop reads the shapes of a sheet with their ids, and a line names its ends either way
    // (cwsAgentFindShapeForConnector). A label that named its two shapes by id was refused
    // with "0 shapes of that name" (local run of 2026-12-28 19:06).
    const named = (reference) => { const byName = images.filter(image => image.name === reference); return byName.length ? byName : images.filter(image => image.id === reference); };
    const from = named(op.branchRelation.fromShape);
    const to = named(op.branchRelation.toShape);
    // The reason goes back to the model that placed the label: it says which
    // of the conditions failed, with the numbers, so the label can be corrected.
    const said = `分岐ラベル「${op.style?.text || ""}」（branchRelation: ${op.branchRelation.fromShape} → ${op.branchRelation.toShape}）`;
    // A label that fails does not keep the relation it claimed. (A preview is undone as a whole; a direct apply leaves its shapes.)
    const fail = (reason) => { if (label?.semantic?.role === "edge-label") delete label.semantic; throw new Error(`図形の適用後検証に失敗しました: ${said}${reason}作業を完了できません。`); };
    if (!label) fail("の図形がシートに見つかりません。");
    if (from.length !== 1 || to.length !== 1) fail(`が指す図形がシート上で 1 つに決まりません（fromShape の名前または ID の図形 ${from.length} 個、toShape の名前または ID の図形 ${to.length} 個）。`);
    const lines = images.filter(image => image.shape?.connections?.start && image.shape?.connections?.end);
    const own = lines.filter(image => image.shape.connections.start.imageId === from[0].id && image.shape.connections.end.imageId === to[0].id);
    if (own.length !== 1) fail(`が指す向きの接続線が ${own.length} 本です（その 2 つの図形を結ぶ接続線が 1 本だけ必要です）。`);
    const box = imageBoxToPixels(sheet, label);
    const padded = { left: box.left - 4, top: box.top - 4, width: box.width + 8, height: box.height + 8 };
    for (const line of lines) {
      for (const [a, b] of lineShapeSegmentsInSheetPixels(sheet, line)) {
        if (cwsAgentSegmentCrossesBox(a, b, padded)) fail(`に接続線「${line.name || line.id}」が重なっています（ラベルの周囲 4px 以内を線が通っています）。ラベルを線の横へ離してください。`);
      }
    }
    const distance = Math.min(...lineShapeSegmentsInSheetPixels(sheet, own[0]).map(([a, b]) => Math.hypot(
      Math.max(box.left - Math.max(a.x, b.x), Math.min(a.x, b.x) - box.left - box.width, 0),
      Math.max(box.top - Math.max(a.y, b.y), Math.min(a.y, b.y) - box.top - box.height, 0),
    )));
    if (distance > 64) fail(`が自分の接続線から ${Math.round(distance)}px 離れています（64px 以内に置いてください）。`);
    // The marker keeps the names of the two shapes, which is what the export reads it by
    // (rag-export/units.js). Shapes that were named by id, without a name of their own on
    // the sheet, leave no marker: the label is then read by its place like any other.
    if (label.semantic?.role === "edge-label") {
      const names = [from[0], to[0]].map(image => image.name && images.filter(other => other.name === image.name).length === 1 ? String(image.name) : "");
      if (names[0] && names[1]) Object.assign(label.semantic, { regionId: `edge-label:${names[0]}>${names[1]}`.slice(0, 160), from: names[0].slice(0, 160), to: names[1].slice(0, 160) });
      else delete label.semantic;
    }
  }
}



function cwsAgentSegmentCrossesBox(a, b, box) {
  let entry = 0, exit = 1;
  for (const [axis, start, size] of [["x", "left", "width"], ["y", "top", "height"]]) {
    const low = box[start] + 0.01, high = box[start] + box[size] - 0.01, delta = b[axis] - a[axis];
    if (Math.abs(delta) < 0.0001) {
      if (a[axis] < low || a[axis] > high) return false;
    } else {
      const t1 = (low - a[axis]) / delta, t2 = (high - a[axis]) / delta;
      entry = Math.max(entry, Math.min(t1, t2)); exit = Math.min(exit, Math.max(t1, t2));
      if (entry > exit) return false;
    }
  }
  return true;
}



function cwsAgentOpsMayChangeSheetStructure(ops = []) {
  return (Array.isArray(ops) ? ops : []).some((op) => {
    const type = String(op?.type || op?.op || "").trim().toLowerCase().replace(/[_-]/g, "");
    return [
      "addsheet",
      "createsheet",
      "insertsheet",
      "newworksheet",
      "addworksheet",
      "createworksheet",
      "renamesheet",
      "renameworksheet",
      "duplicatesheet",
      "copysheet",
      "clonesheet",
      "duplicateworksheet",
      "copyworksheet",
      "cloneworksheet",
      "movesheet",
      "moveworksheet",
      "reordersheet",
      "reorderworksheet",
      "deletesheet",
      "removesheet",
      "deleteworksheet",
      "removeworksheet",
      "createworkbooktemplate",
      "applyworkbooktemplate",
      "workbooktemplate",
    ].includes(type);
  });
}



function validateCwsAgentOpsContract(ops = [], options = {}) {
  validateCwsAgentRequiredOpsContract(ops, options);
  validateCwsAgentAllowedRangeContract(ops, options);
  validateCwsAgentHeaderStyleScope(ops);
}



function validateCwsAgentRequiredOpsContract(ops = [], options = {}) {
  const requiredOps = cwsAgentContractRequiredOps(options);
  if (!requiredOps.length) return;
  const present = new Set(ops.map((op) => op?.type).filter(Boolean));
  const missing = requiredOps.find((type) => !present.has(type));
  if (!missing) return;
  throw new Error(`Agent 操作の計画契約に必要な ${missing} が含まれていません。`);
}



function cwsAgentContractRequiredOps(options = {}) {
  const contract = cwsAgentPlainObject(options.contract) || cwsAgentPlainObject(options.agentContract) || {};
  const raw = Array.isArray(options.requiredOps)
    ? options.requiredOps
    : Array.isArray(contract.requiredOps)
      ? contract.requiredOps
      : [];
  const supported = [
    "setCell",
    "setRange",
    "setStyle",
    "setCellProtection",
    "clearCellProtection",
    "setSparkline",
    "clearSparkline",
    "setBorders",
    "setNumberFormat",
    "sortRange",
    "setAutoFilter",
    "clearAutoFilter",
    "setFilterCriteria",
    "clearFilterCriteria",
    "advancedFilter",
    "removeDuplicates",
    "findReplace",
    "textToColumns",
    "createTable",
    "createChart",
    "createPivotTable",
    "createForecastSheet",
    "goalSeek",
    "dataTable",
    "addShape",
    "setShapeText",
    "setShapeStyle",
    "updateShape",
    "removeShape",
    "createWorkbookTemplate",
    "setPrintArea",
    "clearPrintArea",
    "setPrintTitles",
    "clearPrintTitles",
    "setHeaderFooter",
    "clearHeaderFooter",
    "setPageTheme",
    "setPageOrientation",
    "setPaperSize",
    "setPageMargins",
    "setPageScale",
    "setPrintOptions",
    "insertPageBreak",
    "removePageBreak",
    "resetPageBreaks",
    "setSheetView",
    "setQuickAnalysis",
    "clearQuickAnalysis",
    "setQuickAnalysisTotal",
    "setSubtotal",
    "clearSubtotals",
    "consolidateRanges",
    "setDataValidation",
    "clearDataValidation",
    "setHyperlink",
    "clearHyperlink",
    "setNote",
    "clearNote",
    "setComment",
    "appendComment",
    "clearComment",
    "setNamedRange",
    "clearNamedRange",
    "protectSheet",
    "unprotectSheet",
    "activateSheet",
    "selectRange",
    "copyRange",
    "moveRange",
    "addSheet",
    "renameSheet",
    "duplicateSheet",
    "moveSheet",
    "setSheetTabColor",
    "clearSheetTabColor",
    "deleteSheet",
    "hideSheet",
    "unhideSheet",
    "setFreezePanes",
    "clearFreezePanes",
    "setColumnWidth",
    "setRowHeight",
    "autoFitColumns",
    "autoFitRows",
    "hideRows",
    "unhideRows",
    "hideColumns",
    "unhideColumns",
    "groupRows",
    "ungroupRows",
    "groupColumns",
    "ungroupColumns",
    "clearRange",
    "mergeCells",
    "unmergeCells",
    "insertRows",
    "deleteRows",
    "insertColumns",
    "deleteColumns",
  ];
  const supportedByKey = new Map(supported.map((type) => [cwsAgentContractOpTypeKey(type), type]));
  return [...new Set(raw
    .map((type) => supportedByKey.get(cwsAgentContractOpTypeKey(type)))
    .filter(Boolean))];
}



function cwsAgentContractOpTypeKey(value) {
  return String(value || "").trim().toLowerCase().replace(/[_-]+/g, "");
}



function validateCwsAgentAllowedRangeContract(ops = [], options = {}) {
  const allowedRanges = cwsAgentContractAllowedRanges(options);
  if (!allowedRanges.length) return;
  for (const op of ops) {
    const opRange = cwsAgentRangeForContractOp(op);
    if (!opRange || cwsAgentRangeWithinAny(opRange, allowedRanges)) continue;
    throw new Error(`Agent 操作の範囲 ${rangeToLabel(opRange)} は計画契約の範囲外です。`);
  }
}



function cwsAgentContractAllowedRanges(options = {}) {
  const contract = cwsAgentPlainObject(options.contract) || cwsAgentPlainObject(options.agentContract) || {};
  const raw = Array.isArray(options.allowedRanges)
    ? options.allowedRanges
    : Array.isArray(contract.allowedRanges)
      ? contract.allowedRanges
      : [];
  return raw.map(cwsAgentNormalizeContractRange).filter(Boolean);
}



function cwsAgentNormalizeContractRange(value) {
  const parsed = typeof value === "string" ? cwsAgentParseRangeAddress(value) : null;
  const source = parsed || cwsAgentPlainObject(value);
  if (!source) return null;
  const top = cwsAgentPositiveInteger(source.top ?? source.row);
  const left = cwsAgentColumnValue(source.left ?? source.col);
  const bottom = cwsAgentPositiveInteger(source.bottom) || top;
  const right = cwsAgentColumnValue(source.right) || left;
  if (!top || !left || bottom < top || right < left) return null;
  return { top, left, bottom, right };
}



function cwsAgentRangeForContractOp(op) {
  if (!op || typeof op !== "object") return null;
  if (op.type === "setCell") {
    return { top: op.row, left: op.col, bottom: op.row, right: op.col };
  }
  if (op.type === "goalSeek") {
    return {
      top: op.changingRow,
      left: op.changingCol,
      bottom: op.changingRow,
      right: op.changingCol,
    };
  }
  if (!CWS_AGENT_CONTRACT_RANGE_OPS.has(op.type)) return null;
  const top = cwsAgentPositiveInteger(op.top);
  const left = cwsAgentColumnValue(op.left);
  const bottom = cwsAgentPositiveInteger(op.bottom) || top;
  const right = cwsAgentColumnValue(op.right) || left;
  if (!top || !left || bottom < top || right < left) return null;
  return { top, left, bottom, right };
}



function cwsAgentRangeWithinAny(candidate, ranges) {
  return ranges.some((range) =>
    candidate.top >= range.top &&
    candidate.left >= range.left &&
    candidate.bottom <= range.bottom &&
    candidate.right <= range.right,
  );
}



function validateCwsAgentHeaderStyleScope(ops = []) {
  const generatedRanges = ops.filter((op) =>
    op?.type === "setRange" &&
    op.bottom > op.top &&
    op.right >= op.left &&
    Array.isArray(op.values) &&
    op.values.length > 1 &&
    cwsAgentSetRangeValuesLookLikeTable(op.values),
  );
  if (!generatedRanges.length) return;
  for (const op of ops) {
    if (op?.type !== "setStyle" || !cwsAgentStyleLooksLikeHeaderStyle(op.style)) continue;
    for (const range of generatedRanges) {
      if (!cwsAgentStyleCoversGeneratedHeader(op, range)) continue;
      if (op.bottom === range.top) continue;
      throw new Error("Agent 操作の見出し書式が表全体に適用されています。見出し用の背景色や白文字は見出し行だけに適用してください。");
    }
  }
}



function cwsAgentSetRangeValuesLookLikeTable(values) {
  const nonempty = (row) => Array.isArray(row)
    ? row.filter((cell) => String(cell ?? "").trim() !== "").length : 0;
  return Array.isArray(values) && values.length > 1 && nonempty(values[0]) >= 2 &&
    values.slice(1).some((row) => nonempty(row) >= 2);
}



function cwsAgentStyleLooksLikeHeaderStyle(style) {
  if (!style || typeof style !== "object") return false;
  const fontWeight = String(style.fontWeight || "").toLowerCase();
  const headerSignals = [
    Boolean(style.backgroundColor),
    Boolean(style.color),
    fontWeight === "700" || fontWeight === "bold",
    String(style.textAlign || "").toLowerCase() === "center",
  ];
  return headerSignals.filter(Boolean).length >= 2;
}



function cwsAgentStyleCoversGeneratedHeader(styleOp, rangeOp) {
  if (styleOp.sheetIndex !== rangeOp.sheetIndex) return false;
  if (styleOp.top !== rangeOp.top) return false;
  if (styleOp.left > rangeOp.left || styleOp.right < rangeOp.right) return false;
  if (styleOp.bottom === rangeOp.top) return true;
  return styleOp.bottom >= rangeOp.bottom;
}



function cwsAgentProgressivePreviewDelayMs(options = {}) {
  const value = Number(options.stepDelayMs);
  if (Number.isFinite(value)) return Math.max(0, Math.min(500, value));
  return CWS_AGENT_PROGRESSIVE_PREVIEW_DELAY_MS;
}



// The pause between two operations is there for someone watching the workbook
// change. A page nobody sees has its timers slowed by the browser, to one a
// second and later one a minute, which stretches a long batch to hours: there
// the pause is one turn of the event loop instead, and a pause that is running
// ends when the page is hidden.
function cwsAgentDelay(ms) {
  if (cwsAgentPageHidden()) return cwsAgentEventLoopTurn();
  return new Promise((resolve) => {
    const finish = () => {
      window.clearTimeout(timer);
      document.removeEventListener("visibilitychange", onVisibilityChange);
      resolve();
    };
    const onVisibilityChange = () => {
      if (cwsAgentPageHidden()) finish();
    };
    const timer = window.setTimeout(finish, ms);
    document.addEventListener("visibilitychange", onVisibilityChange);
  });
}



function cwsAgentPageHidden() {
  return document.visibilityState === "hidden";
}



// A message port is not slowed in a hidden page the way a timer is. The stream,
// a stop and the return to the page are handled in the turn it gives.
function cwsAgentEventLoopTurn() {
  return new Promise((resolve) => {
    if (typeof MessageChannel !== "function") {
      window.setTimeout(resolve, 0);
      return;
    }
    const channel = new MessageChannel();
    channel.port1.onmessage = () => {
      channel.port1.close();
      resolve();
    };
    channel.port2.postMessage(null);
  });
}



function renderCwsAgentProgressivePreviewStep() {
  renderWorkbook();
  updateSelectionUi();
  updateFormulaBarForSelection();
}



function setCwsAgentPreviewVisible(previewId, visible) {
  const preview = cwsAgentPreviewForId(previewId);
  const nextVisible = visible !== false;
  if (preview.visible !== nextVisible) {
    applyHistoryEntry(preview.historyEntry, nextVisible ? "redo" : "undo");
    preview.visible = nextVisible;
  }
  setStatus(nextVisible ? "CWS Agent: 変更後を表示しています。" : "CWS Agent: 変更前を表示しています。");
  return { ok: true, previewId: preview.id, visible: preview.visible, applied: preview.results?.length || 0, results: preview.results || [] };
}



function commitCwsAgentPreview(previewId, options = {}) {
  const preview = cwsAgentPreviewForId(previewId);
  if (options.expectedOpsCount !== undefined && (!Number.isSafeInteger(options.expectedOpsCount)
      || options.expectedOpsCount !== (preview.results || []).length
      || options.expectedOpsCount !== (preview.ops || []).length)) {
    throw new Error("最終結果とプレビューの操作数が一致しません。未反映の操作があるため確定できません。");
  }
  if (preview.visible === false) {
    applyHistoryEntry(preview.historyEntry, "redo");
    preview.visible = true;
  }
  pushHistory(preview.historyEntry);
  state.cwsAgentPreview = null;
  state.cwsAgentPersistenceSnapshot = null;
  const results = preview.results || [];
  setStatus(`CWS Agent: ${results.length > 1 ? `${results.length}件の変更` : "変更"}を適用しました。`);
  return { ok: true, previewId: preview.id, visible: true, applied: results.length, results };
}



function captureCwsAgentTaskWorkbook() {
  if (!state.model) throw new Error("ブックが開かれていません。");
  return { documentId: state.model.cwsAgentDocumentId, sheets: cwsAgentCaptureWorkbookSheetsSnapshot(),
    definedNames: cloneDefinedNames(state.model.definedNames), activeSheetIndex: state.activeSheetIndex };
}



function normalizeCwsAgentTaskSnapshot(snapshot) {
  // Reuse export's style compaction while retaining unknown or meaningful
  // metadata that export must never be allowed to erase from recovery identity.
  const styleKeys=new Set(['row','col','css','borders','hasFill','hasFontColor']);
  for(const sheet of snapshot.sheets || []) {
    sheet.formulaAudits={precedents:[],dependents:[],arrows:[],ignoredErrors:[],...(sheet.formulaAudits || {})};
    const retained={},previousRanges=sheet.styleRanges || [];
    for(const [key,cell] of Object.entries(sheet.cells || {})) {
      if(Object.keys(cell).some(k=>!styleKeys.has(k))) {retained[key]=cell;delete sheet.cells[key];}
    }
    sheet.styleRanges=[];
    compactSheetStyleOnlyCellsToStyleRanges(sheet);
    sheet.cells={...sheet.cells,...retained};
    sheet.styleRanges=[...previousRanges,...(sheet.styleRanges || [])];
  }
  return snapshot;
}



function restoreCwsAgentTaskWorkbook(snapshot) {
  if (!snapshot || snapshot.documentId !== state.model?.cwsAgentDocumentId || !Array.isArray(snapshot.sheets) || !snapshot.sheets.length) {
    throw new Error("復元対象のブックが一致しません。");
  }
  clearCwsAgentPreview({ restore: true, quiet: true });
  cwsAgentRestoreWorkbookSheetsSnapshot(snapshot.sheets);
  state.model.definedNames = cloneDefinedNames(snapshot.definedNames);
  state.activeSheetIndex = Math.max(0, Math.min(snapshot.activeSheetIndex || 0, state.model.sheets.length - 1));
  state.hf = buildFormulaEngine(state.model);
  renderWorkbook(); updateSelectionUi(); updateFormulaBarForSelection();
  scheduleWorkbookPersistence();
  return { ok: true };
}



async function persistCwsAgentTaskWorkbook() {
  if (state.persistenceLoading || !state.model || !persistenceAvailable()) throw new Error("ブックの保存を確認できません。");
  await writePersistedWorkbookSnapshot(currentWorkbookSnapshot());
  return { ok: true };
}



function clearCwsAgentPreview(options = {}) {
  const preview = cwsAgentCurrentPreview();
  state.cwsAgentPersistenceSnapshot = null;
  if (!preview) return { ok: true, cleared: false };
  if (options.restore !== false && preview.visible !== false) {
    applyHistoryEntry(preview.historyEntry, "undo");
  }
  state.cwsAgentPreview = null;
  if (!options.quiet) {
    setStatus("CWS Agent: 変更プレビューを取り消しました。");
  }
  return { ok: true, cleared: true };
}



function cwsAgentPreviewWorkbookReplaced() {
  return new Error("別のブックが開かれたため、変更プレビューを中止しました。");
}



// A preview belongs to the workbook model it was made on. Once that model has
// been replaced (another file was opened, the workbook was closed), its before
// and after states describe nothing that is open: the preview is dropped, and
// never undone or redone into the other workbook.
function cwsAgentCurrentPreview() {
  const preview = state.cwsAgentPreview;
  if (preview && preview.model !== state.model) {
    state.cwsAgentPreview = null;
    state.cwsAgentPersistenceSnapshot = null;
    return null;
  }
  return preview;
}



function cwsAgentPreviewForId(previewId) {
  const preview = cwsAgentCurrentPreview();
  if (!preview || (previewId && preview.id !== previewId)) {
    throw new Error("変更プレビューはもう利用できません。");
  }
  return preview;
}



function withCwsAgentPreviewMutation(callback, revisionSnapshot = cwsAgentWorkbookRevisionSnapshot()) {
  const wasRestoringHistory = state.isRestoringHistory;
  state.isRestoringHistory = true;
  try {
    return callback();
  } finally {
    state.isRestoringHistory = wasRestoringHistory;
    cwsAgentRestoreWorkbookRevisionSnapshot(revisionSnapshot);
  }
}



function cwsAgentWorkbookRevisionSnapshot() {
  return {
    workbookRevision: state.workbookRevision,
    workbookSavedRevision: state.workbookSavedRevision,
  };
}



function cwsAgentRestoreWorkbookRevisionSnapshot(snapshot = {}) {
  state.workbookRevision = Number(snapshot.workbookRevision) || 0;
  state.workbookSavedRevision = Number(snapshot.workbookSavedRevision) || 0;
}



function cwsAgentCloneRange(range) {
  return range ? { ...range } : null;
}



function cwsAgentCloneRanges(ranges) {
  return Array.isArray(ranges) ? ranges.map(cwsAgentCloneRange).filter(Boolean) : [];
}



function cwsAgentRestoreSelectionSnapshot(selection, ranges, sheetIndex) {
  if (selection) {
    const normalizedSelection = { ...selection, sheetIndex };
    state.selected = { sheetIndex, row: normalizedSelection.top || normalizedSelection.row || 1, col: normalizedSelection.left || normalizedSelection.col || 1 };
    state.selectionRange = normalizedSelection;
    state.selectionRanges = ranges?.length ? ranges.map((range) => ({ ...range, sheetIndex })) : [normalizedSelection];
    state.selectionStart = state.selected;
  } else {
    state.selected = null;
    state.selectionRange = null;
    state.selectionRanges = [];
    state.selectionStart = null;
  }
  state.selectionDrag = null;
  state.selectedImage = null;
}



function normalizeCwsAgentOp(op, index) {
  const type = String(op?.type || op?.op || "").trim().toLowerCase().replace(/[_-]/g, "");
  if (type === "createworkbooktemplate" || type === "applyworkbooktemplate" || type === "workbooktemplate") {
    return normalizeCwsAgentWorkbookTemplateOp(op, index);
  }
  if (type === "setcell") {
    return normalizeCwsAgentSetCellOp(op, index);
  }
  if (type === "setrange") {
    return normalizeCwsAgentSetRangeOp(op, index);
  }
  if (type === "setstyle") {
    return normalizeCwsAgentSetStyleOp(op, index);
  }
  if (type === "setcellprotection" || type === "cellprotection" || type === "setprotection" || type === "lockcells" || type === "unlockcells" || type === "hideformulas" || type === "showformulas" || type === "unhideformulas") {
    return normalizeCwsAgentSetCellProtectionOp(op, index, type);
  }
  if (type === "clearcellprotection" || type === "resetcellprotection" || type === "removecellprotection") {
    return normalizeCwsAgentClearCellProtectionOp(op, index);
  }
  if (type === "setsparkline" || type === "createsparkline" || type === "addsparkline" || type === "sparkline" || type === "insertsparkline") {
    return normalizeCwsAgentSetSparklineOp(op, index);
  }
  if (type === "clearsparkline" || type === "removesparkline" || type === "deletesparkline") {
    return normalizeCwsAgentClearSparklineOp(op, index);
  }
  if (type === "setborder" || type === "setborders") {
    return normalizeCwsAgentSetBordersOp(op, index);
  }
  if (type === "setnumberformat" || type === "numberformat" || type === "setnumfmt" || type === "numfmt") {
    return normalizeCwsAgentSetNumberFormatOp(op, index);
  }
  if (type === "sortrange" || type === "sortrows" || type === "sort") {
    return normalizeCwsAgentSortRangeOp(op, index);
  }
  if (type === "setautofilter" || type === "autofilter" || type === "filterrange" || type === "setfilter" || type === "enablefilter") {
    return normalizeCwsAgentSetAutoFilterOp(op, index);
  }
  if (type === "clearautofilter" || type === "removeautofilter" || type === "disablefilter" || type === "clearfilter") {
    return normalizeCwsAgentClearAutoFilterOp(op, index);
  }
  if (type === "setfiltercriteria" || type === "setautofiltercriteria" || type === "applyfiltercriteria" || type === "filtercriteria" || type === "filterrows") {
    return normalizeCwsAgentSetFilterCriteriaOp(op, index);
  }
  if (type === "clearfiltercriteria" || type === "clearautofiltercriteria" || type === "removefiltercriteria") {
    return normalizeCwsAgentClearFilterCriteriaOp(op, index);
  }
  if (type === "advancedfilter" || type === "applyadvancedfilter" || type === "advancedfiltercopy" || type === "filteradvanced" || type === "extractfilter") {
    return normalizeCwsAgentAdvancedFilterOp(op, index);
  }
  if (type === "removeduplicates" || type === "deduplicate" || type === "deduperows" || type === "deleteduplicates" || type === "dropduplicates" || type === "uniquerows") {
    return normalizeCwsAgentRemoveDuplicatesOp(op, index);
  }
  if (type === "findreplace" || type === "replaceall" || type === "replacecelltext" || type === "replacevalues" || type === "replace") {
    return normalizeCwsAgentFindReplaceOp(op, index);
  }
  if (type === "texttocolumns" || type === "textcolumns" || type === "splittexttocolumns" || type === "splitcolumn" || type === "splitcolumns" || type === "splitdelimited" || type === "splitfixedwidth") {
    return normalizeCwsAgentTextToColumnsOp(op, index);
  }
  if (type === "createtable" || type === "formattable" || type === "formatastable" || type === "maketable" || type === "converttotable" || type === "table" || type === "addtable") {
    return normalizeCwsAgentCreateTableOp(op, index);
  }
  if (type === "createchart" || type === "insertchart" || type === "addchart" || type === "chart" || type === "columnchart" || type === "barchart" || type === "linechart" || type === "piechart" || type === "scatterchart" || type === "mapchart") {
    return normalizeCwsAgentCreateChartOp(op, index, type);
  }
  if (type === "createpivottable" || type === "insertpivottable" || type === "addpivottable" || type === "pivottable" || type === "pivot" || type === "quickanalysispivottable") {
    return normalizeCwsAgentCreatePivotTableOp(op, index);
  }
  if (type === "createforecastsheet" || type === "forecastsheet" || type === "addforecastsheet" || type === "insertforecastsheet" || type === "forecastworksheet" || type === "createforecastworksheet") {
    return normalizeCwsAgentCreateForecastSheetOp(op, index);
  }
  if (type === "goalseek" || type === "whatifgoalseek" || type === "whatifanalysis" || type === "goalsearch" || type === "targetseek") {
    return normalizeCwsAgentGoalSeekOp(op, index);
  }
  if (type === "datatable" || type === "whatifdatatable" || type === "datatables" || type === "whatiftable" || type === "sensitivitytable" || type === "sensitivityanalysis") {
    return normalizeCwsAgentDataTableOp(op, index);
  }
  if (type === "addshape" || type === "createshape" || type === "insertshape" || type === "drawshape" || type === "shape" || type === "autoshape" || type === "textbox" || type === "textshape" || type === "addconnector" || type === "createconnector" || type === "insertconnector" || type === "drawconnector" || type === "connector" || type === "line" || type === "arrow") {
    return normalizeCwsAgentAddShapeOp(op, index, type);
  }
  if (type === "setshapestyle" || type === "updateshape" || type === "removeshape") return normalizeCwsAgentExistingShapeEditOp(op);
  if (type === "setshapetext") return normalizeCwsAgentSetShapeTextOp(op, index);
  if (type === "setquickanalysis" || type === "quickanalysis" || type === "databar" || type === "databars" || type === "colorscale" || type === "iconset" || type === "greaterthanaverage" || type === "aboveaverage" || type === "duplicatevalues") {
    return normalizeCwsAgentSetQuickAnalysisOp(op, index, type);
  }
  if (type === "clearquickanalysis" || type === "removequickanalysis" || type === "clearquickanalysisformatting" || type === "clearconditionalstyle") {
    return normalizeCwsAgentClearQuickAnalysisOp(op, index);
  }
  if (type === "setquickanalysistotal" || type === "quickanalysistotal" || type === "addquickanalysistotal" || type === "quickanalysissum" || type === "quickanalysisaverage" || type === "quickanalysiscount" || type === "quickanalysispercent" || type === "quickanalysisrunningtotal") {
    return normalizeCwsAgentSetQuickAnalysisTotalOp(op, index, type);
  }
  if (type === "setsubtotal" || type === "subtotal" || type === "addsubtotal" || type === "createsubtotal" || type === "subtotals") {
    return normalizeCwsAgentSetSubtotalOp(op, index);
  }
  if (type === "clearsubtotal" || type === "clearsubtotals" || type === "removesubtotal" || type === "removesubtotals" || type === "deletesubtotal" || type === "deletesubtotals") {
    return normalizeCwsAgentClearSubtotalsOp(op, index);
  }
  if (type === "consolidateranges" || type === "consolidate" || type === "dataconsolidate" || type === "setconsolidation" || type === "createconsolidation" || type === "consolidation") {
    return normalizeCwsAgentConsolidateOp(op, index);
  }
  if (type === "setdatavalidation" || type === "datavalidation" || type === "setvalidation" || type === "setdropdown" || type === "setdropdownlist" || type === "dropdownlist") {
    return normalizeCwsAgentSetDataValidationOp(op, index);
  }
  if (type === "cleardatavalidation" || type === "clearvalidation" || type === "removedatavalidation" || type === "removevalidation" || type === "cleardropdown" || type === "removedropdown") {
    return normalizeCwsAgentClearDataValidationOp(op, index);
  }
  if (type === "sethyperlink" || type === "hyperlink" || type === "setlink" || type === "linkcell" || type === "linkcells") {
    return normalizeCwsAgentSetHyperlinkOp(op, index);
  }
  if (type === "clearhyperlink" || type === "removehyperlink" || type === "clearlink" || type === "removelink" || type === "unlink") {
    return normalizeCwsAgentClearHyperlinkOp(op, index);
  }
  if (type === "setnote" || type === "note" || type === "setmemo" || type === "memo" || type === "cellnote" || type === "cellmemo") {
    return normalizeCwsAgentSetNoteOp(op, index);
  }
  if (type === "clearnote" || type === "removenote" || type === "deletenote" || type === "clearmemo" || type === "removememo" || type === "deletememo") {
    return normalizeCwsAgentClearNoteOp(op, index);
  }
  if (type === "setcomment" || type === "comment" || type === "addcomment" || type === "cellcomment") {
    return normalizeCwsAgentSetCommentOp(op, index);
  }
  if (type === "appendcomment" || type === "replycomment" || type === "addcommentreply" || type === "commentreply") {
    return normalizeCwsAgentAppendCommentOp(op, index);
  }
  if (type === "clearcomment" || type === "removecomment" || type === "deletecomment") {
    return normalizeCwsAgentClearCommentOp(op, index);
  }
  if (type === "setnamedrange" || type === "addnamedrange" || type === "definename" || type === "setdefinedname" || type === "namedrange" || type === "definedname") {
    return normalizeCwsAgentSetNamedRangeOp(op, index);
  }
  if (type === "clearnamedrange" || type === "removenamedrange" || type === "deletenamedrange" || type === "cleardefinedname" || type === "removedefinedname" || type === "deletedefinedname") {
    return normalizeCwsAgentClearNamedRangeOp(op, index);
  }
  if (type === "protectsheet" || type === "setsheetprotection" || type === "sheetprotection") {
    return normalizeCwsAgentProtectSheetOp(op, index);
  }
  if (type === "unprotectsheet" || type === "clearsheetprotection" || type === "removesheetprotection") {
    return normalizeCwsAgentUnprotectSheetOp(op, index);
  }
  if (type === "activatesheet" || type === "selectsheet" || type === "gotosheet" || type === "opensheet" || type === "switchsheet") {
    return normalizeCwsAgentActivateSheetOp(op, index);
  }
  if (type === "selectrange" || type === "selectcell" || type === "selectcells" || type === "selectcellrange" || type === "gotorange" || type === "gotocell" || type === "jumptorange" || type === "jumpcell") {
    return normalizeCwsAgentSelectRangeOp(op, index);
  }
  if (type === "copyrange" || type === "copycell" || type === "copycells" || type === "copycellrange" || type === "duplicaterange") {
    return normalizeCwsAgentCopyMoveRangeOp(op, index, "copyRange");
  }
  if (type === "moverange" || type === "movecell" || type === "movecells" || type === "movecellrange" || type === "cutrange" || type === "cutcells") {
    return normalizeCwsAgentCopyMoveRangeOp(op, index, "moveRange");
  }
  if (type === "addsheet" || type === "createsheet" || type === "insertsheet" || type === "newworksheet" || type === "addworksheet" || type === "createworksheet") {
    return normalizeCwsAgentAddSheetOp(op, index);
  }
  if (type === "renamesheet" || type === "renameworksheet") {
    return normalizeCwsAgentRenameSheetOp(op, index);
  }
  if (type === "duplicatesheet" || type === "copysheet" || type === "clonesheet" || type === "duplicateworksheet" || type === "copyworksheet" || type === "cloneworksheet") {
    return normalizeCwsAgentDuplicateSheetOp(op, index);
  }
  if (type === "movesheet" || type === "moveworksheet" || type === "reordersheet" || type === "reorderworksheet") {
    return normalizeCwsAgentMoveSheetOp(op, index);
  }
  if (type === "setsheettabcolor" || type === "sheettabcolor" || type === "settabcolor" || type === "tabcolor") {
    return normalizeCwsAgentSheetTabColorOp(op, index, false);
  }
  if (type === "clearsheettabcolor" || type === "cleartabcolor" || type === "removesheettabcolor" || type === "removetabcolor") {
    return normalizeCwsAgentSheetTabColorOp(op, index, true);
  }
  if (type === "deletesheet" || type === "removesheet" || type === "deleteworksheet" || type === "removeworksheet") {
    return normalizeCwsAgentDeleteSheetOp(op, index);
  }
  if (type === "hidesheet" || type === "hideworksheet") {
    return normalizeCwsAgentSheetVisibilityOp(op, index, true);
  }
  if (type === "unhidesheet" || type === "unhideworksheet" || type === "showsheet" || type === "showworksheet") {
    return normalizeCwsAgentSheetVisibilityOp(op, index, false);
  }
  if (type === "setfreezepanes" || type === "freezepanes" || type === "freezepane" || type === "freeze" || type === "freezeview") {
    return normalizeCwsAgentSetFreezePanesOp(op, index);
  }
  if (type === "clearfreezepanes" || type === "unfreezepanes" || type === "unfreezepane" || type === "clearfreeze" || type === "unfreeze") {
    return normalizeCwsAgentClearFreezePanesOp(op, index);
  }
  if (type === "setsheetview" || type === "sheetview" || type === "setviewmode" || type === "viewmode" || type === "viewsheet" || type === "setzoom" || type === "setsheetzoom" || type === "zoom" || type === "setviewoptions" || type === "viewoptions" || type === "setdisplayoptions" || type === "displayoptions" || type === "normalview" || type === "pagelayoutview" || type === "pagebreakview" || type === "pagebreakpreview") {
    return normalizeCwsAgentSetSheetViewOp(op, index, type);
  }
  if (type === "setprintarea" || type === "printarea" || type === "defineprintarea") {
    return normalizeCwsAgentSetPrintAreaOp(op, index);
  }
  if (type === "clearprintarea" || type === "removeprintarea" || type === "resetprintarea") {
    return normalizeCwsAgentClearPrintAreaOp(op, index);
  }
  if (type === "setprinttitles" || type === "printtitles" || type === "setprinttitle" || type === "repeatprinttitles" || type === "repeatrowscolumns") {
    return normalizeCwsAgentSetPrintTitlesOp(op, index);
  }
  if (type === "clearprinttitles" || type === "removeprinttitles" || type === "resetprinttitles") {
    return normalizeCwsAgentClearPrintTitlesOp(op, index);
  }
  if (type === "setheaderfooter" || type === "headerfooter" || type === "setpageheaderfooter" || type === "setprintheaderfooter" || type === "setpageheader" || type === "setpagefooter" || type === "setprintheader" || type === "setprintfooter") {
    return normalizeCwsAgentSetHeaderFooterOp(op, index, type);
  }
  if (type === "clearheaderfooter" || type === "removeheaderfooter" || type === "resetheaderfooter" || type === "clearpageheaderfooter" || type === "clearprintheaderfooter" || type === "clearpageheader" || type === "clearpagefooter" || type === "removepageheader" || type === "removepagefooter") {
    return normalizeCwsAgentClearHeaderFooterOp(op, index, type);
  }
  if (type === "setpagetheme" || type === "pagetheme" || type === "settheme" || type === "setworkbooktheme" || type === "setlayouttheme" || type === "setthemecolors" || type === "setcolorscheme" || type === "setthemefonts" || type === "setfontscheme" || type === "setthemeeffects" || type === "seteffectscheme" || type === "resetpagetheme" || type === "resettheme") {
    return normalizeCwsAgentSetPageThemeOp(op, index, type);
  }
  if (type === "setpageorientation" || type === "pageorientation" || type === "setprintorientation" || type === "printorientation" || type === "orientation") {
    return normalizeCwsAgentSetPageOrientationOp(op, index);
  }
  if (type === "setpapersize" || type === "papersize" || type === "setpagepapersize" || type === "pagepapersize" || type === "printpapersize") {
    return normalizeCwsAgentSetPaperSizeOp(op, index);
  }
  if (type === "setpagemargins" || type === "pagemargins" || type === "setprintmargins" || type === "printmargins" || type === "margins") {
    return normalizeCwsAgentSetPageMarginsOp(op, index);
  }
  if (type === "setpagescale" || type === "pagescale" || type === "setprintscale" || type === "printscale" || type === "fitprinttopage" || type === "fitprinttopages" || type === "fitpage") {
    return normalizeCwsAgentSetPageScaleOp(op, index);
  }
  if (type === "setprintoptions" || type === "printoptions" || type === "setpageprintoptions" || type === "pageprintoptions" || type === "setpagesheetoptions") {
    return normalizeCwsAgentSetPrintOptionsOp(op, index);
  }
  if (type === "insertpagebreak" || type === "addpagebreak" || type === "setpagebreak" || type === "pagebreak") {
    return normalizeCwsAgentPageBreakOp(op, index, "insertPageBreak");
  }
  if (type === "removepagebreak" || type === "deletepagebreak" || type === "clearpagebreak") {
    return normalizeCwsAgentPageBreakOp(op, index, "removePageBreak");
  }
  if (type === "resetpagebreaks" || type === "clearallpagebreaks" || type === "removeallpagebreaks") {
    return normalizeCwsAgentResetPageBreaksOp(op, index);
  }
  if (type === "setcolumnwidth" || type === "setcolwidth" || type === "columnwidth" || type === "colwidth") {
    return normalizeCwsAgentSetColumnWidthOp(op, index);
  }
  if (type === "setrowheight" || type === "rowheight") {
    return normalizeCwsAgentSetRowHeightOp(op, index);
  }
  if (type === "autofitcolumns" || type === "autofitcolumn" || type === "fitcolumns" || type === "fitcolumn") {
    return normalizeCwsAgentAutoFitColumnsOp(op, index);
  }
  if (type === "autofitrows" || type === "autofitrow" || type === "fitrows" || type === "fitrow") {
    return normalizeCwsAgentAutoFitRowsOp(op, index);
  }
  if (type === "hiderow" || type === "hiderows") {
    return normalizeCwsAgentHeaderHiddenOp(op, index, "row", true);
  }
  if (type === "unhiderow" || type === "unhiderows" || type === "showrow" || type === "showrows") {
    return normalizeCwsAgentHeaderHiddenOp(op, index, "row", false);
  }
  if (type === "hidecolumn" || type === "hidecolumns" || type === "hidecol" || type === "hidecols") {
    return normalizeCwsAgentHeaderHiddenOp(op, index, "column", true);
  }
  if (type === "unhidecolumn" || type === "unhidecolumns" || type === "unhidecol" || type === "unhidecols" || type === "showcolumn" || type === "showcolumns" || type === "showcol" || type === "showcols") {
    return normalizeCwsAgentHeaderHiddenOp(op, index, "column", false);
  }
  if (type === "grouprow" || type === "grouprows" || type === "outlinerow" || type === "outlinerows") {
    return normalizeCwsAgentOutlineOp(op, index, "row", 1);
  }
  if (type === "ungrouprow" || type === "ungrouprows" || type === "unoutlinerow" || type === "unoutlinerows") {
    return normalizeCwsAgentOutlineOp(op, index, "row", -1);
  }
  if (type === "groupcolumn" || type === "groupcolumns" || type === "groupcol" || type === "groupcols" || type === "outlinecolumn" || type === "outlinecolumns" || type === "outlinecol" || type === "outlinecols") {
    return normalizeCwsAgentOutlineOp(op, index, "column", 1);
  }
  if (type === "ungroupcolumn" || type === "ungroupcolumns" || type === "ungroupcol" || type === "ungroupcols" || type === "unoutlinecolumn" || type === "unoutlinecolumns" || type === "unoutlinecol" || type === "unoutlinecols") {
    return normalizeCwsAgentOutlineOp(op, index, "column", -1);
  }
  if (type === "insertrow" || type === "insertrows") {
    return normalizeCwsAgentRowsOp(op, index, "insertRows");
  }
  if (type === "deleterow" || type === "deleterows") {
    return normalizeCwsAgentRowsOp(op, index, "deleteRows");
  }
  if (type === "insertcolumn" || type === "insertcolumns" || type === "insertcol" || type === "insertcols") {
    return normalizeCwsAgentColumnsOp(op, index, "insertColumns");
  }
  if (type === "deletecolumn" || type === "deletecolumns" || type === "deletecol" || type === "deletecols") {
    return normalizeCwsAgentColumnsOp(op, index, "deleteColumns");
  }
  if (type === "clearrange" || type === "clearcells" || type === "clearcell") {
    return normalizeCwsAgentClearRangeOp(op, index);
  }
  if (type === "mergecells" || type === "mergecell" || type === "mergecenter") {
    return normalizeCwsAgentMergeCellsOp(op, index, type === "mergecenter");
  }
  if (type === "unmergecells" || type === "unmergecell" || type === "unmerge") {
    return normalizeCwsAgentUnmergeCellsOp(op, index);
  }
  throw new Error(`対応していない Agent 操作です: ${type || index + 1}`);
}



function normalizeCwsAgentSetCellOp(op, index) {
  const address = cwsAgentParseCellAddress(op?.address || op?.ref || op?.cell || "");
  const row = cwsAgentPositiveInteger(op?.row) || address?.row || 0;
  const col = cwsAgentColumnValue(op?.col) || address?.col || 0;
  if (!row || !col || row > EXCEL_MAX_ROWS || col > EXCEL_MAX_COLS) {
    throw new Error(`Agent 操作 ${index + 1} のセル位置が正しくありません。`);
  }

  const sheetIndex = cwsAgentSheetIndexForOp(op, address?.sheetName);
  const sheet = state.model?.sheets?.[sheetIndex];
  if (!sheet || !isSheetVisible(sheet)) {
    throw new Error(`Agent 操作 ${index + 1} のシートが見つかりません。`);
  }

  return {
    type: "setCell",
    sheetIndex,
    row,
    col,
    value: cwsAgentCellValue(op?.value),
  };
}



function normalizeCwsAgentSetRangeOp(op, index) {
  const values = cwsAgentMatrixValues(op?.values || op?.rows || op?.data);
  if (!values.length) {
    throw new Error(`Agent 操作 ${index + 1}: setRange には矩形の values 配列が必要です。書式だけの変更は setStyle を使ってください。`);
  }
  const range = cwsAgentRangeForOp(op, index, values);
  return {
    type: "setRange",
    ...range,
    values,
  };
}



function normalizeCwsAgentSetStyleOp(op, index) {
  const style = cwsAgentStylePatch(op?.style || op || {});
  if (!Object.keys(style).length) {
    throw new Error(`Agent 操作 ${index + 1} の書式が正しくありません。`);
  }
  const range = cwsAgentRangeForOp(op, index, null, CWS_AGENT_MAX_FORMAT_CELLS);
  return {
    type: "setStyle",
    ...range,
    style,
  };
}



function normalizeCwsAgentWorkbookTemplateOp(op, index) {
  const sourceSheets = Array.isArray(op?.sheets) ? op.sheets : [];
  if (!sourceSheets.length || sourceSheets.length > CWS_AGENT_MAX_WORKBOOK_TEMPLATE_SHEETS) {
    throw new Error(`Agent 操作 ${index + 1}: workbook template のシート数が正しくありません。`);
  }
  const mode = ["insert", "replaceBlankWorkbook", "replaceWorkbook"].includes(String(op.mode || ""))
    ? String(op.mode || "")
    : "insert";
  const replaceWorkbook = mode === "replaceWorkbook" || (mode === "replaceBlankWorkbook" && cwsAgentWorkbookLooksBlank());
  const usedNames = new Set(replaceWorkbook ? [] : (state.model?.sheets || []).map((sheet) => sheet.name));
  let totalCells = 0;
  const sheets = sourceSheets.map((source, sheetOffset) => {
    if (!source || typeof source !== "object" || Array.isArray(source)) {
      throw new Error(`Agent 操作 ${index + 1}: workbook template のシート定義が正しくありません。`);
    }
    const name = cwsAgentUniqueTemplateSheetName(source.name ?? source.sheetName ?? source.title, usedNames, sheetOffset + 1);
    usedNames.add(name);
    const rows = cwsAgentMatrixValues(source.rows || source.values || source.data);
    if (!rows.length) {
      throw new Error(`Agent 操作 ${index + 1}: ${name} のテンプレート内容が空です。`);
    }
    const width = Math.max(...rows.map((row) => row.length));
    const height = rows.length;
    totalCells += width * height;
    if (totalCells > CWS_AGENT_MAX_WORKBOOK_TEMPLATE_CELLS) {
      throw new Error(`Agent 操作 ${index + 1}: workbook template のセル数が多すぎます。`);
    }
    return {
      name,
      rows: rows.map((row) => row.concat(Array(Math.max(0, width - row.length)).fill(""))),
      columnWidths: cwsAgentTemplateDimensionList(source.columnWidths, width, CWS_AGENT_MIN_COLUMN_WIDTH, CWS_AGENT_MAX_COLUMN_WIDTH),
      rowHeights: cwsAgentTemplateDimensionList(source.rowHeights, height, CWS_AGENT_MIN_ROW_HEIGHT, CWS_AGENT_MAX_ROW_HEIGHT),
      titleRows: cwsAgentTemplateIndexList(source.titleRows, height),
      headerRows: cwsAgentTemplateIndexList(source.headerRows, height),
    };
  });
  return {
    type: "createWorkbookTemplate",
    templateId: String(op.templateId || op.id || "").slice(0, 120),
    mode,
    replaceWorkbook,
    sheets,
  };
}



function cwsAgentUniqueTemplateSheetName(value, usedNames, fallbackIndex) {
  const raw = String(value ?? "").trim().replace(/[:\\/?*\[\]]/g, "_").slice(0, 31);
  const base = raw || `Template${fallbackIndex}`;
  if (![...usedNames].some(name => name.toLowerCase() === base.toLowerCase())) return base;
  return uniqueSheetNameWithBase(base.slice(0, 25), [...usedNames]);
}



function cwsAgentTemplateDimensionList(value, maxItems, minValue, maxValue) {
  if (!Array.isArray(value)) return [];
  return value.slice(0, maxItems).map((item) => {
    const number = Number(item);
    return Number.isFinite(number) ? cwsAgentClampDimension(number, minValue, maxValue) : 0;
  });
}



function cwsAgentTemplateIndexList(value, maxIndex) {
  if (!Array.isArray(value)) return [];
  return [...new Set(value.map((item) => Number(item)).filter((item) => Number.isInteger(item) && item >= 1 && item <= maxIndex))];
}



function cwsAgentWorkbookLooksBlank() {
  const sheets = Array.isArray(state.model?.sheets) ? state.model.sheets : [];
  if (sheets.length !== 1) return false;
  const sheet = sheets[0];
  if (!sheet) return true;
  if ((sheet.merges || []).length || (sheet.images || []).length) return false;
  return !Object.values(sheet.cells || {}).some((cell) => (
    cell &&
    (cell.raw != null || cell.formula || cell.cached != null || cell.display || cell.richText?.length || cell.hyperlink || cell.note || cell.commentThread?.length)
  ));
}



function normalizeCwsAgentSetCellProtectionOp(op, index, aliasType = "") {
  const protection = cwsAgentCellProtectionPatch(op, aliasType);
  if (!Object.keys(protection).length) {
    throw new Error(`Agent 操作 ${index + 1} のセル保護設定が正しくありません。`);
  }
  const range = cwsAgentRangeForOp(op, index);
  return {
    type: "setCellProtection",
    ...range,
    protection,
  };
}



function normalizeCwsAgentClearCellProtectionOp(op, index) {
  const range = cwsAgentRangeForOp(op, index);
  return {
    type: "clearCellProtection",
    ...range,
  };
}



function normalizeCwsAgentSetSparklineOp(op, index) {
  const sourceText = String(op?.sourceRange ?? op?.dataRange ?? op?.valuesRange ?? op?.fromRange ?? op?.source ?? op?.data ?? op?.range ?? op?.address ?? op?.ref ?? "").trim();
  const source = cwsAgentSparklineSourceRangeForOp(op, index, sourceText);
  const axis = cwsAgentSparklineAxis(op?.axis ?? op?.orientation ?? op?.by);
  const type = cwsAgentSparklineType(op?.sparklineType ?? op?.sparkType ?? op?.kind ?? op?.chartType ?? op?.style ?? op?.sparklineStyle);
  const targetText = String(op?.targetRange ?? op?.outputRange ?? op?.locationRange ?? op?.destinationRange ?? op?.destRange ?? op?.target ?? op?.to ?? op?.location ?? "").trim();
  const parsedTarget = cwsAgentParseRangeAddress(targetText);
  const targetSheetIndex = cwsAgentSheetIndexForOp(op, parsedTarget?.sheetName || source.sheetName);
  if (targetSheetIndex !== source.sheetIndex) {
    throw new Error(`Agent 操作 ${index + 1} のスパークラインは同じシート内で指定してください。`);
  }

  const targetHeight = axis === "columns" ? 1 : source.bottom - source.top + 1;
  const targetWidth = axis === "columns" ? source.right - source.left + 1 : 1;
  const targetTop = cwsAgentPositiveInteger(op?.targetTop || op?.outputTop || op?.locationTop || op?.toTop || op?.targetRow) || parsedTarget?.top || source.top;
  const targetLeft = cwsAgentColumnValue(op?.targetLeft || op?.outputLeft || op?.locationLeft || op?.toLeft || op?.targetCol || op?.targetColumn) || parsedTarget?.left || (axis === "columns" ? source.left : source.right + 1);
  const targetBottom = cwsAgentPositiveInteger(op?.targetBottom || op?.outputBottom || op?.locationBottom || op?.toBottom) || parsedTarget?.bottom || (targetTop + targetHeight - 1);
  const targetRight = cwsAgentColumnValue(op?.targetRight || op?.outputRight || op?.locationRight || op?.toRight) || parsedTarget?.right || (targetLeft + targetWidth - 1);
  if (!targetTop || !targetLeft || targetBottom < targetTop || targetRight < targetLeft || targetBottom > EXCEL_MAX_ROWS || targetRight > EXCEL_MAX_COLS) {
    throw new Error(`Agent 操作 ${index + 1} のスパークライン出力範囲が正しくありません。`);
  }
  if ((targetBottom - targetTop + 1) !== targetHeight || (targetRight - targetLeft + 1) !== targetWidth) {
    throw new Error(`Agent 操作 ${index + 1} のスパークライン出力範囲と元データ範囲が一致しません。`);
  }

  return {
    type: "setSparkline",
    sheetIndex: source.sheetIndex,
    sparklineType: type,
    axis,
    sourceTop: source.top,
    sourceLeft: source.left,
    sourceBottom: source.bottom,
    sourceRight: source.right,
    targetTop,
    targetLeft,
    targetBottom,
    targetRight,
  };
}



function normalizeCwsAgentClearSparklineOp(op, index) {
  const rangeOp = {
    ...op,
    range: op?.range ?? op?.targetRange ?? op?.outputRange ?? op?.locationRange ?? op?.address ?? op?.ref ?? op?.cell,
  };
  return {
    type: "clearSparkline",
    ...cwsAgentRangeForOp(rangeOp, index),
  };
}



function normalizeCwsAgentSetBordersOp(op, index) {
  const range = cwsAgentRangeForOp(op, index, null, CWS_AGENT_MAX_FORMAT_CELLS);
  return {
    type: "setBorders",
    ...range,
    preset: cwsAgentBorderPreset(op?.preset || op?.border || op?.borders || op?.style || op?.mode),
  };
}



function normalizeCwsAgentSetNumberFormatOp(op, index) {
  const range = cwsAgentRangeForOp(op, index, null, CWS_AGENT_MAX_FORMAT_CELLS);
  const numFmt = cwsAgentNumberFormat(op);
  if (numFmt === null) {
    throw new Error(`Agent 操作 ${index + 1} の表示形式が正しくありません。`);
  }
  return {
    type: "setNumberFormat",
    ...range,
    numFmt,
    label: cwsAgentNumberFormatLabel(numFmt),
  };
}



function normalizeCwsAgentSortRangeOp(op, index) {
  const range = cwsAgentSortRangeForOp(op, index);
  const sheet = state.model?.sheets?.[range.sheetIndex];
  const keyCol = cwsAgentSortKeyColumn(op, sheet, range);
  if (!keyCol || keyCol < range.left || keyCol > range.right) {
    throw new Error(`Agent 操作 ${index + 1} の並べ替えキー列が正しくありません。`);
  }
  return {
    type: "sortRange",
    ...range,
    keyCol,
    direction: cwsAgentSortDirection(op?.direction ?? op?.order ?? op?.sortOrder),
    hasHeader: cwsAgentHeaderMode(op?.hasHeader ?? op?.header ?? op?.headers),
  };
}

export {
  appendCwsAgentPreviewOpsProgressively,
  applyCwsAgentOps,
  captureCwsAgentTaskWorkbook,
  clearCwsAgentPreview,
  commitCwsAgentPreview,
  cwsAgentCloneRange,
  cwsAgentCloneRanges,
  cwsAgentContractAllowedRanges,
  cwsAgentContractOpTypeKey,
  cwsAgentContractRequiredOps,
  cwsAgentDelay,
  cwsAgentNormalizeContractRange,
  cwsAgentOpsMayChangeSheetStructure,
  cwsAgentCurrentPreview,
  cwsAgentPreviewForId,
  cwsAgentProgressivePreviewDelayMs,
  cwsAgentRangeForContractOp,
  cwsAgentRangeWithinAny,
  cwsAgentRestoreSelectionSnapshot,
  cwsAgentRestoreWorkbookRevisionSnapshot,
  cwsAgentSegmentCrossesBox,
  cwsAgentSetRangeValuesLookLikeTable,
  cwsAgentStyleCoversGeneratedHeader,
  cwsAgentStyleLooksLikeHeaderStyle,
  cwsAgentTemplateDimensionList,
  cwsAgentTemplateIndexList,
  cwsAgentUniqueTemplateSheetName,
  cwsAgentWorkbookLooksBlank,
  cwsAgentWorkbookRevisionSnapshot,
  normalizeCwsAgentClearCellProtectionOp,
  normalizeCwsAgentClearSparklineOp,
  normalizeCwsAgentOp,
  normalizeCwsAgentOpsBatch,
  normalizeCwsAgentSetBordersOp,
  normalizeCwsAgentSetCellOp,
  normalizeCwsAgentSetCellProtectionOp,
  normalizeCwsAgentSetNumberFormatOp,
  normalizeCwsAgentSetRangeOp,
  normalizeCwsAgentSetSparklineOp,
  normalizeCwsAgentSetStyleOp,
  normalizeCwsAgentSortRangeOp,
  normalizeCwsAgentTaskSnapshot,
  normalizeCwsAgentWorkbookTemplateOp,
  persistCwsAgentTaskWorkbook,
  previewCwsAgentOps,
  previewCwsAgentOpsProgressively,
  registerWebSheetFormulaPlugin,
  renderCwsAgentProgressivePreviewStep,
  resetCellStyleInternPools,
  restoreCwsAgentTaskWorkbook,
  setCwsAgentPreviewVisible,
  validateCwsAgentAllowedRangeContract,
  validateCwsAgentAppliedBranchGeometry,
  validateCwsAgentHeaderStyleScope,
  validateCwsAgentOpsContract,
  validateCwsAgentRequiredOpsContract,
  withCwsAgentOpSemantic,
  withCwsAgentPreviewMutation,
};
