export type {
  PreviewMetadata,
  PreviewOptions,
  PreviewResult,
} from "./preview/types.js";
export type { LayoutOptions } from "./session/analysis.js";
export {
  analyzeSessionWorkbook,
  detectSessionRegions,
  inspectSessionLayout,
} from "./session/analysis.js";
export type {
  FormulaAuditDirection,
  FormulaAuditFinding,
  FormulaAuditOptions,
  FormulaAuditResult,
} from "./session/audit.js";
export { auditSessionFormulas } from "./session/audit.js";
export type {
  FlexibleCellMutation,
  RangeReadOptions,
  RangeWriteCell,
} from "./session/cells.js";
export {
  applySessionMutations,
  getSessionCell,
  getSessionCellByA1,
  getSessionRange,
  setSessionRange,
} from "./session/cells.js";
export {
  addSessionDataTable,
  getSessionDataTable,
  recalcSessionDataTables,
  removeSessionDataTable,
} from "./session/data-tables.js";
export type { ImageInsertInput, ImageMoveInput } from "./session/images.js";
export {
  getSessionCellPicture,
  getSessionImage,
  insertSessionCellPicture,
  insertSessionImage,
  listSessionImages,
  moveSessionImage,
  removeSessionCellPicture,
  removeSessionImage,
  reorderSessionImage,
} from "./session/images.js";
export type { LayoutOperation } from "./session/layout.js";
export { applySessionLayout } from "./session/layout.js";
export type {
  CreatePivotOptions,
  PivotAggregationName,
  PivotGrandTotals,
  PivotValueOption,
} from "./session/pivots.js";
export { createSessionPivot } from "./session/pivots.js";
export {
  buildSessionDocument,
  sessionDefaultFont,
  sessionPrintSettings,
  sessionTheme,
  styleSessionRange,
} from "./session/presentation.js";
export { previewSessionRange } from "./session/preview.js";
export type {
  ReplaceOptions,
  SearchOptions,
  SearchTarget,
} from "./session/search.js";
export {
  findSessionCells,
  replaceSessionCells,
} from "./session/search.js";
export type {
  ShapeFields,
  ShapeInsertInput,
  ShapePlacementInput,
} from "./session/shapes.js";
export {
  insertSessionShape,
  listSessionShapes,
  removeSessionShape,
  SHAPE_TEXT_ALIGNS,
  SHAPE_TEXT_ANCHORS,
  updateSessionShape,
} from "./session/shapes.js";
export type {
  SparklineGroupOptions,
  SparklineItemInput,
} from "./session/sparklines.js";
export {
  addSessionSparklines,
  listSessionSparklines,
  removeSessionSparklines,
  updateSessionSparklines,
} from "./session/sparklines.js";
export type { SessionInfo, WorkbookSession } from "./session/state.js";
export {
  closeSession,
  getSession,
  inspectSession,
  listSessions,
  openSession,
  saveSession,
} from "./session/state.js";
export type {
  TableOperation,
  TableOperationOptions,
} from "./session/tables.js";
export { listSessionTables, tableOperation } from "./session/tables.js";
export type {
  DimensionAxis,
  DimensionOperation,
  SheetVisibilityName,
} from "./session/workbook.js";
export {
  applySheetOperation,
  editSessionStructure,
  getSessionMetadata,
  recalcSession,
  resolveSessionSheet,
  sessionDimension,
  sessionProfileId,
  setSessionDefinedName,
  setSessionSheetView,
  traceSession,
} from "./session/workbook.js";
export {
  callLabeled,
  callWorkbookMethod,
  type WorkbookCallTarget,
} from "./session/workbook-call.js";
