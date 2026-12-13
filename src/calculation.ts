import { CalcMode, type Workbook } from "@libraz/formulon";

/**
 * Whether formulas wait for an explicit recalc: the workbook is in manual calculation and holds
 * dirty cells. Under automatic calculation a read calculates what it reads, and an explicit
 * recalc would only advance an iterating circular reference.
 */
export function hasPendingCalculation(workbook: Workbook): boolean {
  return workbook.getCalcMode() === CalcMode.Manual && workbook.hasDirtyCells();
}

/**
 * Runs the edits of one tool call as one calculation, as Excel calculates one user action.
 * Under automatic calculation an edit in a workbook that holds a circular reference calculates
 * before it returns, so the edits run in manual mode and restoring the mode calculates once.
 * Under manual calculation `recalc` calculates what the edits left pending.
 * Call it only for at least one edit: restoring the mode advances an iterating cycle even when
 * nothing changed. The edits must not read cell values, which manual mode leaves stale.
 */
export function calculateOnce<T>(workbook: Workbook, recalc: boolean, edit: () => T): T {
  const mode = workbook.getCalcMode();
  const automatic = mode !== CalcMode.Manual;
  if (automatic) {
    workbook.setCalcMode(CalcMode.Manual);
  }
  const settle = () => {
    if (automatic) {
      workbook.setCalcMode(mode);
    } else if (recalc && hasPendingCalculation(workbook)) {
      workbook.recalc();
    }
  };
  let result: T;
  try {
    result = edit();
  } catch (error) {
    // Restore the mode even after a failed edit; the edit's own error is the one reported.
    try {
      settle();
    } catch {}
    throw error;
  }
  settle();
  return result;
}

/**
 * Brings a workbook loaded for a one-shot tool up to date: `full` evaluates every formula under
 * the profile, `recalc` calculates what is pending, and neither leaves the file's cached values.
 */
export function calculateLoaded(workbook: Workbook, options: { recalc: boolean; full: boolean }) {
  if (options.full) {
    workbook.recalcFull();
  } else if (options.recalc && hasPendingCalculation(workbook)) {
    workbook.recalc();
  }
}
