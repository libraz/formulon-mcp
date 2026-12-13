import { cellToA1 } from "../a1.js";
import { calculateOnce } from "../calculation.js";
import { okStatus, type Sheet, StatusCode, statusError } from "../formulon.js";
import { cellDisplayText, searchSheets, sheetName, taggedValue, textValue } from "./shared.js";
import { getSession, publicInfo, touch } from "./state.js";

export type SearchTarget = "texts" | "formulas" | "both";

export type SearchOptions = {
  sheet?: number | string;
  target: SearchTarget;
  matchCase: boolean;
  wholeCell: boolean;
  regex: boolean;
  maxResults: number;
};

export type ReplaceOptions = SearchOptions & {
  replacement: string;
  maxReplacements: number;
  recalc: boolean;
};
type CellSearchResult = {
  sheet: number;
  sheetName: string;
  row: number;
  col: number;
  a1: string;
  ref: string;
  target: "text" | "formula";
  text: string;
};

type CellReplaceResult = CellSearchResult & {
  before: string;
  after: string;
  status: unknown;
};
function makeMatcher(
  query: string,
  options: Pick<SearchOptions, "matchCase" | "wholeCell" | "regex">,
) {
  if (options.regex) {
    const flags = options.matchCase ? "g" : "gi";
    const pattern = new RegExp(query, flags);
    return (text: string) => {
      pattern.lastIndex = 0;
      const matched = pattern.test(text);
      pattern.lastIndex = 0;
      return matched;
    };
  }

  const needle = options.matchCase ? query : query.toLocaleLowerCase();
  return (text: string) => {
    const haystack = options.matchCase ? text : text.toLocaleLowerCase();
    return options.wholeCell ? haystack === needle : haystack.includes(needle);
  };
}

function replaceText(
  text: string,
  query: string,
  replacement: string,
  options: Pick<SearchOptions, "matchCase" | "wholeCell" | "regex">,
): string {
  if (options.regex) {
    return text.replace(new RegExp(query, options.matchCase ? "g" : "gi"), replacement);
  }
  if (options.wholeCell) {
    return options.matchCase
      ? text === query
        ? replacement
        : text
      : text.toLocaleLowerCase() === query.toLocaleLowerCase()
        ? replacement
        : text;
  }
  const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return text.replace(new RegExp(escaped, options.matchCase ? "g" : "gi"), replacement);
}
/**
 * Searches cell values, as unformatted text, and/or formula text across an open workbook session.
 * A formula is matched once, at the cell that holds it; spilled and array-formula results match
 * by value.
 */
export function findSessionCells(id: string, query: string, options: SearchOptions) {
  const session = getSession(id);
  if (query.length === 0) {
    throw statusError(StatusCode.InvalidArgument, "query must not be empty");
  }
  const matcher = makeMatcher(query, options);
  const results: CellSearchResult[] = [];
  let truncated = false;

  for (const sheet of searchSheets(session, options.sheet)) {
    const name = sheetName(session, sheet);
    const handle = session.workbook.sheet(sheet);
    for (const cell of handle.listCells()) {
      const a1 = cellToA1(cell.row, cell.col);
      const addResult = (target: "text" | "formula", text: string) => {
        if (!matcher(text)) {
          return;
        }
        if (results.length >= options.maxResults) {
          truncated = true;
          return;
        }
        results.push({
          sheet,
          sheetName: name,
          row: cell.row,
          col: cell.col,
          a1,
          ref: `${name}!${a1}`,
          target,
          text,
        });
      };

      if (cell.formula && holdsContent(handle, cell.row, cell.col)) {
        if (options.target === "formulas" || options.target === "both") {
          addResult("formula", cell.formula);
        }
      } else {
        const text = cellDisplayText(taggedValue(handle, cell));
        if ((options.target === "texts" || options.target === "both") && text !== undefined) {
          addResult("text", text);
        }
      }
      if (truncated) {
        break;
      }
    }
    if (truncated) {
      break;
    }
  }

  touch(session, false);
  return {
    session: publicInfo(session),
    query,
    options,
    results,
    count: results.length,
    truncated,
  };
}

/**
 * Whether a cell holds content rather than a formula result. A spilled value and the non-anchor
 * cells of a legacy array formula are results of the anchor's formula, which only the anchor holds.
 */
function holdsContent(handle: Sheet, row: number, col: number): boolean {
  const spill = handle.getSpill(row, col);
  if (spill !== null && (spill.anchor.row !== row || spill.anchor.col !== col)) {
    return false;
  }
  const array = handle.getArrayFormula(row, col);
  return array === null || (array.range.firstRow === row && array.range.firstCol === col);
}

/**
 * Replaces matching text cell values and/or formula text across an open workbook session.
 *
 * Every match is found before anything is written, and the writes are one calculation, as
 * Excel's Replace All is one action.
 */
export function replaceSessionCells(id: string, query: string, options: ReplaceOptions) {
  const session = getSession(id);
  if (query.length === 0) {
    throw statusError(StatusCode.InvalidArgument, "query must not be empty");
  }
  const matcher = makeMatcher(query, options);
  const planned: (CellSearchResult & { after: string })[] = [];
  let truncated = false;

  for (const sheet of searchSheets(session, options.sheet)) {
    const name = sheetName(session, sheet);
    const handle = session.workbook.sheet(sheet);
    for (const cell of handle.listCells()) {
      if (!holdsContent(handle, cell.row, cell.col)) {
        continue;
      }
      const plan = (target: "text" | "formula", text: string) => {
        if (!matcher(text)) {
          return;
        }
        if (planned.length >= options.maxReplacements) {
          truncated = true;
          return;
        }
        const a1 = cellToA1(cell.row, cell.col);
        planned.push({
          sheet,
          sheetName: name,
          row: cell.row,
          col: cell.col,
          a1,
          ref: `${name}!${a1}`,
          target,
          text,
          after: replaceText(text, query, options.replacement, options),
        });
      };

      if (cell.formula) {
        if (options.target === "formulas" || options.target === "both") {
          plan("formula", cell.formula);
        }
      } else {
        const text = textValue(taggedValue(handle, cell));
        if ((options.target === "texts" || options.target === "both") && text !== undefined) {
          plan("text", text);
        }
      }
      if (truncated) {
        break;
      }
    }
    if (truncated) {
      break;
    }
  }

  const replacements: CellReplaceResult[] = [];
  if (planned.length > 0) {
    calculateOnce(session.workbook, options.recalc, () => {
      for (const { after, ...match } of planned) {
        const handle = session.workbook.sheet(match.sheet);
        // The engine may commit a partial change before reporting a failure;
        // retain dirty state from the moment a mutating call is attempted.
        touch(session, true);
        if (match.target === "text") {
          handle.setText(match.row, match.col, after);
        } else {
          const array = handle.getArrayFormula(match.row, match.col);
          if (array === null) {
            handle.setFormula(match.row, match.col, after);
          } else {
            // A formula write to the anchor would replace the block with one cell.
            handle.setArrayFormula({ range: array.range, formula: after });
          }
        }
        replacements.push({ ...match, before: match.text, after, status: okStatus() });
      }
    });
  } else {
    touch(session, false);
  }
  return {
    session: publicInfo(session),
    query,
    replacement: options.replacement,
    options,
    replacements,
    count: replacements.length,
    truncated,
  };
}
