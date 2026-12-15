# Changelog

All notable changes to formulon-mcp are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.14.0] - 2026-12-15

### BREAKING

- The server runs on `@libraz/formulon` 0.21; see the engine's
  [upgrade guide](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.21.md).
  A shape inserted with `formulon_shape_operation` is the shape Excel's Insert
  command makes: it carries Excel's shape style, so a shape inserted without
  `fill` or `line` draws the theme's accent fill and outline where it drew
  nothing, and a text box draws a white fill and a grey outline. Pass
  `fill: "none"` or `line: "none"` to draw no paint.
- An inserted shape without a `name` takes the word Excel uses in the workbook
  locale and the object id less one, for example `Rectangle 1`, `TextBox 2` or
  `Straight Arrow Connector 3`, where it was `Shape <id>`. Find a shape by the
  `objectId` an insert returns, or pass `name`.
- Setting a default row height through `formulon_workbook_call`
  (`updateFormatDefaults` with `defaultRowHeightPt`) also sets `customHeight`,
  as Excel stores it.
- On `mac-*` profiles, a loaded sheet that states a default row height
  without `customHeight` lays out at the Normal font's row height, as Excel
  for Mac draws it. Row heights, previews, image anchors and display geometry
  follow; print layout and saved files keep the stated height. More Normal
  fonts are measured on Mac profiles (further sizes of Arial, Courier New and
  MS PGothic, and Microsoft JhengHei), so their row heights and column widths
  are Excel's where they were Calibri 11's.

### Added

- `formulon_shape_operation` reads, inserts and updates the text frame:
  `textAnchor`, `textAlign`, `textInsetLeft`, `textInsetTop`,
  `textInsetRight`, `textInsetBottom`, `fontSize` and `fontColor`.
- Every shape `formulon_shape_operation` returns carries `effective`: the
  fill, outline, outline width, font colour, font size and font scheme it is
  drawn with once its style resolves against the theme.
- An update clears a key with `null`: `fill`, `line` and `lineWidth` go back
  to the shape style's paint, a text-frame key to Excel's default. `"none"`
  still states an explicit absence of paint.
- `getFormatDefaults` through `formulon_workbook_call` reports
  `effectiveVisibleRowHeightPt`, the height a row without its own height
  takes when it is shown.

## [0.13.0] - 2026-12-13

### BREAKING

- The server runs on `@libraz/formulon` 0.20, which calculates circular
  references as Excel does; see the engine's
  [upgrade guide](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.20.md).
  Without iterative calculation, the cells of a circular reference and the
  formulas that read them keep their previous values, or 0, where they read
  `#REF!`. Find them through `circularReferences` (see Added) rather than by
  looking for `#REF!`.
- A session opened from a file keeps the file's cached formula results, as
  Excel does on open. The `profile` given at open governs what calculates
  afterwards. Files saved by Formulon 0.19 or earlier were reloaded with every
  formula pending, so they were re-evaluated under the open profile; they now
  keep their cached values like any Excel-saved file.
  `formulon_recalc_session` with `full: true` re-evaluates every formula.
- `recalc` means "calculate what is pending" on every tool that takes it. On
  `formulon_inspect_workbook`, `formulon_get_cell` with `path` and
  `formulon_update_workbook`, a file saved by Formulon 0.19 or earlier now keeps
  its cached results under `recalc: true`. The new `full: true` evaluates every
  formula under the profile.
- A sheet that declares no default row height lays out at the profile's
  Normal-font height, 15 pt for Calibri 11 on Windows profiles, where it used
  102/7 pt. Previews, image anchors and display geometry follow. Set the row
  heights explicitly with `formulon_apply_layout` where a layout depends on the
  old height.

### Added

- `formulon_recalc_session`, `formulon_inspect_workbook`, `formulon_get_cell`
  (with `path`) and `formulon_update_workbook` take `full: true` to evaluate
  every formula. Calls to host or add-in functions then read `#NAME?`, and an
  iterating circular reference advances once.
- `formulon_inspect_session` and `formulon_inspect_workbook` report
  `circularReferences` (`Sheet!A1`), available straight after a load. The list
  is empty while iterative calculation is on, as the engine reports it.

### Changed

- One tool call is one calculation. The edits of `formulon_set_cells`,
  `formulon_set_range`, `formulon_replace_cells`, `formulon_apply_layout`,
  `formulon_build_document`, `formulon_create_pivot` and
  `formulon_update_workbook` run together and calculate once, so an iterating
  circular reference advances once per call. Under automatic calculation no
  tool recalculates after its edits or before a read, because both are already
  current. Under manual calculation a `recalc` read recalculates only when
  something is pending.
- `formulon_replace_cells` finds every match before it writes anything, as
  Excel's Replace All does.
- An error from a calculation that followed an applied edit says that the edit
  was applied.
- A data table add fills its results without recalculating the workbook.

### Fixed

- `formulon_replace_cells` no longer writes into a spill range or a cell of a
  legacy array formula. Those cells hold formula results, so only the anchor's
  formula is rewritten, and a legacy array formula keeps its block. A write
  there used to block the spill, fail on the array member, or turn the array
  into a single-cell formula. `formulon_find_cells` follows the same rule: it
  matches a legacy array formula once, at its anchor, and the other cells of
  the array by value, as it already did for spilled cells. It listed the
  formula at every cell of the array and never matched their values.
- `formulon_preview_range` lets text overflow into empty neighbouring cells as
  Excel does. Overflow follows the horizontal alignment and stops at a cell
  that holds a value or formula, at a merge, and at the edge of the previewed
  range. Wrapped, shrink-to-fit, merged, fill and justify cells, numbers,
  booleans and errors stay inside their cells.
- `formulon_preview_range` centres a boolean or error value under General
  alignment, as Excel does; it drew them left-aligned.
- A merge, comment, hyperlink, validation or conditional-format edit that the
  engine applied before its calculation failed marks the session dirty, so it
  shows as an unsaved change. A refused edit leaves the session clean.

## [0.12.0] - 2026-11-23

### BREAKING

- The server runs on `@libraz/formulon` 0.19. Tool results that pass an engine
  record through (cell XF records, sheet views, column and row overrides,
  table properties, external links, page layout records, validation and
  conditional-format lists) carry the 0.19 field names; see the engine's
  [upgrade guide](https://github.com/libraz/formulon/blob/main/docs/releases/upgrading-0.19.md).
- `formulon_workbook_call` addresses the object a method belongs to. `target`
  names a handle kind of the installed engine (`Workbook`, `Sheet`, `Table`,
  `Pivot`, `PivotCache`, the drawing kinds, the `ooxml` layers) and the key each
  accessor on the way takes, or `Formulon` for the engine's module functions;
  an omitted `target` is the workbook. The callable methods are read from the
  engine's declarations, and the result carries `target`. `formulon_workbook_api`
  lists every kind's methods with their `target`.

  ```jsonc
  // before
  { "sessionId": "s", "method": "getMerges", "args": [0] }
  // after
  { "sessionId": "s", "target": { "kind": "Sheet", "sheet": 0 }, "method": "listMerges", "args": [] }
  ```

- `formulon_validation_operation` and `formulon_conditional_format_operation`
  take the engine's `DataValidationInput` and `ConditionalFormatInput`: `ranges`
  is an A1 string and every enum field is a member name. Listings use the same
  names, so a listed record can be added back as it is. Records carry the
  engine's fields: formulas start with `=`, an unset text is `null`, and
  `showInCellDropdown` replaces `showDropDown`. Conditional-format `evaluate`
  nests the data bar in `bar`, names the format `dxfIndex`, and evaluates
  time-period rules against the pinned clock, else today, where it skipped them.

- Tools that report `{ session, method, result }` (merge, comment, hyperlink,
  validation, conditional format, function lookup, session-mode formula
  evaluation) name the engine call in `method`, for example `Sheet.listMerges`,
  and `result` is that call's return value.
- Errors, the server's own included, read `<StatusName>: <message> (<context>)`
  followed by a JSON content item with `code`, `message`, `context` and, for a
  formula syntax error, `parseError`. A merge index out of range now reads
  `IndexOutOfRange: merge index out of range (index=9 count=1)`.
- `formulon_table_operation` takes `columns` as one record per column
  (`{ name?, totalsRowFunction?, totalsRowLabel?, totalsRowFormula?,
  calculatedFormula? }`) and `totals` is removed. Totals functions use the
  engine's names (`countNumbers`; `null` for none), and turning on `totalsRow`
  adds a row below the data. Blank and duplicate headers get Excel's names
  (`Column1`, `qty2`); an empty `columns[].name`, a table name that reads as a
  cell address and a table overlapping another are refused.
- `formulon_create_pivot` and `formulon_trace` report a PivotTable's spill as
  `null` or `{ blocked, cause, anchor, rows, cols, range }` (it was
  `{ engaged, ... }`) and its drawn region as `layout.rect`. A report that
  would overlap another is refused with `PreconditionFailed`.
- `formulon_hyperlink_operation` follows range-keyed hyperlinks: `list` returns
  links with their `range`, a `target` that is `null` inside the workbook, and
  normalised URLs; `add` over a cell that holds a link replaces it and writes
  the link text and Hyperlink style into the cell; `remove` of a missing link
  fails with `NotFound`.
- `formulon_inspect_layout` and `formulon_inspect_session` count and list only
  cells with content in `cellCount`, `usedRange` and `cells`; a cell that
  carries only a format is in `formattedCells` and `formattedCellCount`. A
  sheet's tab visibility is `visibility`, no longer part of `view`.
- Clearing a setting takes `null`: `numberFormat`, `printArea`,
  `printTitles.repeatRows` and `repeatCols`, header and footer sections, the raw
  `*Xml` print fragments, a table `style` and `styleName`, a sparkline
  `dateAxis`, a defined name's `formula` and `comment`, a hyperlink `target`.
  An empty string no longer removes a raw print fragment or a table style; the
  engine refuses it. Print settings read back `null`, not `""`, for no print
  area, no repeated rows or columns and an absent raw fragment.
- Calls Excel refuses now fail: an overlapping merge (`AlreadyExists`), a
  defined name Excel does not accept (`InvalidArgument`), a formula with a
  syntax error in `formulon_eval_formula` and the localize and canonicalize
  lookups (`ParserUnexpectedToken`, where it gave `#NAME?`). Formula entry
  refuses what Excel refuses, such as a wrong argument count or a value where
  a function takes only a reference. Reading a missing note returns `null`.
- `LEN`, `MID`, `FIND`, `SEARCH` and `REPLACE` count a character outside the
  Basic Multilingual Plane by the workbook's Compatibility Version: one
  position in a new workbook or a file stamped version 2, two in a file without
  the stamp or stamped version 1. Before, the default profile counted two.
- A picture held in a cell is a value of its own kind: `TYPE` gives 128 and
  `ISERROR` FALSE where the cell read `#VALUE!`. Defined-name formulas read back
  with Excel's quoting (`=Sheet2!$A$1:$C$3`, not `='Sheet2'!$A$1:$C$3`).
- A save to `.xlsb` of something the format cannot hold, such as a protected
  range whose security descriptor it cannot keep, fails with
  `IoFeatureNotWritable` and writes nothing instead of dropping it.

### Added

- `formulon_theme_operation` applies a `.thmx` theme file to a session's
  workbook or saves the workbook's theme as one.
- `formulon_image_operation` places, reads and removes a PNG or JPEG picture
  held in a cell (`insertInCell`, `getInCell`, `removeInCell`).
- `formulon_function_lookup` translates a formula's references to and from
  R1C1 (`r1c1`, with `baseRow` and `baseCol` naming the base cell).
- `formulon_recalc_session` returns `circularReferences`, every cell
  (`Sheet!A1`) in an unresolved circular reference.
- `formulon_get_cell` and `formulon_get_range` mark a formula cell
  `stale: true` when manual calculation left its value behind a change to its
  inputs; saving computes such formulas first unless `calcOnSave` is off.
- `formulon_sparkline_operation` takes and lists `rightToLeft`.
- `.xlsb` saves write PivotTables, calculated fields included, and the custom
  views of a workbook opened from `.xlsx`. A PivotTable with alternative text,
  or whose cache is saved without its data, is left out and counted in
  `losses.deferredFeatures`.

### Changed

- An omitted picture `name` or `description` takes the engine's default
  instead of an empty text.

### Fixed

- Opening a file with a profile (`profile`, or `FORMULON_MCP_PROFILE`) loads it
  under that profile, so a manual-calculation workbook keeps the values it
  cached and computes only what the file left stale; before, every formula was
  recomputed. An unknown profile is reported as `unknown excel profile` for a
  file as for a new workbook.

[Unreleased]: https://github.com/libraz/formulon-mcp/compare/v0.14.0...HEAD
[0.14.0]: https://github.com/libraz/formulon-mcp/compare/v0.13.0...v0.14.0
[0.13.0]: https://github.com/libraz/formulon-mcp/compare/v0.12.0...v0.13.0
[0.12.0]: https://github.com/libraz/formulon-mcp/compare/v0.11.0...v0.12.0
