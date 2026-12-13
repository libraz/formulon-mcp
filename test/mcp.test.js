import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "vitest";
import { callTool, errorPayload, textPayload, withClient } from "./helpers/mcp.js";

const require = createRequire(import.meta.url);
/** A workbook whose A1 holds =LEN("😀a") and which carries no Compatibility Version stamp. */
const UNSTAMPED_LEN_FIXTURE = fileURLToPath(
  new URL("./fixtures/unstamped-len.xlsx", import.meta.url),
);
const FORMULON_VERSION = require("@libraz/formulon/package.json").version;
const SERVER_VERSION = require("../package.json").version;

test("MCP stdio preserves accessor results and surfaces engine failures", async () => {
  await withClient(async (client) => {
    await client.callTool({
      name: "formulon_open_workbook",
      arguments: { sessionId: "status-results" },
    });
    try {
      const call = (target, method, args = []) =>
        client.callTool({
          name: "formulon_workbook_call",
          arguments: { sessionId: "status-results", target, method, args },
        });
      const sheet = (index) => ({ kind: "Sheet", sheet: index });

      const cells = textPayload(await call(sheet(0), "listCells"));
      assert.deepEqual(cells.result, []);
      const empty = textPayload(await call(sheet(0), "listMerges"));
      assert.deepEqual(empty.result, []);
      const clock = textPayload(await call(undefined, "getPinnedNow"));
      assert.equal(clock.result, null);

      for (const [target, method, args, expected] of [
        [sheet(9), "listCells", [], /^SheetIndexOutOfRange: /],
        [sheet(9), "listMerges", [], /^SheetIndexOutOfRange: /],
        [sheet(0), "getValue", [1_048_576, 0], /^InvalidArgument: /],
        [sheet(9), "setNumber", [0, 0, 1], /^SheetIndexOutOfRange: /],
      ]) {
        assert.match(errorPayload(await call(target, method, args)), expected);
      }

      for (const operation of ["precedents", "dependents", "spillInfo"]) {
        const invalidTrace = await client.callTool({
          name: "formulon_trace",
          arguments: {
            sessionId: "status-results",
            operation,
            row: 1_048_576,
            col: 0,
          },
        });
        assert.match(errorPayload(invalidTrace), /failed|limits/i);
      }

      const names = textPayload(
        await client.callTool({
          name: "formulon_function_lookup",
          arguments: { sessionId: "status-results", operation: "names" },
        }),
      );
      assert.equal(names.method, "Formulon.listFunctionNames");
      assert.equal(names.result.includes("USDOLLAR"), true);
      const localized = textPayload(
        await client.callTool({
          name: "formulon_function_lookup",
          arguments: { sessionId: "status-results", operation: "localize", name: "SUM" },
        }),
      );
      assert.equal(localized.method, "Formulon.localizeFunctionName");
      assert.equal(localized.result, "SUM");
      const lookup = async (args) =>
        textPayload(
          await client.callTool({
            name: "formulon_function_lookup",
            arguments: { sessionId: "status-results", ...args },
          }),
        ).result;
      assert.equal(
        await lookup({ operation: "localize", name: "SUM", profile: "win-365-de_DE" }),
        "SUMME",
      );
      assert.equal(
        await lookup({
          operation: "localizeFormula",
          formula: "=SUM(A1,1.5)",
          profile: "win-365-de_DE",
        }),
        "=SUMME(A1;1,5)",
      );
      assert.equal(
        await lookup({
          operation: "canonicalizeFormula",
          formula: "=SUMME(A1;1,5)",
          profile: "win-365-de_DE",
        }),
        "=SUM(A1,1.5)",
      );
      // Without a profile the session's own profile is described.
      const facts = await lookup({ operation: "localeFacts" });
      assert.equal(facts.listSeparator, ",");
      assert.equal(
        (await lookup({ operation: "localeFacts", profile: "win-365-de_DE" })).decimalSeparator,
        ",",
      );
      assert.match(
        errorPayload(
          await client.callTool({
            name: "formulon_function_lookup",
            arguments: { sessionId: "status-results", operation: "localizeFormula" },
          }),
        ),
        /formula is required/,
      );

      // An absent comment reads null rather than failing.
      const absent = textPayload(
        await client.callTool({
          name: "formulon_comment_operation",
          arguments: { sessionId: "status-results", operation: "get", row: 0, col: 0 },
        }),
      );
      assert.equal(absent.method, "Sheet.getComment");
      assert.equal(absent.result, null);

      const currency = textPayload(
        await client.callTool({
          name: "formulon_eval_formula",
          arguments: { formula: "=USDOLLAR(-1234.5)" },
        }),
      );
      assert.deepEqual(currency.value, { kind: "text", value: "($1,234.50)" });
    } finally {
      await client.callTool({
        name: "formulon_close_workbook",
        arguments: { sessionId: "status-results" },
      });
    }
  });
});

test("MCP stdio lists and calls core tools", async () => {
  await withClient(async (client) => {
    const tools = await client.listTools();
    const names = tools.tools.map((tool) => tool.name);
    assert.equal(names.includes("formulon_eval_formula"), true);
    assert.equal(names.includes("formulon_workbook_call"), true);
    assert.equal(names.includes("formulon_merge_operation"), true);
    assert.equal(names.includes("formulon_function_lookup"), true);
    assert.equal(names.includes("formulon_find_cells"), true);
    assert.equal(names.includes("formulon_replace_cells"), true);
    assert.equal(names.includes("formulon_inspect_layout"), true);
    assert.equal(names.includes("formulon_detect_regions"), true);
    assert.equal(names.includes("formulon_analyze_workbook"), true);
    assert.equal(names.includes("formulon_dimension_operation"), true);
    assert.equal(names.includes("formulon_style_range"), true);
    assert.equal(names.includes("formulon_print_settings"), true);
    assert.equal(names.includes("formulon_build_document"), true);
    assert.equal(names.includes("formulon_default_font"), true);
    assert.equal(
      tools.tools.every((tool) => tool.inputSchema && typeof tool.inputSchema === "object"),
      true,
    );

    const evalResult = textPayload(
      await client.callTool({
        name: "formulon_eval_formula",
        arguments: { formula: "=SUM(1,2,3)" },
      }),
    );
    assert.deepEqual(evalResult.value, { kind: "number", value: 6 });

    // Pins how a character outside the Basic Multilingual Plane is counted on the default
    // profile: in a new workbook, and in an opened file that carries no Compatibility Version.
    const lenResult = textPayload(
      await client.callTool({
        name: "formulon_eval_formula",
        arguments: { formula: '=LEN("\u{1F600}a")' },
      }),
    );
    assert.deepEqual(lenResult.value, { kind: "number", value: 2 });
    const unstamped = textPayload(
      await client.callTool({
        name: "formulon_get_cell",
        arguments: { path: UNSTAMPED_LEN_FIXTURE, a1: "A1", recalc: true },
      }),
    );
    assert.equal(unstamped.formula, '=LEN("\u{1F600}a")');
    assert.deepEqual(unstamped.value, { kind: "number", value: 3 });
  });
});

test("MCP stdio edits, reads, saves, and closes a workbook session", async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-mcp-mcp-test-"));
  const outputPath = path.join(dir, "mcp.xlsx");
  try {
    await withClient(async (client) => {
      const opened = textPayload(
        await client.callTool({
          name: "formulon_open_workbook",
          arguments: { sessionId: "mcp-session" },
        }),
      );
      assert.equal(opened.session.id, "mcp-session");

      const setCells = textPayload(
        await client.callTool({
          name: "formulon_set_cells",
          arguments: {
            sessionId: "mcp-session",
            mutations: [
              { type: "number", a1: "Sheet1!A1", value: 7 },
              { type: "formula", a1: "Sheet1!B1", formula: "=A1*6" },
            ],
            recalc: true,
          },
        }),
      );
      assert.equal(setCells.applied.length, 2);

      const range = textPayload(
        await client.callTool({
          name: "formulon_get_range",
          arguments: { sessionId: "mcp-session", range: "Sheet1!A1:B1" },
        }),
      );
      assert.deepEqual(
        range.cells.map((entry) => entry.value),
        [
          { kind: "number", value: 7 },
          { kind: "number", value: 42 },
        ],
      );

      const sessionEval = textPayload(
        await client.callTool({
          name: "formulon_eval_formula",
          arguments: { sessionId: "mcp-session", formula: "=A1+B1" },
        }),
      );
      assert.deepEqual(sessionEval.result, { kind: "number", value: 49 });

      await client.callTool({
        name: "formulon_set_cells",
        arguments: {
          sessionId: "mcp-session",
          mutations: [{ type: "text", a1: "Sheet1!C1", value: "Draft budget" }],
          recalc: true,
        },
      });
      const found = textPayload(
        await client.callTool({
          name: "formulon_find_cells",
          arguments: { sessionId: "mcp-session", query: "budget" },
        }),
      );
      assert.deepEqual(
        found.results.map((result) => result.ref),
        ["Sheet1!C1"],
      );

      const replaced = textPayload(
        await client.callTool({
          name: "formulon_replace_cells",
          arguments: {
            sessionId: "mcp-session",
            query: "budget",
            replacement: "forecast",
            target: "texts",
          },
        }),
      );
      assert.equal(replaced.count, 1);
      const replacedCell = textPayload(
        await client.callTool({
          name: "formulon_get_cell",
          arguments: { sessionId: "mcp-session", a1: "Sheet1!C1" },
        }),
      );
      assert.deepEqual(replacedCell.value, { kind: "text", value: "Draft forecast" });

      const sheetCall = textPayload(
        await client.callTool({
          name: "formulon_workbook_call",
          arguments: { sessionId: "mcp-session", method: "listSheets", args: [] },
        }),
      );
      assert.equal(sheetCall.result.length, 1);
      assert.equal(sheetCall.result[0].name, "Sheet1");

      const saved = textPayload(
        await client.callTool({
          name: "formulon_save_session",
          arguments: { sessionId: "mcp-session", outputPath },
        }),
      );
      assert.equal(saved.bytes > 0, true);

      const closed = textPayload(
        await client.callTool({
          name: "formulon_close_workbook",
          arguments: { sessionId: "mcp-session" },
        }),
      );
      assert.equal(closed.session.id, "mcp-session");
    });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test("MCP stdio exposes advanced dedicated workbook tools", async () => {
  await withClient(async (client) => {
    await client.callTool({
      name: "formulon_open_workbook",
      arguments: { sessionId: "advanced-session" },
    });

    try {
      const mergeAdd = textPayload(
        await client.callTool({
          name: "formulon_merge_operation",
          arguments: {
            sessionId: "advanced-session",
            operation: "add",
            range: { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 1 },
          },
        }),
      );
      assert.equal(mergeAdd.method, "Sheet.addMerge");
      assert.deepEqual(mergeAdd.result, { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 1 });

      const merges = textPayload(
        await client.callTool({
          name: "formulon_merge_operation",
          arguments: { sessionId: "advanced-session", operation: "list" },
        }),
      );
      assert.equal(merges.method, "Sheet.listMerges");
      assert.deepEqual(merges.result, [{ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 1 }]);

      const commentSet = textPayload(
        await client.callTool({
          name: "formulon_comment_operation",
          arguments: {
            sessionId: "advanced-session",
            operation: "set",
            row: 1,
            col: 0,
            author: "tester",
            text: "note",
          },
        }),
      );
      assert.equal(commentSet.method, "Sheet.setComment");

      const comment = textPayload(
        await client.callTool({
          name: "formulon_comment_operation",
          arguments: { sessionId: "advanced-session", operation: "get", row: 1, col: 0 },
        }),
      );
      assert.deepEqual(comment.result, { author: "tester", text: "note" });

      const commentList = textPayload(
        await client.callTool({
          name: "formulon_comment_operation",
          arguments: { sessionId: "advanced-session", operation: "list" },
        }),
      );
      assert.deepEqual(commentList.result, [
        { cell: { row: 1, col: 0 }, author: "tester", text: "note" },
      ]);

      const hyperlinkAdd = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: {
            sessionId: "advanced-session",
            operation: "add",
            row: 2,
            col: 0,
            target: "https://example.com",
            display: "Example",
          },
        }),
      );
      assert.equal(hyperlinkAdd.method, "Sheet.setHyperlink");

      const hyperlinkRangeAdd = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: {
            sessionId: "advanced-session",
            operation: "add",
            row: 3,
            col: 0,
            lastRow: 3,
            lastCol: 2,
            display: "Jump",
            location: "Sheet1!A1",
          },
        }),
      );
      assert.equal(hyperlinkRangeAdd.method, "Sheet.setHyperlink");

      const hyperlinks = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: { sessionId: "advanced-session", operation: "list" },
        }),
      );
      assert.equal(hyperlinks.result.length, 2);
      assert.deepEqual(
        hyperlinks.result.map((link) => [
          link.range.firstRow,
          link.range.lastRow,
          link.range.lastCol,
          link.location,
        ]),
        [
          [2, 2, 0, null],
          [3, 3, 2, "Sheet1!A1"],
        ],
      );

      // A second link at A3:B3 sits beside the A3 link; removeAt drops only the one at its index.
      await client.callTool({
        name: "formulon_hyperlink_operation",
        arguments: {
          sessionId: "advanced-session",
          operation: "add",
          row: 2,
          col: 0,
          lastCol: 1,
          target: "https://example.org",
        },
      });
      await client.callTool({
        name: "formulon_hyperlink_operation",
        arguments: { sessionId: "advanced-session", operation: "removeAt", index: 0 },
      });
      const afterRemoveAt = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: { sessionId: "advanced-session", operation: "list" },
        }),
      );
      assert.deepEqual(
        afterRemoveAt.result.map((link) => [link.range.firstRow, link.range.lastCol, link.target]),
        [
          [3, 2, null],
          [2, 1, "https://example.org/"],
        ],
      );

      // remove deletes every link the cells intersect, whole: B4 reaches the A4:C4 link only.
      const hyperlinkRemove = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: { sessionId: "advanced-session", operation: "remove", row: 3, col: 1 },
        }),
      );
      assert.equal(hyperlinkRemove.method, "Sheet.removeHyperlink");
      const afterRemove = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: { sessionId: "advanced-session", operation: "list" },
        }),
      );
      assert.deepEqual(
        afterRemove.result.map((link) => [link.range.firstRow, link.range.lastCol]),
        [[2, 1]],
      );

      const validationAdd = textPayload(
        await client.callTool({
          name: "formulon_validation_operation",
          arguments: {
            sessionId: "advanced-session",
            operation: "add",
            validation: {
              ranges: [{ firstRow: 0, firstCol: 2, lastRow: 9, lastCol: 2 }],
              type: "Whole",
              operator: "Between",
              formula1: "1",
              formula2: "10",
            },
          },
        }),
      );
      assert.equal(validationAdd.method, "Sheet.addValidation");
      assert.equal(typeof validationAdd.result, "string");

      const validations = textPayload(
        await client.callTool({
          name: "formulon_validation_operation",
          arguments: { sessionId: "advanced-session", operation: "list" },
        }),
      );
      assert.equal(validations.result.length, 1);
      assert.equal(validations.result[0].id, validationAdd.result);

      const cfAdd = textPayload(
        await client.callTool({
          name: "formulon_conditional_format_operation",
          arguments: {
            sessionId: "advanced-session",
            operation: "add",
            rule: {
              ranges: [{ firstRow: 0, firstCol: 0, lastRow: 9, lastCol: 0 }],
              type: "Expression",
              formula1: "=A1>0",
            },
          },
        }),
      );
      assert.equal(cfAdd.method, "Sheet.addCfRule");
      assert.match(cfAdd.result, /^\{[0-9A-F-]+\}$/);

      const cfs = textPayload(
        await client.callTool({
          name: "formulon_conditional_format_operation",
          arguments: { sessionId: "advanced-session", operation: "list" },
        }),
      );
      assert.equal(cfs.result.length, 1);
      assert.equal(cfs.result[0].id, cfAdd.result);

      await client.callTool({
        name: "formulon_set_cells",
        arguments: {
          sessionId: "advanced-session",
          mutations: [
            { type: "number", a1: "Sheet1!A1", value: 2 },
            { type: "formula", a1: "Sheet1!B1", formula: "=A1+1" },
          ],
          recalc: true,
        },
      });

      const precedents = textPayload(
        await client.callTool({
          name: "formulon_trace",
          arguments: {
            sessionId: "advanced-session",
            operation: "precedents",
            row: 0,
            col: 1,
          },
        }),
      );
      assert.equal(precedents.operation, "precedents");
      assert.equal(precedents.count, 1);
      assert.deepEqual(precedents.cells, [
        { sheet: 0, sheetName: "Sheet1", row: 0, col: 0, ref: "Sheet1!A1" },
      ]);

      const metadata = textPayload(
        await client.callTool({
          name: "formulon_function_lookup",
          arguments: { sessionId: "advanced-session", operation: "metadata", name: "SUM" },
        }),
      );
      assert.equal(metadata.result.name, "SUM");

      const mergeClear = textPayload(
        await client.callTool({
          name: "formulon_merge_operation",
          arguments: { sessionId: "advanced-session", operation: "clear" },
        }),
      );
      assert.equal(mergeClear.method, "Sheet.clearMerges");

      const hyperlinkClear = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: { sessionId: "advanced-session", operation: "clear" },
        }),
      );
      assert.equal(hyperlinkClear.method, "Sheet.clearHyperlinks");

      const validationClear = textPayload(
        await client.callTool({
          name: "formulon_validation_operation",
          arguments: { sessionId: "advanced-session", operation: "clear" },
        }),
      );
      assert.equal(validationClear.method, "Sheet.clearValidations");

      const cfClear = textPayload(
        await client.callTool({
          name: "formulon_conditional_format_operation",
          arguments: { sessionId: "advanced-session", operation: "clear" },
        }),
      );
      assert.equal(cfClear.method, "Sheet.clearCfRules");
    } finally {
      await client.callTool({
        name: "formulon_close_workbook",
        arguments: { sessionId: "advanced-session" },
      });
    }
  });
});

test("MCP stdio supports one-shot path tools", async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-mcp-one-shot-"));
  const outputPath = path.join(dir, "one-shot.xlsx");
  try {
    await withClient(async (client) => {
      const updated = textPayload(
        await client.callTool({
          name: "formulon_update_workbook",
          arguments: {
            outputPath,
            mutations: [
              { type: "number", sheet: 0, row: 0, col: 0, value: 40 },
              { type: "formula", sheet: 0, row: 0, col: 1, formula: "=A1+2" },
              { type: "formula", sheet: 0, row: 0, col: 2, formula: '=ASC("ＡＢ")' },
            ],
            profile: "win-365-ja_JP",
          },
        }),
      );
      assert.equal(updated.bytes > 0, true);
      // The profile is a runtime setting, not stored in the file: the cached
      // result keeps the ja-JP fold, and a recalc needs the profile again.
      const ascAfter = async (args) => {
        const inspected = textPayload(
          await client.callTool({
            name: "formulon_inspect_workbook",
            arguments: { path: outputPath, includeCells: true, ...args },
          }),
        );
        return inspected.sheets[0].cells.find((cell) => cell.col === 2).value.value;
      };
      assert.equal(await ascAfter({}), "AB");
      // Nothing in the file is pending, so recalc keeps the cached fold; full re-evaluates.
      assert.equal(await ascAfter({ recalc: true }), "AB");
      assert.equal(await ascAfter({ full: true }), "ＡＢ");
      assert.equal(await ascAfter({ full: true, profile: "win-365-ja_JP" }), "AB");

      const inspected = textPayload(
        await client.callTool({
          name: "formulon_inspect_workbook",
          arguments: { path: outputPath, recalc: true, includeCells: true },
        }),
      );
      assert.equal(inspected.sheets[0].cellCount >= 2, true);

      const cell = textPayload(
        await client.callTool({
          name: "formulon_get_cell",
          arguments: { path: outputPath, sheet: 0, row: 0, col: 1 },
        }),
      );
      assert.deepEqual(cell.value, { kind: "number", value: 42 });
    });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test("MCP stdio supports dimensions and sheet-name references", async () => {
  await withClient(async (client) => {
    await client.callTool({
      name: "formulon_open_workbook",
      arguments: { sessionId: "dim-session" },
    });
    try {
      await client.callTool({
        name: "formulon_sheet_operation",
        arguments: { sessionId: "dim-session", operation: "rename", index: 0, newName: "Data" },
      });

      const width = textPayload(
        await client.callTool({
          name: "formulon_dimension_operation",
          arguments: {
            sessionId: "dim-session",
            sheet: "Data",
            axis: "column",
            operation: "size",
            first: 0,
            last: 1,
            size: 100,
          },
        }),
      );
      assert.equal(width.status.ok, true);
      assert.equal(width.sheet, 0);

      // An operation-tool must accept a sheet name, not just an index.
      const merges = textPayload(
        await client.callTool({
          name: "formulon_merge_operation",
          arguments: { sessionId: "dim-session", sheet: "Data", operation: "list" },
        }),
      );
      assert.equal(merges.method, "Sheet.listMerges");
      assert.equal(Array.isArray(merges.result), true);

      const badSheet = await client.callTool({
        name: "formulon_merge_operation",
        arguments: { sessionId: "dim-session", sheet: "Missing", operation: "list" },
      });
      assert.match(errorPayload(badSheet), /sheet not found/);
    } finally {
      await client.callTool({
        name: "formulon_close_workbook",
        arguments: { sessionId: "dim-session" },
      });
    }
  });
});

test("MCP stdio reports tool errors without crashing the server", async () => {
  await withClient(async (client) => {
    const missing = await client.callTool({
      name: "formulon_get_range",
      arguments: { sessionId: "missing", range: "A1:B1" },
    });
    assert.match(errorPayload(missing), /session not found/);

    await client.callTool({
      name: "formulon_open_workbook",
      arguments: { sessionId: "error-session" },
    });
    const rejected = await client.callTool({
      name: "formulon_workbook_call",
      arguments: { sessionId: "error-session", method: "constructor", args: [] },
    });
    assert.match(errorPayload(rejected), /is not a callable method/);

    await client.callTool({
      name: "formulon_close_workbook",
      arguments: { sessionId: "error-session" },
    });
    const afterClose = await client.callTool({
      name: "formulon_get_range",
      arguments: { sessionId: "error-session", range: "A1:B1" },
    });
    assert.match(errorPayload(afterClose), /session not found/);

    const version = textPayload(await client.callTool({ name: "formulon_version", arguments: {} }));
    assert.equal(version.version, FORMULON_VERSION);
    // The server version is read from package.json at runtime and falls back to
    // "0.0.0" on any failure, so a broken path would otherwise ship silently.
    assert.equal(version.serverVersion, SERVER_VERSION);
  });
});

test("MCP workbook_call serializes typed-array results as plain arrays and stays clean", async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-mcp-typed-arrays-"));
  try {
    await withClient(async (client) => {
      const sessionId = "call-typed-arrays";
      textPayload(await callTool(client, "formulon_open_workbook", { sessionId }));
      try {
        const call = async (target, method, args) =>
          textPayload(
            await callTool(client, "formulon_workbook_call", { sessionId, target, method, args }),
          );
        const sheet = { kind: "Sheet", sheet: 0 };
        textPayload(
          await callTool(client, "formulon_set_range", {
            sessionId,
            start: "A1",
            values: [
              ["k", "v"],
              ["a", 1],
              ["b", 2],
              ["c", 3],
            ],
          }),
        );
        const added = await call(sheet, "addChart", [{ type: 0, range: "A1:B4" }]);
        const chart = { kind: "Chart", sheet: 0, chart: added.result.properties.objectId };
        // Saving settles the session so the read below shows whether it dirties anything.
        textPayload(
          await callTool(client, "formulon_save_session", {
            sessionId,
            outputPath: path.join(dir, "chart.xlsx"),
          }),
        );

        const data = await call(chart, "getData", []);
        assert.equal(Array.isArray(data.result.series[0].values), true);
        assert.deepEqual(data.result.series[0].values, [1, 2, 3]);
        // Byte buffers are summarised by length rather than expanded.
        assert.deepEqual(data.result.series[0].states, { byteLength: 3 });
        assert.equal(data.session.dirty, false);

        for (const [target, method, args] of [
          [sheet, "snapshotRangeXfs", ["A1"]],
          [sheet, "restoreRangeXfs", []],
          [sheet, "restoreDrawing", []],
          [chart, "snapshot", []],
        ]) {
          const rejected = await callTool(client, "formulon_workbook_call", {
            sessionId,
            target,
            method,
            args,
          });
          assert.match(errorPayload(rejected), /is not a callable method/);
        }
        const { sessions } = textPayload(await callTool(client, "formulon_list_sessions"));
        assert.equal(sessions.find((session) => session.id === sessionId).dirty, false);
      } finally {
        await callTool(client, "formulon_close_workbook", { sessionId });
      }
    });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test("adds an in-workbook hyperlink with the target omitted or null", async () => {
  await withClient(async (client) => {
    const sessionId = "hyperlink-internal";
    textPayload(
      await client.callTool({ name: "formulon_open_workbook", arguments: { sessionId } }),
    );
    try {
      for (const [row, extra] of [
        [0, {}],
        [1, { target: null }],
      ]) {
        const added = textPayload(
          await client.callTool({
            name: "formulon_hyperlink_operation",
            arguments: {
              sessionId,
              operation: "add",
              row,
              col: 0,
              location: "Sheet1!B2",
              ...extra,
            },
          }),
        );
        assert.equal(added.method, "Sheet.setHyperlink");
      }
      const listed = textPayload(
        await client.callTool({
          name: "formulon_hyperlink_operation",
          arguments: { sessionId, operation: "list" },
        }),
      );
      assert.deepEqual(
        listed.result.map((link) => [link.target, link.location]),
        [
          [null, "Sheet1!B2"],
          [null, "Sheet1!B2"],
        ],
      );
    } finally {
      await client.callTool({ name: "formulon_close_workbook", arguments: { sessionId } });
    }
  });
});
