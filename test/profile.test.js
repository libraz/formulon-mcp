import assert from "node:assert/strict";
import { existsSync } from "node:fs";
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "vitest";
import { callTool, errorPayload, textPayload, withClient } from "./helpers/mcp.js";

// ---------------------------------------------------------------------------
// Excel profile resolution through the tools (tool x requested x environment x
// source; 21 rows covering every value pair, grouped by environment value
// because the environment belongs to the server process).
// ---------------------------------------------------------------------------

const PROFILE_ENV = "FORMULON_MCP_PROFILE";
const ASC_FORMULA = '=ASC("ＡＢ")';
const REQUESTED_PROFILES = {
  omitted: undefined,
  ja: "win-365-ja_JP",
  macde: "mac-365-de_DE",
  unknown: "win-365-xx_XX",
};
const ENV_PROFILES = {
  unset: undefined,
  valid: "mac-365-ja_JP",
  unknown: "win-365-xx_XX",
  empty: "",
  whitespace: "   ",
};
const NEW_SHEET_NAME = {
  "win-365-en_US": "Sheet1",
  "win-365-ja_JP": "Sheet1",
  "mac-365-ja_JP": "Sheet1",
  "mac-365-de_DE": "Tabelle1",
};

const MCP_PROFILE_CASES = [
  ["open", "macde", "empty", "loaded"],
  ["open", "omitted", "unknown", "new"],
  ["update", "ja", "unset", "loaded"],
  ["update", "unknown", "valid", "new"],
  ["inspect", "omitted", "whitespace", "loaded"],
  ["update", "omitted", "unknown", "loaded"],
  ["inspect", "unknown", "unknown", "loaded"],
  ["update", "macde", "whitespace", "new"],
  ["inspect", "macde", "valid", "loaded"],
  ["open", "omitted", "valid", "loaded"],
  ["inspect", "omitted", "empty", "loaded"],
  ["open", "ja", "whitespace", "loaded"],
  ["open", "unknown", "unset", "new"],
  ["inspect", "omitted", "unset", "loaded"],
  ["open", "ja", "empty", "new"],
  ["update", "unknown", "empty", "new"],
  ["open", "unknown", "whitespace", "new"],
  ["open", "ja", "valid", "new"],
  ["inspect", "macde", "unset", "loaded"],
  ["inspect", "ja", "unknown", "loaded"],
  ["open", "macde", "unknown", "loaded"],
  // Beyond the pairwise rows: the environment-only paths of each tool.
  ["inspect", "omitted", "valid", "loaded"],
  ["update", "omitted", "valid", "new"],
  ["update", "omitted", "valid", "loaded"],
  ["open", "omitted", "valid", "new"],
];

function resolveMcpProfile(requestedKey, envKey) {
  const requested = REQUESTED_PROFILES[requestedKey];
  const fromEnvironment = ENV_PROFILES[envKey]?.trim() || undefined;
  const chosen = requested ?? fromEnvironment;
  return {
    chosen,
    fromEnv: requested === undefined && fromEnvironment !== undefined,
    id: chosen ?? "win-365-en_US",
    known: chosen === undefined || !chosen.endsWith("xx_XX"),
  };
}

function assertProfileError(message, expected) {
  const head = "unknown excel profile: ";
  const suffix = expected.fromEnv ? ` (from ${PROFILE_ENV})` : "";
  assert.ok(message.startsWith(`InvalidArgument: ${head}${expected.chosen}${suffix}`), message);
  assert.equal(message.includes(PROFILE_ENV), expected.fromEnv, message);
}

async function runMcpProfileCase(client, file, [tool, requestedKey, envKey, source], index) {
  const expected = resolveMcpProfile(requestedKey, envKey);
  const requested = REQUESTED_PROFILES[requestedKey];
  const profile = requested === undefined ? {} : { profile: requested };
  const folds = expected.id.endsWith("ja_JP");
  const out = path.join(path.dirname(file), `out-${index}.xlsx`);
  const sessionId = `mcp-profile-${index}`;

  if (tool === "open") {
    const opened = await callTool(client, "formulon_open_workbook", {
      sessionId,
      ...(source === "loaded" ? { path: file } : {}),
      ...profile,
    });
    if (!expected.known) {
      assertProfileError(errorPayload(opened), expected);
      const { sessions } = textPayload(await callTool(client, "formulon_list_sessions"));
      assert.equal(
        sessions.some((session) => session.id === sessionId),
        false,
      );
      // The id is free again.
      textPayload(
        await callTool(client, "formulon_open_workbook", { sessionId, profile: "win-365-en_US" }),
      );
      textPayload(await callTool(client, "formulon_close_workbook", { sessionId }));
      return;
    }
    textPayload(opened);
    try {
      const call = async (target, method, args) =>
        textPayload(
          await callTool(client, "formulon_workbook_call", { sessionId, target, method, args }),
        ).result;
      const sheet = { kind: "Sheet", sheet: 0 };
      assert.equal(await call(undefined, "getProfileId", []), expected.id);
      if (source === "new") {
        assert.equal(
          (await call(undefined, "listSheets", []))[0].name,
          NEW_SHEET_NAME[expected.id] ?? "Sheet1",
        );
        await call(sheet, "setFormula", [0, 0, ASC_FORMULA]);
        await call(undefined, "recalc", []);
      } else {
        // A loaded file keeps its cached result until a full recalc.
        assert.equal(await call(sheet, "getValue", [0, 0]), "ＡＢ");
        textPayload(await callTool(client, "formulon_recalc_session", { sessionId, full: true }));
      }
      assert.equal(await call(sheet, "getValue", [0, 0]), folds ? "AB" : "ＡＢ");
    } finally {
      await callTool(client, "formulon_close_workbook", { sessionId });
    }
    return;
  }

  if (tool === "inspect") {
    // `full` evaluates the loaded formula under the resolved profile.
    const inspected = await callTool(client, "formulon_inspect_workbook", {
      path: file,
      includeCells: true,
      full: true,
      ...profile,
    });
    if (!expected.known) {
      assertProfileError(errorPayload(inspected), expected);
      return;
    }
    const summary = textPayload(inspected);
    assert.equal(summary.sheets[0].cells[0].value.value, folds ? "AB" : "ＡＢ");
    return;
  }

  const updated = await callTool(client, "formulon_update_workbook", {
    ...(source === "loaded" ? { inputPath: file } : {}),
    outputPath: out,
    mutations: [{ type: "formula", sheet: 0, row: 0, col: 1, formula: ASC_FORMULA }],
    ...profile,
  });
  if (!expected.known) {
    assertProfileError(errorPayload(updated), expected);
    assert.equal(existsSync(out), false, "a rejected profile writes no output");
    return;
  }
  const result = textPayload(updated);
  if (source === "new") {
    assert.equal(result.summary.sheets[0].name, NEW_SHEET_NAME[expected.id] ?? "Sheet1");
  }
  // Read the cached result back under an explicit profile, which wins over
  // any environment value without recalculating.
  const reread = textPayload(
    await callTool(client, "formulon_inspect_workbook", {
      path: out,
      includeCells: true,
      profile: "win-365-en_US",
    }),
  );
  const cell = reread.sheets[0].cells.find((item) => item.col === 1);
  assert.equal(cell.value.value, folds ? "AB" : "ＡＢ");
}

test("MCP tools resolve the Excel profile from the argument, the environment, then the default", async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-mcp-profile-tools-"));
  const file = path.join(dir, "asc.xlsx");
  try {
    await withClient(async (client) => {
      textPayload(
        await callTool(client, "formulon_update_workbook", {
          outputPath: file,
          mutations: [{ type: "formula", sheet: 0, row: 0, col: 0, formula: ASC_FORMULA }],
        }),
      );
    });
    for (const [envKey, envValue] of Object.entries(ENV_PROFILES)) {
      await withClient(
        async (client) => {
          for (const [index, row] of MCP_PROFILE_CASES.entries()) {
            if (row[2] !== envKey) {
              continue;
            }
            try {
              await runMcpProfileCase(client, file, row, index);
            } catch (error) {
              error.message = `[${row.join(" / ")}] ${error.message}`;
              throw error;
            }
          }
        },
        envValue === undefined ? {} : { env: { [PROFILE_ENV]: envValue } },
      );
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
  // One server start per environment value; a start takes several seconds on a CI runner.
}, 120_000);

const MALFORMED_PROFILES = [
  "ja_JP",
  "win-365-ja-JP",
  "WIN-365-ja_JP",
  "win-365-JA_JP",
  "win-365-ja_jp",
  "win-366-ja_JP",
  "linux-365-en_US",
  "win-365-ja_JPX",
  "win-365-j_JP",
  "win-365-jpn_JP",
  " win-365-ja_JP",
  "win-365-ja_JP\n",
  "",
];

test("MCP schema rejects malformed profile ids before any engine work", async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-mcp-profile-schema-"));
  const file = path.join(dir, "schema.xlsx");
  try {
    await withClient(async (client) => {
      textPayload(
        await callTool(client, "formulon_update_workbook", {
          outputPath: file,
          mutations: [{ type: "number", sheet: 0, row: 0, col: 0, value: 1 }],
        }),
      );
      textPayload(await callTool(client, "formulon_open_workbook", { sessionId: "schema" }));
      const targets = [
        ["formulon_open_workbook", { sessionId: "schema-bad" }],
        ["formulon_inspect_workbook", { path: file }],
        [
          "formulon_update_workbook",
          {
            outputPath: path.join(dir, "never.xlsx"),
            mutations: [{ type: "number", sheet: 0, row: 0, col: 0, value: 1 }],
          },
        ],
        ["formulon_function_lookup", { sessionId: "schema", operation: "localeFacts" }],
      ];
      for (const [tool, base] of targets) {
        for (const profile of MALFORMED_PROFILES) {
          const message = errorPayload(await callTool(client, tool, { ...base, profile }));
          assert.match(
            message,
            /Input validation error/,
            `${tool} accepted ${JSON.stringify(profile)}`,
          );
          assert.match(message, /profile/);
        }
      }
      const { sessions } = textPayload(await callTool(client, "formulon_list_sessions"));
      assert.deepEqual(
        sessions.map((session) => session.id),
        ["schema"],
      );
      assert.equal(existsSync(path.join(dir, "never.xlsx")), false);
    });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
