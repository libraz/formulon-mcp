import assert from "node:assert/strict";
import { test } from "vitest";
import { callTool, errorPayload, textPayload, withClient } from "./helpers/mcp.js";

// ---------------------------------------------------------------------------
// formulon_function_lookup
// ---------------------------------------------------------------------------

const LOCAL_SUM = {
  "win-365-en_US": "SUM",
  "win-365-de_DE": "SUMME",
  "win-365-fr_FR": "SOMME",
};

/**
 * Pairwise matrix over (operation x name x formula x profile x session profile);
 * 23 rows covering every value pair.
 */
const LOOKUP_CASES = [
  ["canonicalize", "present", "absent", "valid", "en_US"],
  ["localize", "present", "present", "unknown", "de_DE"],
  ["names", "empty", "present", "valid", "de_DE"],
  ["localeFacts", "absent", "absent", "unknown", "en_US"],
  ["canonicalize", "empty", "absent", "omitted", "de_DE"],
  ["canonicalizeFormula", "absent", "present", "omitted", "de_DE"],
  ["localizeFormula", "empty", "present", "unknown", "en_US"],
  ["localize", "absent", "absent", "valid", "en_US"],
  ["metadata", "empty", "absent", "unknown", "de_DE"],
  ["localeFacts", "present", "present", "valid", "de_DE"],
  ["localizeFormula", "present", "absent", "omitted", "de_DE"],
  ["canonicalize", "absent", "present", "unknown", "de_DE"],
  ["metadata", "absent", "present", "omitted", "en_US"],
  ["localize", "empty", "present", "omitted", "de_DE"],
  ["localeFacts", "empty", "absent", "omitted", "de_DE"],
  ["canonicalizeFormula", "empty", "absent", "unknown", "de_DE"],
  ["metadata", "present", "absent", "valid", "en_US"],
  ["canonicalizeFormula", "present", "present", "valid", "en_US"],
  ["names", "present", "present", "unknown", "en_US"],
  ["names", "absent", "present", "omitted", "en_US"],
  ["localizeFormula", "empty", "present", "valid", "en_US"],
  ["names", "empty", "absent", "valid", "en_US"],
  ["localizeFormula", "absent", "absent", "valid", "en_US"],
  // Beyond the pairwise rows: both directions with a present name and formula.
  ["localize", "present", "present", "omitted", "de_DE"],
  ["localize", "present", "present", "valid", "de_DE"],
  ["canonicalize", "present", "present", "omitted", "de_DE"],
  ["canonicalize", "present", "present", "unknown", "en_US"],
  ["localizeFormula", "present", "present", "omitted", "de_DE"],
  ["localizeFormula", "present", "present", "unknown", "de_DE"],
  ["canonicalizeFormula", "present", "present", "omitted", "de_DE"],
  ["localeFacts", "present", "present", "omitted", "de_DE"],
  ["metadata", "present", "present", "omitted", "de_DE"],
];

/** `=SUM(A1,1.5)` as the given profile spells it. */
function localFormula(profile) {
  return profile === "win-365-en_US" ? "=SUM(A1,1.5)" : `=${LOCAL_SUM[profile] ?? "SUM"}(A1;1,5)`;
}

const UNKNOWN_PROFILE = "win-365-xx_XX";
const VALID_PROFILE = "win-365-fr_FR";

async function runLookupCase(client, sessionId, [operation, nameKey, formulaKey, profileKey]) {
  const args = { sessionId, operation };
  const sessionProfile = textPayload(
    await callTool(client, "formulon_workbook_call", {
      sessionId,
      method: "getProfileId",
      args: [],
    }),
  ).result;
  const effective =
    profileKey === "valid"
      ? VALID_PROFILE
      : profileKey === "unknown"
        ? UNKNOWN_PROFILE
        : sessionProfile;
  if (profileKey !== "omitted") {
    args.profile = effective;
  }
  if (nameKey === "present") {
    // The function name in the direction the operation reads it.
    args.name = operation === "canonicalize" ? (LOCAL_SUM[effective] ?? "SUM") : "SUM";
  } else if (nameKey === "empty") {
    args.name = "";
  }
  if (formulaKey === "present") {
    args.formula = operation === "canonicalizeFormula" ? localFormula(effective) : "=SUM(A1,1.5)";
  }
  const result = await callTool(client, "formulon_function_lookup", args);

  const needsName = ["metadata", "localize", "canonicalize"].includes(operation);
  const needsFormula = operation === "localizeFormula" || operation === "canonicalizeFormula";
  const usesProfile = !["names", "metadata"].includes(operation);
  if (needsFormula && formulaKey === "absent") {
    assert.match(errorPayload(result), new RegExp(`formula is required for ${operation}`));
    return;
  }
  if (needsName && nameKey !== "present") {
    assert.match(errorPayload(result), /name is required/);
    return;
  }
  if (usesProfile && profileKey === "unknown") {
    assert.match(errorPayload(result), /^InvalidArgument: .*is not a profile id/);
    assert.match(errorPayload(result), new RegExp(UNKNOWN_PROFILE));
    return;
  }

  const { result: payload } = textPayload(result);
  switch (operation) {
    case "names":
      assert.equal(payload.includes("SUM"), true);
      break;
    case "metadata":
      assert.equal(payload.name, "SUM");
      assert.equal(payload.minArity, 1);
      break;
    case "localize":
      assert.equal(payload, LOCAL_SUM[effective]);
      break;
    case "canonicalize":
      assert.equal(payload, "SUM");
      break;
    case "localizeFormula":
      assert.equal(
        payload,
        effective === "win-365-en_US" ? "=SUM(A1,1.5)" : `=${LOCAL_SUM[effective]}(A1;1,5)`,
      );
      break;
    case "canonicalizeFormula":
      assert.equal(payload, "=SUM(A1,1.5)");
      break;
    case "localeFacts":
      assert.equal(payload.decimalSeparator, effective === "win-365-en_US" ? "." : ",");
      assert.equal(payload.listSeparator, effective === "win-365-en_US" ? "," : ";");
      break;
    default:
      assert.fail(`unhandled operation ${operation}`);
  }
}

test("function lookup follows the operation, argument and profile matrix", async () => {
  await withClient(async (client) => {
    for (const sessionKey of ["en_US", "de_DE"]) {
      const sessionId = `lookup-${sessionKey}`;
      textPayload(
        await callTool(client, "formulon_open_workbook", {
          sessionId,
          profile: `win-365-${sessionKey}`,
        }),
      );
      try {
        for (const row of LOOKUP_CASES.filter((item) => item[4] === sessionKey)) {
          try {
            await runLookupCase(client, sessionId, row);
          } catch (error) {
            error.message = `[${row.join(" / ")}] ${error.message}`;
            throw error;
          }
        }
      } finally {
        await callTool(client, "formulon_close_workbook", { sessionId });
      }
    }
  });
});

test("function lookup translates a formula's references to and from the profile's R1C1", async () => {
  await withClient(async (client) => {
    const sessionId = "lookup-r1c1";
    textPayload(await callTool(client, "formulon_open_workbook", { sessionId }));
    try {
      const lookup = (args) => callTool(client, "formulon_function_lookup", { sessionId, ...args });
      const base = { r1c1: true, baseRow: 4, baseCol: 4 };
      const localize = { operation: "localizeFormula", formula: "=SUM(C3,$B$2)" };
      assert.equal(
        textPayload(await lookup({ ...localize, ...base, profile: "win-365-de_DE" })).result,
        "=SUMME(Z(-2)S(-2);Z2S2)",
      );
      assert.equal(
        textPayload(await lookup({ ...localize, ...base })).result,
        "=SUM(R[-2]C[-2],R2C2)",
      );
      assert.equal(
        textPayload(
          await lookup({
            operation: "canonicalizeFormula",
            formula: "=SUMME(Z(-2)S(-2);Z2S2)",
            profile: "win-365-de_DE",
            ...base,
          }),
        ).result,
        "=SUM(C3,$B$2)",
      );
      // Absolute references need no base; omitting r1c1 keeps A1 whatever the base.
      assert.equal(
        textPayload(await lookup({ operation: "localizeFormula", formula: "=$C$3", r1c1: true }))
          .result,
        "=R3C3",
      );
      assert.equal(
        textPayload(await lookup({ ...localize, baseRow: 4, baseCol: 4 })).result,
        "=SUM(C3,$B$2)",
      );
      assert.match(errorPayload(await lookup({ ...localize, r1c1: true })), /invalid reference/);
      assert.match(
        errorPayload(await lookup({ ...localize, r1c1: true, baseRow: 4 })),
        /baseRow and options.baseCol must be given together/,
      );
      assert.match(
        errorPayload(await lookup({ ...localize, r1c1: true, baseRow: -1, baseCol: 0 })),
        /baseRow/,
      );
    } finally {
      await callTool(client, "formulon_close_workbook", { sessionId });
    }
  });
});

test("function lookup defaults to the session profile and follows a profile switch", async () => {
  await withClient(async (client) => {
    const sessionId = "lookup-switch";
    textPayload(await callTool(client, "formulon_open_workbook", { sessionId }));
    try {
      const lookup = async (args) =>
        textPayload(await callTool(client, "formulon_function_lookup", { sessionId, ...args }))
          .result;
      assert.equal(await lookup({ operation: "localize", name: "SUM" }), "SUM");

      textPayload(
        await callTool(client, "formulon_workbook_call", {
          sessionId,
          method: "setProfileId",
          args: ["win-365-de_DE"],
        }),
      );
      assert.equal(await lookup({ operation: "localize", name: "SUM" }), "SUMME");
      assert.equal(await lookup({ operation: "canonicalize", name: "SUMME" }), "SUM");
      assert.equal(
        await lookup({ operation: "localizeFormula", formula: "=SUM(1.5,2)" }),
        "=SUMME(1,5;2)",
      );
      assert.equal((await lookup({ operation: "localeFacts" })).decimalSeparator, ",");
      // An explicit profile overrides the session's.
      assert.equal(
        await lookup({ operation: "localize", name: "SUM", profile: "win-365-en_US" }),
        "SUM",
      );
      assert.equal(
        await lookup({ operation: "localize", name: "SUM", profile: "win-365-ru_RU" }),
        "СУММ",
      );

      textPayload(
        await callTool(client, "formulon_workbook_call", {
          sessionId,
          method: "setProfileId",
          args: ["win-365-ja_JP"],
        }),
      );
      assert.equal(await lookup({ operation: "localize", name: "SUM" }), "SUM");
      assert.equal((await lookup({ operation: "localeFacts" })).decimalSeparator, ".");
    } finally {
      await callTool(client, "formulon_close_workbook", { sessionId });
    }
  });
});

const ROUND_TRIP_PROFILES = [
  "win-365-de_DE",
  "win-365-fr_FR",
  "win-365-ja_JP",
  "win-365-en_US",
  "win-365-ru_RU",
  "mac-365-de_DE",
];

const ROUND_TRIP_FORMULAS = [
  "=SUM(A1:B2)",
  '=IF(A1>0,"a,b","c;d")',
  "=ROUND(3.14159,2)",
  "=AND(TRUE,FALSE)",
  "=IFERROR(1/0,#N/A)",
  "=SUM({1,2;3,4})",
  "=INDEX({1,2;3,4},2,1)",
  '={"a","b";"c","d"}',
  "=SUM(IF(A1>0,MAX(1.5,2.5),MIN(0.5,SUM(1,2))))",
  '="1,5"&"x"&"3.5"',
  "=A1+1.25*2-0.5",
  "=1000.25+0.5",
  '=TEXT(A1,"0.00")',
  "=VLOOKUP(1,A1:B2,2,FALSE)",
  "=#REF!",
  "=IF(ISERROR(A1),#DIV/0!,#VALUE!)",
  "=Sheet1!A1+'My Sheet'!B2",
  "=SUM(Table1[Col1],1.5)",
  "=LET(x,1.5,x*2)",
  "=IF(TRUE(),1,0)",
];

test("localizing then canonicalizing a formula returns the original", async () => {
  await withClient(async (client) => {
    const sessionId = "lookup-round-trip";
    textPayload(await callTool(client, "formulon_open_workbook", { sessionId }));
    try {
      const lookup = async (args) =>
        textPayload(await callTool(client, "formulon_function_lookup", { sessionId, ...args }))
          .result;
      for (const profile of ROUND_TRIP_PROFILES) {
        for (const formula of ROUND_TRIP_FORMULAS) {
          const local = await lookup({ operation: "localizeFormula", formula, profile });
          const back = await lookup({ operation: "canonicalizeFormula", formula: local, profile });
          assert.equal(back, formula, `${profile}: ${formula} -> ${local}`);
        }
      }
    } finally {
      await callTool(client, "formulon_close_workbook", { sessionId });
    }
  });
});

/** Known spellings in each locale, checked against what Excel itself writes. */
const LOCALIZED_FORMULAS = [
  ["win-365-de_DE", "=IF(A1>0,SUM(1.5,2),0)", "=WENN(A1>0;SUMME(1,5;2);0)"],
  ["win-365-de_DE", "=AND(TRUE,FALSE)", "=UND(WAHR;FALSCH)"],
  ["win-365-de_DE", "=VLOOKUP(1,A1:B2,2,FALSE)", "=SVERWEIS(1;A1:B2;2;FALSCH)"],
  ["win-365-de_DE", "=IFERROR(1/0,#N/A)", "=WENNFEHLER(1/0;#NV)"],
  ["win-365-de_DE", "=#REF!", "=#BEZUG!"],
  ["win-365-de_DE", "=SUM({1,2;3,4})", "=SUMME({1.2;3.4})"],
  ["win-365-fr_FR", "=IF(A1>0,SUM(1.5,2),0)", "=SI(A1>0;SOMME(1,5;2);0)"],
  ["win-365-fr_FR", "=AND(TRUE,FALSE)", "=ET(VRAI;FAUX)"],
  ["win-365-fr_FR", "=VLOOKUP(1,A1:B2,2,FALSE)", "=RECHERCHEV(1;A1:B2;2;FAUX)"],
  ["win-365-ru_RU", "=IF(A1>0,SUM(1.5,2),0)", "=ЕСЛИ(A1>0;СУММ(1,5;2);0)"],
  ["win-365-ru_RU", "=AND(TRUE,FALSE)", "=И(ИСТИНА;ЛОЖЬ)"],
  ["win-365-ja_JP", "=IF(A1>0,SUM(1.5,2),0)", "=IF(A1>0,SUM(1.5,2),0)"],
  ["win-365-en_US", "=IF(A1>0,SUM(1.5,2),0)", "=IF(A1>0,SUM(1.5,2),0)"],
  // Text in string literals is never touched.
  ["win-365-de_DE", '="SUM(1.5,2)"&A1', '="SUM(1.5,2)"&A1'],
];

test("localizes formulas to the spelling each locale uses", async () => {
  await withClient(async (client) => {
    const sessionId = "lookup-spellings";
    textPayload(await callTool(client, "formulon_open_workbook", { sessionId }));
    try {
      for (const [profile, canonical, local] of LOCALIZED_FORMULAS) {
        const localized = textPayload(
          await callTool(client, "formulon_function_lookup", {
            sessionId,
            operation: "localizeFormula",
            formula: canonical,
            profile,
          }),
        ).result;
        assert.equal(localized, local, `${profile} ${canonical}`);
      }
    } finally {
      await callTool(client, "formulon_close_workbook", { sessionId });
    }
  });
});

test("function lookup reports unknown functions and sessions", async () => {
  await withClient(async (client) => {
    const sessionId = "lookup-unknown";
    textPayload(await callTool(client, "formulon_open_workbook", { sessionId }));
    try {
      const call = (args) => callTool(client, "formulon_function_lookup", { sessionId, ...args });
      // Metadata for an unknown function is a negative answer, not a failure.
      assert.equal(textPayload(await call({ operation: "metadata", name: "NOPE" })).result, null);
      assert.match(
        errorPayload(await call({ operation: "localize", name: "NOPE", profile: "win-365-de_DE" })),
        /unknown function/,
      );
      assert.match(
        errorPayload(
          await call({ operation: "canonicalize", name: "NOPE", profile: "win-365-de_DE" }),
        ),
        /unknown function/,
      );
      assert.match(
        errorPayload(
          await callTool(client, "formulon_function_lookup", {
            sessionId: "lookup-missing",
            operation: "names",
          }),
        ),
        /session not found/,
      );
      assert.match(
        errorPayload(
          await callTool(client, "formulon_function_lookup", { sessionId, operation: "bogus" }),
        ),
        /Input validation error/,
      );
    } finally {
      await callTool(client, "formulon_close_workbook", { sessionId });
    }
  });
});
