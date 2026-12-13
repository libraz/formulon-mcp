import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "vitest";
import {
  errorText,
  FormulonError,
  formulonModule,
  StatusCode,
  valueToJson,
} from "../../dist/formulon.js";
import {
  addSessionDataTable,
  applySessionLayout,
  applySessionMutations,
  buildSessionDocument,
  callLabeled,
  closeSession,
  createSessionPivot,
  getSession,
  getSessionCellByA1,
  getSessionRange,
  inspectSession,
  openSession,
  recalcSession,
  replaceSessionCells,
  saveSession,
  setSessionRange,
} from "../../dist/sessions.js";

const AUTO = 0;
const MANUAL = 1;
const AUTO_NO_TABLE = 2;

/** Puts an iterating counter (Z1 = Z1 + 1, one iteration per calculation) in a session. */
function startCounter(id) {
  const { workbook } = getSession(id);
  workbook.updateIterative({ enabled: true, maxIterations: 1, maxChange: 0.001 });
  workbook.sheet(0).setFormula(0, 25, "=Z1+1");
}

/** Reads the counter without calculating anything a read would not. */
function counter(id) {
  return getSession(id).workbook.sheet(0).getTypedValue(0, 25).number;
}

function replaceOptions(target, replacement, overrides = {}) {
  return {
    target,
    matchCase: false,
    wholeCell: false,
    regex: false,
    maxResults: 100,
    maxReplacements: 100,
    replacement,
    recalc: true,
    ...overrides,
  };
}

function pivotSource(id) {
  setSessionRange(
    id,
    "A1",
    [
      ["Region", "Amount"],
      ["East", 1],
      ["West", 2],
    ],
    undefined,
    true,
  );
}

const PIVOT = {
  sourceRange: "A1:B3",
  target: "D1",
  name: "P",
  rows: ["Region"],
  columns: [],
  values: [{ field: "Amount", aggregation: "sum" }],
};

const DOCUMENT = { start: "B10", blocks: [{ type: "title", text: "Report" }] };

/** One call per tool family that runs its edits as one calculation. */
const FAMILIES = {
  set_cells: (id) =>
    applySessionMutations(
      id,
      [
        { type: "number", a1: "A1", value: 1 },
        { type: "text", a1: "A2", value: "x" },
        { type: "formula", a1: "A3", formula: "=A1*2" },
      ],
      true,
    ),
  set_range: (id) =>
    setSessionRange(
      id,
      "B1",
      [
        [1, 2],
        [3, { f: "=B1+C1" }],
      ],
      undefined,
      true,
    ),
  replace: (id) => {
    setSessionRange(id, "C1", [["qa"], ["qb"], ["qc"]], undefined, true);
    return replaceSessionCells(id, "q", replaceOptions("texts", "r"));
  },
  apply_layout: (id) =>
    applySessionLayout(id, 0, [
      { type: "column", first: 0, size: 12 },
      { type: "row", first: 0, size: 20 },
      { type: "merge", operation: "add", range: "F1:G1" },
    ]),
  build_document: (id) => buildSessionDocument(id, DOCUMENT, undefined),
  create_pivot: (id) => {
    pivotSource(id);
    return createSessionPivot(id, PIVOT);
  },
};

test("each tool call advances an iterating circular reference once", async () => {
  for (const [family, call] of Object.entries(FAMILIES)) {
    const id = `once-${family}`;
    await openSession(undefined, id);
    try {
      startCounter(id);
      // The replace and pivot families seed their data first, itself one calculation.
      const seeded = family === "replace" || family === "create_pivot" ? 1 : 0;
      const before = counter(id);
      call(id);
      assert.equal(counter(id), before + 1 + seeded, family);
    } finally {
      closeSession(id);
    }
  }
});

test("a data table add, reads and recalc_session advance a cycle as Excel would", async () => {
  await openSession(undefined, "once-other");
  try {
    startCounter("once-other");
    setSessionRange("once-other", "A1", [[null, { f: "=D1*10" }], [2], [3]], undefined, true);
    applySessionMutations("once-other", [{ type: "number", a1: "D1", value: 1 }], true);
    let value = counter("once-other");
    addSessionDataTable("once-other", 0, { range: "B2:B3", colInput: "D1" });
    assert.equal(counter("once-other"), value + 1);
    assert.equal(getSessionCellByA1("once-other", "B3").value.value, 30);

    value = counter("once-other");
    // Under automatic calculation a read is already current, so `recalc` adds nothing.
    getSessionCellByA1("once-other", "A1", undefined, true);
    getSessionRange("once-other", "A1:B3", { maxCells: 10, recalc: true, includeFormulas: false });
    assert.equal(counter("once-other"), value);

    recalcSession("once-other");
    assert.equal(counter("once-other"), value + 1);
    recalcSession("once-other", true);
    assert.equal(counter("once-other"), value + 2);
  } finally {
    closeSession("once-other");
  }
});

test("a manual session read recalculates only what is pending", async () => {
  await openSession(undefined, "pending");
  try {
    startCounter("pending");
    getSession("pending").workbook.setCalcMode(MANUAL);
    const value = counter("pending");
    getSessionCellByA1("pending", "A1", undefined, true);
    getSessionCellByA1("pending", "A1", undefined, true);
    assert.equal(counter("pending"), value, "nothing pending");

    applySessionMutations("pending", [{ type: "number", a1: "A1", value: 5 }], false);
    assert.equal(getSession("pending").workbook.getCalcMode(), MANUAL);
    getSessionCellByA1("pending", "A1", undefined, true);
    getSessionCellByA1("pending", "A1", undefined, true);
    assert.equal(counter("pending"), value + 1, "one edit pending");
  } finally {
    closeSession("pending");
  }
});

/** Makes the session's next write through any sheet handle or a new pivot cache throw. */
function injectFailure(id) {
  const { workbook } = getSession(id);
  const sheet = workbook.sheet.bind(workbook);
  const fail = () => {
    throw new Error("injected edit failure");
  };
  workbook.sheet = (key) => {
    const handle = sheet(key);
    for (const method of ["setColumnWidth", "setText", "setFormula", "setNumber"]) {
      handle[method] = fail;
    }
    return handle;
  };
  workbook.addPivotCache = fail;
}

/** The family call with a failing edit; set_cells, set_range and replace fail in the engine. */
const FAILING = {
  set_cells: (id) =>
    applySessionMutations(id, [{ type: "formula", a1: "A1", formula: "=SUM(" }], true),
  set_range: (id) => setSessionRange(id, "A1", [[1, { f: "=SUM(" }]], undefined, true),
  replace: (id) => {
    setSessionRange(id, "A1", [[{ f: "=1+1" }]], undefined, true);
    return replaceSessionCells(id, "+1", replaceOptions("formulas", "+("));
  },
  apply_layout: (id) => {
    injectFailure(id);
    return FAMILIES.apply_layout(id);
  },
  build_document: (id) => {
    injectFailure(id);
    return FAMILIES.build_document(id);
  },
  create_pivot: (id) => {
    pivotSource(id);
    injectFailure(id);
    return createSessionPivot(id, PIVOT);
  },
};

test("a failing edit restores the session's calculation mode", async () => {
  for (const [family, call] of Object.entries(FAILING)) {
    for (const mode of [AUTO, AUTO_NO_TABLE, MANUAL]) {
      const id = `restore-${family}-${mode}`;
      await openSession(undefined, id);
      try {
        getSession(id).workbook.setCalcMode(mode);
        assert.throws(() => call(id), undefined, `${family} ${mode}`);
        assert.equal(getSession(id).workbook.getCalcMode(), mode, `${family} ${mode}`);
        assert.equal(getSession(id).dirty, true, `${family} ${mode}`);
      } finally {
        closeSession(id);
      }
    }
  }
});

test("a call with nothing to write changes neither the mode, the dirty state nor a cycle", async () => {
  const empty = {
    set_range: (id) => setSessionRange(id, "A1", [], undefined, true),
    replace: (id) => replaceSessionCells(id, "absent", replaceOptions("both", "x")),
  };
  for (const [family, call] of Object.entries(empty)) {
    for (const mode of [AUTO, AUTO_NO_TABLE, MANUAL]) {
      const id = `empty-${family}-${mode}`;
      await openSession(undefined, id);
      try {
        startCounter(id);
        getSession(id).workbook.setCalcMode(mode);
        const value = counter(id);
        call(id);
        assert.equal(getSession(id).workbook.getCalcMode(), mode, `${family} ${mode}`);
        assert.equal(getSession(id).dirty, false, `${family} ${mode}`);
        assert.equal(counter(id), value, `${family} ${mode}`);
      } finally {
        closeSession(id);
      }
    }
  }
});

test("a circular reference holds its values and is listed straight after a load", async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-mcp-cycle-"));
  const file = path.join(dir, "cycle.xlsx");
  try {
    await openSession(undefined, "cycle");
    try {
      const written = applySessionMutations(
        "cycle",
        [
          { type: "number", a1: "D1", value: 7 },
          { type: "formula", a1: "A1", formula: "=B1+D1" },
          { type: "formula", a1: "B1", formula: "=A1" },
          { type: "formula", a1: "C1", formula: "=A1*2" },
        ],
        true,
      );
      // Excel keeps a cycle's previous values, or 0; nothing reads #REF!.
      assert.deepEqual(written.errorCells, []);
      for (const a1 of ["A1", "B1", "C1"]) {
        assert.equal(getSessionCellByA1("cycle", a1).value.kind, "number", a1);
      }
      assert.deepEqual(inspectSession("cycle", false, 0).workbook.circularReferences, [
        "Sheet1!A1",
        "Sheet1!B1",
      ]);
      await saveSession("cycle", file);
    } finally {
      closeSession("cycle");
    }

    await openSession(file, "cycle-loaded");
    try {
      assert.deepEqual(inspectSession("cycle-loaded", false, 0).workbook.circularReferences, [
        "Sheet1!A1",
        "Sheet1!B1",
      ]);
      assert.equal(getSessionCellByA1("cycle-loaded", "C1").value.kind, "number");
    } finally {
      closeSession("cycle-loaded");
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test("a calculation that fails after an edit leaves the edit applied and the session dirty", async () => {
  const applied = new FormulonError(StatusCode.GraphScheduleFailed, "calc failed", "edit=applied");
  assert.match(errorText(applied), /The edit was applied; only the calculation after it failed\./);
  assert.doesNotMatch(
    errorText(new FormulonError(StatusCode.InvalidArgument, "refused", "cell=A1")),
    /edit was applied/,
  );

  await openSession(undefined, "applied");
  try {
    startCounter("applied");
    const session = getSession("applied");
    session.workbook.setIterativeProgress(() => {
      throw applied;
    });
    session.dirty = false;
    assert.throws(
      () => applySessionMutations("applied", [{ type: "number", a1: "A1", value: 9 }], true),
      (error) => error === applied,
    );
    session.workbook.setIterativeProgress(null);
    assert.equal(session.dirty, true);
    assert.equal(session.workbook.getCalcMode(), AUTO);
    assert.equal(valueToJson(session.workbook.sheet(0).getTypedValue(0, 0)).value, 9);

    // A labeled write is dirty when applied, and clean when the engine refused it.
    const merge = (range) => (workbook) => workbook.sheet(0).addMerge(range);
    session.workbook.setIterativeProgress(() => {
      throw applied;
    });
    session.dirty = false;
    assert.throws(() => callLabeled("applied", "Sheet.addMerge", "write", merge("C1:D1")));
    session.workbook.setIterativeProgress(null);
    assert.equal(session.dirty, true);
    assert.equal(session.workbook.sheet(0).listMerges().length, 1);
    session.dirty = false;
    assert.throws(() => callLabeled("applied", "Sheet.addMerge", "write", merge("D1:E1")));
    assert.equal(session.dirty, false);
  } finally {
    closeSession("applied");
  }
});

test("a host function call keeps its cached result until a full recalc", async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-mcp-host-"));
  const file = path.join(dir, "host.xlsx");
  try {
    const { Workbook } = await formulonModule();
    const authored = Workbook.createDefault();
    try {
      authored.addHostFunction({ name: "MYFN", minArity: 0, maxArity: 0 }, () => 42);
      authored.sheet(0).setFormula(0, 0, "=MYFN()+1");
      await writeFile(file, authored.save());
    } finally {
      authored.dispose();
    }

    await openSession(file, "host");
    try {
      const cell = getSessionCellByA1("host", "A1", undefined, true);
      assert.equal(cell.formula, "=MYFN()+1");
      assert.equal(cell.value.value, 43);
      recalcSession("host");
      assert.equal(getSessionCellByA1("host", "A1").value.value, 43);
      recalcSession("host", true);
      assert.equal(getSessionCellByA1("host", "A1").value.errorName, "#NAME?");
    } finally {
      closeSession("host");
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test("replace rewrites a spill or array formula at its anchor only", async () => {
  for (const target of ["both", "formulas", "texts"]) {
    for (const kind of ["spill", "array"]) {
      const id = `results-${target}-${kind}`;
      await openSession(undefined, id);
      try {
        const sheet = getSession(id).workbook.sheet(0);
        if (kind === "spill") {
          applySessionMutations(id, [{ type: "formula", a1: "A1", formula: '={"q";"q"}' }], true);
        } else {
          sheet.setArrayFormula({ range: "A1:A2", formula: '={"q";"q"}' });
        }
        const result = replaceSessionCells(id, "q", replaceOptions(target, "r"));
        const expected = target === "texts" ? [] : ["A1"];
        assert.deepEqual(
          result.replacements.map((entry) => entry.a1),
          expected,
          `${target} ${kind}`,
        );
        const word = target === "texts" ? "q" : "r";
        assert.equal(getSessionCellByA1(id, "A2").value.value, word, `${target} ${kind}`);
        if (kind === "spill") {
          assert.equal(sheet.getSpill(0, 0).blocked, false, `${target} ${kind}`);
        } else {
          assert.deepEqual(
            sheet.getArrayFormula(1, 0),
            {
              formula: `={"${word}";"${word}"}`,
              range: { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 0 },
            },
            `${target} ${kind}`,
          );
        }
      } finally {
        closeSession(id);
      }
    }
  }
});
