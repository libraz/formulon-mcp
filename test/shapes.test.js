import assert from "node:assert/strict";
import { test } from "vitest";
import {
  callWorkbookMethod,
  closeSession,
  insertSessionShape,
  openSession,
  updateSessionShape,
} from "../dist/sessions.js";
import { callTool, textPayload, withClient } from "./helpers/mcp.js";

async function withSession(id, fn) {
  await openSession(undefined, id);
  try {
    return await fn();
  } finally {
    closeSession(id);
  }
}

const BOX = { anchor: "B2", width: { size: 120 }, height: { size: 40 } };
const INSETS = { pt: { size: 4 }, mm: { size: 2.54, unit: "mm" } };
const INSET_PT = { pt: 4, mm: 7.2 };

test("an inserted shape is styled and named as Excel inserts it", async () => {
  await withSession("shape-defaults", () => {
    const rect = insertSessionShape("shape-defaults", 0, { ...BOX }).placed;
    assert.equal(rect.name, "Rectangle 1");
    assert.equal(rect.fill, undefined);
    assert.equal(rect.line, undefined);
    assert.equal(rect.effective.fill, "#156082");
    assert.equal(rect.effective.line, "#042433");
    assert.equal(rect.effective.fontColor, "#FFFFFF");
    assert.equal(rect.effective.fontScheme, "minor");

    const box = insertSessionShape("shape-defaults", 0, { ...BOX, textBox: true }).placed;
    assert.equal(box.name, "TextBox 2");
    assert.equal(box.effective.fill, "#FFFFFF");
    assert.equal(box.effective.line, "#BCBCBC");

    const bare = insertSessionShape("shape-defaults", 0, {
      ...BOX,
      fill: "none",
      line: "none",
    }).placed;
    assert.equal(bare.effective.fill, "none");
    assert.equal(bare.effective.line, "none");
    assert.equal(bare.effective.lineWidth, undefined);

    const arrow = insertSessionShape("shape-defaults", 0, {
      anchor: "A1",
      to: "C3",
      geometry: "straightConnector1",
    }).placed;
    assert.equal(arrow.name, "Straight Arrow Connector 4");
    assert.equal(arrow.effective.fill, "none");

    const named = insertSessionShape("shape-defaults", 0, { ...BOX, name: "Callout" }).placed;
    assert.equal(named.name, "Callout");
  });
});

// Pairwise over kind x textAnchor x textAlign x inset x fontSize x fontColor.
const INSERT_CASES = [
  ["textBox", "center", "justifyLow", "omit", "omit", "omit"],
  ["shape", "center", "omit", "pt", "value", "hex"],
  ["textBox", "distributed", "right", "mm", "min", "hex"],
  ["shape", "omit", "right", "pt", "omit", "omit"],
  ["textBox", "omit", "omit", "pt", "min", "omit"],
  ["shape", "distributed", "justifyLow", "omit", "omit", "hex"],
  ["textBox", "distributed", "right", "mm", "value", "omit"],
  ["shape", "omit", "justifyLow", "mm", "min", "hex"],
  ["textBox", "center", "right", "mm", "min", "omit"],
  ["shape", "omit", "right", "omit", "min", "omit"],
  ["textBox", "center", "right", "mm", "omit", "omit"],
  ["textBox", "omit", "justifyLow", "omit", "value", "hex"],
  ["textBox", "omit", "justifyLow", "pt", "omit", "omit"],
  ["textBox", "distributed", "omit", "omit", "omit", "omit"],
  ["textBox", "distributed", "right", "pt", "min", "omit"],
  ["textBox", "distributed", "omit", "mm", "min", "hex"],
];
const FONT_SIZES = { min: 1, value: 14 };

test.each(INSERT_CASES)(
  "inserts a %s with text anchor %s, align %s, inset %s, font size %s, font colour %s",
  async (kind, textAnchor, textAlign, inset, fontSize, fontColor) => {
    await withSession("shape-frame-insert", () => {
      const textBox = kind === "textBox";
      const baseline = insertSessionShape("shape-frame-insert", 0, { ...BOX, textBox }).placed;
      const input = { ...BOX, textBox, text: "Note" };
      if (textAnchor !== "omit") {
        input.textAnchor = textAnchor;
      }
      if (textAlign !== "omit") {
        input.textAlign = textAlign;
      }
      if (inset !== "omit") {
        input.textInsetLeft = INSETS[inset];
        input.textInsetBottom = INSETS[inset];
      }
      if (fontSize !== "omit") {
        input.fontSize = FONT_SIZES[fontSize];
      }
      if (fontColor !== "omit") {
        input.fontColor = "#112233";
      }
      const shape = insertSessionShape("shape-frame-insert", 0, input).placed;

      assert.equal(shape.textAnchor, textAnchor === "omit" ? baseline.textAnchor : textAnchor);
      assert.equal(shape.textAlign, textAlign === "omit" ? baseline.textAlign : textAlign);
      for (const key of ["textInsetLeft", "textInsetBottom"]) {
        assert.equal(shape[key]?.pt, inset === "omit" ? baseline[key]?.pt : INSET_PT[inset], key);
      }
      assert.equal(shape.textInsetTop, baseline.textInsetTop);
      const size = fontSize === "omit" ? baseline.effective.fontSize : FONT_SIZES[fontSize];
      assert.equal(shape.effective.fontSize, size);
      if (fontSize !== "omit") {
        assert.equal(shape.fontSize, size);
      }
      assert.equal(
        shape.effective.fontColor,
        fontColor === "omit" ? baseline.effective.fontColor : "#112233",
      );
      if (fontColor !== "omit") {
        assert.equal(shape.fontColor, "#112233");
      }
    });
  },
);

// Pairwise over the seven keys an update states (left out, a new value, or null).
const UPDATE_CASES = [
  ["keep", "set", "set", "keep", "keep", "none", "none"],
  ["keep", "keep", "null", "set", "null", "null", "keep"],
  ["set", "set", "keep", "set", "set", "hex", "null"],
  ["null", "null", "keep", "null", "null", "none", "hex"],
  ["null", "null", "null", "keep", "keep", "hex", "null"],
  ["set", "keep", "set", "keep", "null", "keep", "hex"],
  ["set", "keep", "keep", "null", "keep", "null", "none"],
  ["keep", "null", "keep", "null", "set", "keep", "keep"],
  ["null", "set", "set", "set", "keep", "keep", "keep"],
  ["set", "set", "null", "set", "set", "none", "hex"],
  ["null", "keep", "set", "null", "set", "null", "null"],
  ["keep", "set", "keep", "keep", "null", "null", "null"],
  ["keep", "keep", "set", "keep", "null", "hex", "keep"],
  ["set", "null", "set", "set", "keep", "keep", "none"],
  ["null", "keep", "keep", "set", "set", "none", "null"],
  ["null", "set", "null", "null", "set", "hex", "none"],
  ["null", "null", "keep", "set", "null", "null", "none"],
  ["null", "null", "set", "null", "null", "keep", "null"],
  ["keep", "set", "keep", "keep", "set", "null", "hex"],
  ["null", "null", "null", "null", "null", "keep", "null"],
  ["set", "keep", "null", "keep", "null", "none", "keep"],
  ["keep", "set", "null", "null", "keep", "hex", "hex"],
];

const INITIAL = {
  textAnchor: "bottom",
  textAlign: "center",
  textInsetLeft: { size: 4 },
  fontSize: 20,
  fontColor: "#445566",
  fill: "#AABBCC",
  line: "#334455",
};
const CHANGED = {
  textAnchor: "justify",
  textAlign: "distributed",
  textInsetLeft: { size: 9 },
  fontSize: 9,
  fontColor: "#778899",
  fill: "#010203",
  line: "#040506",
};

function read(shape, key) {
  return key === "textInsetLeft" ? shape[key]?.pt : shape[key];
}

test.each(UPDATE_CASES)(
  "updates text anchor %s, align %s, inset %s, font size %s, font colour %s, fill %s, line %s",
  async (...states) => {
    await withSession("shape-frame-update", () => {
      const keys = Object.keys(INITIAL);
      const styled = insertSessionShape("shape-frame-update", 0, { ...BOX }).placed;
      const id = insertSessionShape("shape-frame-update", 0, {
        ...BOX,
        text: "Note",
        ...INITIAL,
      }).objectId;
      const patch = {};
      keys.forEach((key, index) => {
        const state = states[index];
        if (state === "set" || state === "hex") {
          patch[key] = CHANGED[key];
        }
        if (state === "none") {
          patch[key] = "none";
        }
        if (state === "null") {
          patch[key] = null;
        }
      });
      const shape = updateSessionShape("shape-frame-update", 0, id, patch).placed;

      keys.forEach((key, index) => {
        const state = states[index];
        const expected =
          state === "keep"
            ? read({ ...INITIAL, textInsetLeft: { pt: 4 } }, key)
            : state === "null"
              ? undefined
              : state === "none"
                ? "none"
                : read({ ...CHANGED, textInsetLeft: { pt: 9 } }, key);
        assert.equal(read(shape, key), expected, key);
      });
      // A cleared paint draws the style's again; a cleared font key falls back to the style.
      if (states[5] === "null") {
        assert.equal(shape.effective.fill, styled.effective.fill);
      }
      if (states[6] === "null") {
        assert.equal(shape.effective.line, styled.effective.line);
      }
      if (states[3] === "null") {
        assert.equal(shape.effective.fontSize, 11);
      }
      if (states[4] === "null") {
        assert.equal(shape.effective.fontColor, "#FFFFFF");
      }
    });
  },
);

test("text keys are refused on a connector unless they state what it reads", async () => {
  await withSession("shape-frame-connector", () => {
    const { objectId } = insertSessionShape("shape-frame-connector", 0, {
      anchor: "A1",
      to: "C3",
      geometry: "line",
    });
    assert.throws(
      () => updateSessionShape("shape-frame-connector", 0, objectId, { textAlign: "center" }),
      /applies only to a shape/,
    );
    const kept = updateSessionShape("shape-frame-connector", 0, objectId, {
      textAlign: null,
      fontSize: null,
    }).placed;
    assert.equal(kept.textAlign, undefined);
  });
});

test("rejects an unknown text anchor, a translucent font colour and a width on a cleared line", async () => {
  await withSession("shape-frame-errors", () => {
    assert.throws(
      () => insertSessionShape("shape-frame-errors", 0, { ...BOX, textAnchor: "middle" }),
      /textAnchor must be one of top, center, bottom, justify, distributed/,
    );
    assert.throws(
      () => insertSessionShape("shape-frame-errors", 0, { ...BOX, fontColor: "#80112233" }),
      /fontColor must be an opaque #RRGGBB colour/,
    );
    const { objectId } = insertSessionShape("shape-frame-errors", 0, { ...BOX });
    assert.throws(
      () =>
        updateSessionShape("shape-frame-errors", 0, objectId, {
          line: null,
          lineWidth: { size: 2 },
        }),
      /lineWidth cannot be stated/,
    );
    const widened = updateSessionShape("shape-frame-errors", 0, objectId, {
      lineWidth: { size: 3 },
    }).placed;
    assert.equal(widened.lineWidth.pt, 3);
    const reset = updateSessionShape("shape-frame-errors", 0, objectId, { lineWidth: null }).placed;
    assert.equal(reset.lineWidth, undefined);
    assert.equal(reset.effective.lineWidth.pt, 1.5);
  });
});

test("sheet format defaults report the visible row height through the workbook call", async () => {
  await withSession("format-defaults", () => {
    const sheet = { kind: "Sheet", sheet: 0 };
    const before = callWorkbookMethod("format-defaults", sheet, "getFormatDefaults", []).result;
    assert.equal(before.effectiveVisibleRowHeightPt, before.effectiveDefaultRowHeightPt);
    callWorkbookMethod("format-defaults", sheet, "updateFormatDefaults", [
      { defaultRowHeightPt: 20, zeroHeight: true },
    ]);
    const hidden = callWorkbookMethod("format-defaults", sheet, "getFormatDefaults", []).result;
    assert.equal(hidden.customHeight, true);
    assert.equal(hidden.effectiveDefaultRowHeightPt, 0);
    assert.equal(hidden.effectiveVisibleRowHeightPt, 20);
  });
});

test("the shape tool takes text-frame keys and null clears over stdio", async () => {
  await withClient(async (client) => {
    const sessionId = "shape-frame-stdio";
    await callTool(client, "formulon_open_workbook", { sessionId });
    try {
      const inserted = textPayload(
        await callTool(client, "formulon_shape_operation", {
          sessionId,
          operation: "insert",
          anchor: "B2",
          to: "D6",
          text: "Hi",
          textAnchor: "center",
          textAlign: "thaiDistributed",
          textInsetTop: { size: 2, unit: "mm" },
          fontSize: 16,
          fontColor: "#00AA00",
          fill: "#FFEE00",
        }),
      );
      assert.equal(inserted.placed.textAlign, "thaiDistributed");
      assert.equal(inserted.placed.effective.fill, "#FFEE00");
      const cleared = textPayload(
        await callTool(client, "formulon_shape_operation", {
          sessionId,
          operation: "update",
          objectId: inserted.objectId,
          fill: null,
          textAnchor: null,
          textInsetTop: null,
          fontColor: null,
        }),
      );
      assert.equal(cleared.placed.fill, undefined);
      assert.equal(cleared.placed.effective.fill, "#156082");
      assert.equal(cleared.placed.textAnchor, undefined);
      assert.equal(cleared.placed.textInsetTop, undefined);
      assert.equal(cleared.placed.fontSize, 16);
    } finally {
      await callTool(client, "formulon_close_workbook", { sessionId });
    }
  });
});
