import assert from "node:assert/strict";
import { PassThrough } from "node:stream";
import { test } from "vitest";
import { createPrompter } from "../../dist/init/prompt.js";

test("answers piped in at once reach every question", async () => {
  const { PassThrough } = await import("node:stream");
  const { createPrompter } = await import("../../dist/init/prompt.js");
  const input = new PassThrough();
  const output = new PassThrough();
  const prompter = createPrompter(input, output);
  input.end("1\n2\ny\n");
  try {
    assert.equal(await prompter.ask("A: "), "1");
    assert.equal(await prompter.ask("B: "), "2");
    assert.equal(await prompter.ask("C: "), "y");
    // Input that runs out fails the question instead of leaving it pending.
    await assert.rejects(prompter.ask("D: "), /Input ended before an answer to: D:/);
  } finally {
    prompter.close();
  }
});

// ---------------------------------------------------------------------------
// createPrompter
// ---------------------------------------------------------------------------

const LINE_ENDINGS = { LF: "\n", CRLF: "\r\n", CR: "\r" };
const PROMPT_ANSWERS = {
  normal: ["1", "2", "y"],
  emptyAnswers: ["", "x", "", "y"],
  spaced: ["  two words  ", "\ttab", "end "],
};
const tick = () => new Promise((resolve) => setImmediate(resolve));

/** Pairwise rows of (line ending, trailing terminator, delivery, content); 12 rows. */
const PROMPTER_CASES = [
  ["LF", "yes", "atOnce", "emptyAnswers"],
  ["CRLF", "no", "byteByByte", "normal"],
  ["CR", "yes", "midLine", "normal"],
  ["CR", "no", "delayed", "spaced"],
  ["LF", "yes", "delayed", "normal"],
  ["CRLF", "yes", "midLine", "spaced"],
  ["LF", "no", "midLine", "emptyAnswers"],
  ["CR", "no", "atOnce", "spaced"],
  ["CRLF", "yes", "atOnce", "normal"],
  ["CRLF", "yes", "delayed", "emptyAnswers"],
  ["LF", "yes", "byteByByte", "spaced"],
  ["CR", "no", "byteByByte", "emptyAnswers"],
];

for (const [endingKey, trailing, delivery, contentKey] of PROMPTER_CASES) {
  test(`prompter reads ${contentKey} answers: ${endingKey}, trailing ${trailing}, ${delivery}`, async () => {
    const eol = LINE_ENDINGS[endingKey];
    const answers = PROMPT_ANSWERS[contentKey];
    const payload = answers.join(eol) + (trailing === "yes" ? eol : "");
    const input = new PassThrough();
    const output = new PassThrough();
    let written = "";
    output.on("data", (chunk) => {
      written += chunk.toString("utf8");
    });
    const prompter = createPrompter(input, output);
    const questions = answers.map((_, index) => `Question ${index + 1}: `);
    try {
      const asked = (async () => {
        const received = [];
        for (const question of questions) {
          received.push(await prompter.ask(question));
        }
        return received;
      })();
      if (delivery === "atOnce") {
        input.end(payload);
      } else if (delivery === "byteByByte") {
        for (const char of payload) {
          input.write(char);
          await tick();
        }
        input.end();
      } else if (delivery === "midLine") {
        // Split inside a line, and inside a CRLF pair when there is one.
        const cut = eol.length === 2 ? payload.indexOf("\r") + 1 : Math.ceil(payload.length / 2);
        input.write(payload.slice(0, cut));
        await tick();
        input.write(payload.slice(cut));
        input.end();
      } else {
        await new Promise((resolve) => setTimeout(resolve, 25));
        input.write(payload);
        await new Promise((resolve) => setTimeout(resolve, 25));
        input.end();
      }

      const received = await asked;
      assert.deepEqual(received, answers);
      for (const answer of received) {
        assert.doesNotMatch(answer, /[\r\n]/, "no line terminator leaks into an answer");
      }
      await assert.rejects(
        prompter.ask("One more: "),
        /^Error: Input ended before an answer to: One more:$/,
      );
      // Questions go to the output in the order asked; answers are not echoed.
      assert.equal(written, `${questions.join("")}One more: `);
    } finally {
      prompter.close();
    }
  });
}

test("a prompter reports the unanswered question without its trailing space", async () => {
  const input = new PassThrough();
  const output = new PassThrough();
  const prompter = createPrompter(input, output);
  input.end("only\n");
  try {
    assert.equal(await prompter.ask("First [1]: "), "only");
    await assert.rejects(
      prompter.ask("Second [2]: "),
      (error) => error.message === "Input ended before an answer to: Second [2]:",
    );
  } finally {
    prompter.close();
  }
});

test("a prompter on empty input fails the first question", async () => {
  const input = new PassThrough();
  const prompter = createPrompter(input, new PassThrough());
  input.end();
  try {
    await assert.rejects(prompter.ask("Anything: "), /Input ended before an answer to: Anything:/);
  } finally {
    prompter.close();
  }
});

test("a blank line is an empty answer, distinct from missing input", async () => {
  const input = new PassThrough();
  const prompter = createPrompter(input, new PassThrough());
  input.end("\n\n");
  try {
    assert.equal(await prompter.ask("A: "), "");
    assert.equal(await prompter.ask("B: "), "");
    await assert.rejects(prompter.ask("C: "), /Input ended/);
  } finally {
    prompter.close();
  }
});
