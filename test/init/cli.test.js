import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { platform, tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "vitest";
import { LOCALE_CODES } from "../helpers/locales.js";

// ---------------------------------------------------------------------------
// The installer end to end: `node dist/index.js init|uninstall` with piped answers
// ---------------------------------------------------------------------------

const CLI_PATH = fileURLToPath(new URL("../../dist/index.js", import.meta.url));
const CLI_TIMEOUT_MS = 20_000;
const DEFAULT_HOST_KEY = platform() === "darwin" ? "2" : "1";

/**
 * Runs the CLI with HOME and the working directory inside `home`, so no real
 * config file is ever read or written. A hang is killed and fails the test.
 */
function runCli(home, args, input, env = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, [CLI_PATH, ...args], {
      cwd: home,
      env: { HOME: home, USERPROFILE: home, LANG: "en_US.UTF-8", ...env },
      stdio: ["pipe", "pipe", "pipe"],
    });
    let stdout = "";
    let stderr = "";
    const timer = setTimeout(() => {
      child.kill("SIGKILL");
      reject(new Error(`formulon-mcp ${args.join(" ")} did not exit within ${CLI_TIMEOUT_MS}ms`));
    }, CLI_TIMEOUT_MS);
    child.stdout.on("data", (chunk) => {
      stdout += chunk;
    });
    child.stderr.on("data", (chunk) => {
      stderr += chunk;
    });
    child.on("error", (error) => {
      clearTimeout(timer);
      reject(error);
    });
    child.on("close", (code, signal) => {
      clearTimeout(timer);
      resolve({ code, signal, stdout, stderr });
    });
    child.stdin.on("error", () => {
      // The child may exit before reading all of a long input.
    });
    child.stdin.end(input);
  });
}

async function withHome(fn) {
  const home = await mkdtemp(path.join(tmpdir(), "formulon-mcp-cli-"));
  try {
    return await fn(home);
  } finally {
    await rm(home, { recursive: true, force: true });
  }
}

const readJson = async (file) => JSON.parse(await readFile(file, "utf8"));
const CLAUDE_FILE = (home) => path.join(home, ".claude.json");
const CODEX_FILE = (home) => path.join(home, ".codex", "config.toml");

test("init with every answer piped at once writes the chosen profile and exits 0", async () => {
  await withHome(async (home) => {
    // Targets, locale (Japanese), host (Windows), proceed.
    const result = await runCli(home, ["init"], "1\n2\n1\ny\n");
    assert.equal(result.code, 0, result.stderr);
    assert.equal(result.stderr, "");
    assert.deepEqual((await readJson(CLAUDE_FILE(home))).mcpServers.formulon, {
      command: "npx",
      args: ["-y", "@libraz/formulon-mcp"],
      env: { FORMULON_MCP_PROFILE: "win-365-ja_JP" },
    });
    assert.match(result.stdout, /Excel profile: win-365-ja_JP/);
    assert.match(result.stdout, /Wrote ~\/\.claude\.json/);
    assert.match(result.stdout, /Done\. Restart your MCP client/);
  });
});

test("init with the engine-default locale writes no env and skips the host question", async () => {
  await withHome(async (home) => {
    // Locale 0 then proceed: a host answer would be read as the proceed answer.
    const result = await runCli(home, ["init"], "1\n0\ny\n");
    assert.equal(result.code, 0, result.stderr);
    assert.deepEqual((await readJson(CLAUDE_FILE(home))).mcpServers.formulon, {
      command: "npx",
      args: ["-y", "@libraz/formulon-mcp"],
    });
    assert.match(result.stdout, /Excel profile: engine default \(win-365-en_US\)/);
    assert.doesNotMatch(result.stdout, /Excel host:/);
  });
});

const PROFILE_FLAG_FORMS = [
  [["init", "--profile", "win-365-ja_JP"], "win-365-ja_JP"],
  [["init", "--profile=mac-365-ja_JP"], "mac-365-ja_JP"],
  [["init", "--profile=win-365-de_DE"], "win-365-de_DE"],
  [["init", "--profile", "mac-365-th_TH"], "mac-365-th_TH"],
];

for (const [args, profile] of PROFILE_FLAG_FORMS) {
  test(`init ${args.slice(1).join(" ")} skips the locale and host menus`, async () => {
    await withHome(async (home) => {
      // Only the target and the confirmation are asked.
      const result = await runCli(home, args, "1,3\ny\n");
      assert.equal(result.code, 0, result.stderr);
      assert.doesNotMatch(result.stdout, /Excel locale new sessions evaluate with/);
      assert.doesNotMatch(result.stdout, /Excel host:/);
      assert.match(result.stdout, new RegExp(`Excel profile: ${profile}`));
      assert.equal(
        (await readJson(CLAUDE_FILE(home))).mcpServers.formulon.env.FORMULON_MCP_PROFILE,
        profile,
      );
      assert.match(
        await readFile(CODEX_FILE(home), "utf8"),
        new RegExp(`env = \\{ FORMULON_MCP_PROFILE = "${profile}" \\}\\n$`),
      );
    });
  });
}

const BAD_PROFILE_FLAGS = [
  [["init", "--profile"], /^\[formulon-mcp\] --profile needs a profile id/],
  [["init", "--profile="], /^\[formulon-mcp\] Unknown Excel profile: \s*\(expected/],
  [["init", "--profile", "win-365-xx_XX"], /Unknown Excel profile: win-365-xx_XX/],
  [["init", "--profile=win-365-xx_XX"], /Unknown Excel profile: win-365-xx_XX/],
  [["init", "--profile", "ja_JP"], /Unknown Excel profile: ja_JP/],
  [["init", "--profile=WIN-365-ja_JP"], /Unknown Excel profile: WIN-365-ja_JP/],
];

for (const [args, pattern] of BAD_PROFILE_FLAGS) {
  test(`init ${args.slice(1).join(" ")} fails before asking anything`, async () => {
    await withHome(async (home) => {
      const result = await runCli(home, args, "1\ny\n");
      assert.equal(result.code, 1);
      assert.equal(result.signal, null);
      assert.match(result.stderr, pattern);
      assert.equal(result.stdout, "", "no menu is shown for a rejected profile");
      assert.deepEqual(await readdir(home), []);
    });
  });
}

const TRUNCATED_INPUTS = [
  ["", /Input ended before an answer to: Choice \[1\]:/],
  ["1\n", /Input ended before an answer to: Choice \[1\]:/],
  ["1\n2\n", new RegExp(`Input ended before an answer to: Choice \\[${DEFAULT_HOST_KEY}\\]:`)],
  ["1\n2\n1\n", /Input ended before an answer to: Proceed\? \[Y\/n\]/],
  ["1\n0\n", /Input ended before an answer to: Proceed\? \[Y\/n\]/],
];

for (const [input, pattern] of TRUNCATED_INPUTS) {
  test(`init exits 1 and names the unanswered question for input ${JSON.stringify(input)}`, async () => {
    await withHome(async (home) => {
      const result = await runCli(home, ["init"], input);
      assert.equal(result.code, 1);
      assert.match(result.stderr, /^\[formulon-mcp\] Input ended before an answer to:/);
      assert.match(result.stderr, pattern);
      assert.deepEqual(await readdir(home), [], "nothing is written");
    });
  });
}

const INVALID_ANSWERS = [
  ["9\n", /Invalid choice: 9/],
  [" , \n", /No targets selected/],
  ["1,x\n", /Invalid choice: x/],
  ["1\n99\n", /Invalid choice: 99/],
  ["1\nja\n", /Invalid choice: ja/],
  ["1\n2\n3\n", /Invalid choice: 3/],
];

for (const [input, pattern] of INVALID_ANSWERS) {
  test(`init rejects the answers ${JSON.stringify(input)}`, async () => {
    await withHome(async (home) => {
      const result = await runCli(home, ["init"], `${input}y\ny\n`);
      assert.equal(result.code, 1);
      assert.match(result.stderr, pattern);
      assert.deepEqual(await readdir(home), []);
    });
  });
}

const PROCEED_ANSWERS = [
  ["y", true],
  ["Y", true],
  ["yes", true],
  ["YES", true],
  [" y ", true],
  ["", true],
  ["n", false],
  ["N", false],
  ["no", false],
  ["maybe", false],
  ["yy", false],
];

for (const [answer, proceeds] of PROCEED_ANSWERS) {
  test(`init treats ${JSON.stringify(answer)} at Proceed as ${proceeds ? "yes" : "no"}`, async () => {
    await withHome(async (home) => {
      const result = await runCli(home, ["init", "--profile=win-365-ja_JP"], `1\n${answer}\n`);
      assert.equal(result.code, 0, result.stderr);
      if (proceeds) {
        assert.equal(
          (await readJson(CLAUDE_FILE(home))).mcpServers.formulon.env.FORMULON_MCP_PROFILE,
          "win-365-ja_JP",
        );
      } else {
        assert.match(result.stdout, /Aborted\./);
        assert.doesNotMatch(result.stdout, /Wrote /);
        assert.deepEqual(await readdir(home), []);
      }
    });
  });
}

/** The locale menu default each LANG should produce, as the init menu shows it. */
const LANG_DEFAULTS = {
  "ja_JP.UTF-8": "2",
  "en_US.UTF-8": "1",
  "de_DE.UTF-8": "3",
  C: "1",
  "": "0",
};
const LOCALE_ANSWER = { blank: "", 2: "2", 0: "0", 14: "14" };
const HOST_ANSWER = { blank: "", 1: "1", 2: "2" };
const PROCEED_ANSWER = { y: "y", blank: "", n: "n" };
const TARGET_ANSWER = { 1: "1", blank: "", "1,3": "1,3", 3: "3" };
const LANG_KEYS = {
  ja_JP: "ja_JP.UTF-8",
  en_US: "en_US.UTF-8",
  de_DE: "de_DE.UTF-8",
  C: "C",
  empty: "",
};

/** Pairwise rows of (target, locale, host, LANG, proceed); 25 rows covering every value pair. */
const INIT_FLOW_CASES = [
  ["blank", "0", "2", "empty", "blank"],
  ["1", "14", "blank", "de_DE", "n"],
  ["3", "blank", "1", "en_US", "blank"],
  ["1,3", "14", "1", "ja_JP", "blank"],
  ["1,3", "2", "blank", "C", "blank"],
  ["3", "2", "2", "empty", "n"],
  ["1", "blank", "1", "empty", "y"],
  ["blank", "14", "2", "en_US", "y"],
  ["blank", "blank", "2", "de_DE", "n"],
  ["1", "0", "blank", "en_US", "blank"],
  ["1,3", "2", "1", "de_DE", "y"],
  ["1,3", "0", "2", "de_DE", "blank"],
  ["3", "0", "2", "ja_JP", "y"],
  ["blank", "2", "1", "de_DE", "blank"],
  ["3", "14", "blank", "empty", "blank"],
  ["1,3", "blank", "1", "en_US", "n"],
  ["3", "0", "1", "C", "n"],
  ["1", "blank", "2", "C", "y"],
  ["blank", "14", "blank", "C", "y"],
  ["3", "blank", "2", "de_DE", "y"],
  ["blank", "blank", "blank", "ja_JP", "n"],
  ["1,3", "blank", "2", "empty", "n"],
  ["3", "2", "1", "en_US", "blank"],
  ["1", "0", "2", "ja_JP", "n"],
  ["1", "2", "1", "ja_JP", "n"],
];

for (const [targetKey, localeKey, hostKey, langKey, proceedKey] of INIT_FLOW_CASES) {
  test(`init flow: target ${targetKey}, locale ${localeKey}, host ${hostKey}, LANG ${langKey}, proceed ${proceedKey}`, async () => {
    await withHome(async (home) => {
      const lang = LANG_KEYS[langKey];
      const defaultLocale = LANG_DEFAULTS[lang];
      const effectiveLocale = LOCALE_ANSWER[localeKey] || defaultLocale;
      const effectiveHost = HOST_ANSWER[hostKey] || DEFAULT_HOST_KEY;
      const profile =
        effectiveLocale === "0"
          ? undefined
          : `${effectiveHost === "1" ? "win" : "mac"}-365-${LOCALE_CODES[Number(effectiveLocale) - 1]}`;
      const proceeds = proceedKey !== "n";
      const targets = TARGET_ANSWER[targetKey] || "1";

      const answers = [
        TARGET_ANSWER[targetKey],
        LOCALE_ANSWER[localeKey],
        ...(effectiveLocale === "0" ? [] : [HOST_ANSWER[hostKey]]),
        PROCEED_ANSWER[proceedKey],
      ];
      const result = await runCli(home, ["init"], `${answers.join("\n")}\n`, { LANG: lang });
      assert.equal(result.code, 0, result.stderr);
      // The prompt advertises the default that a bare Enter takes.
      assert.ok(result.stdout.includes(`Choice [${defaultLocale}]: `), result.stdout);
      if (effectiveLocale !== "0") {
        assert.ok(result.stdout.includes(`Choice [${DEFAULT_HOST_KEY}]: `), result.stdout);
      }
      assert.ok(
        result.stdout.includes(`Excel profile: ${profile ?? "engine default (win-365-en_US)"}`),
      );

      if (!proceeds) {
        assert.match(result.stdout, /Aborted\./);
        assert.deepEqual(await readdir(home), []);
        return;
      }
      if (targets.split(",").includes("1")) {
        const entry = (await readJson(CLAUDE_FILE(home))).mcpServers.formulon;
        assert.deepEqual(entry.env, profile ? { FORMULON_MCP_PROFILE: profile } : undefined);
      } else {
        await assert.rejects(readFile(CLAUDE_FILE(home)), { code: "ENOENT" });
      }
      if (targets.split(",").includes("3")) {
        const toml = await readFile(CODEX_FILE(home), "utf8");
        assert.equal(toml.match(/^\[mcp_servers\.formulon\]$/gm)?.length, 1);
        if (profile) {
          assert.ok(toml.includes(`env = { FORMULON_MCP_PROFILE = "${profile}" }`));
        } else {
          assert.doesNotMatch(toml, /FORMULON_MCP_PROFILE/);
        }
      } else {
        await assert.rejects(readFile(CODEX_FILE(home)), { code: "ENOENT" });
      }
    });
  });
}

test("the system locale decides what a bare Enter picks at the locale prompt", async () => {
  const outcomes = {};
  for (const lang of ["ja_JP.UTF-8", "en_US.UTF-8", "de_DE.UTF-8", "fr_FR.UTF-8", "ko_KR.UTF-8"]) {
    await withHome(async (home) => {
      const result = await runCli(home, ["init"], "1\n\n1\ny\n", { LANG: lang });
      assert.equal(result.code, 0, result.stderr);
      outcomes[lang] = (
        await readJson(CLAUDE_FILE(home))
      ).mcpServers.formulon.env.FORMULON_MCP_PROFILE;
    });
  }
  assert.deepEqual(outcomes, {
    "ja_JP.UTF-8": "win-365-ja_JP",
    "en_US.UTF-8": "win-365-en_US",
    "de_DE.UTF-8": "win-365-de_DE",
    "fr_FR.UTF-8": "win-365-fr_FR",
    "ko_KR.UTF-8": "win-365-ko_KR",
  });
});

test("init preserves an existing config and replaces only the formulon entry", async () => {
  await withHome(async (home) => {
    await writeFile(
      CLAUDE_FILE(home),
      JSON.stringify({ theme: "dark", mcpServers: { other: { command: "node", args: ["x"] } } }),
    );
    const result = await runCli(home, ["init", "--profile=win-365-de_DE"], "\ny\n");
    assert.equal(result.code, 0, result.stderr);
    assert.match(result.stdout, /\(merge\)/);
    const config = await readJson(CLAUDE_FILE(home));
    assert.equal(config.theme, "dark");
    assert.deepEqual(config.mcpServers.other, { command: "node", args: ["x"] });
    assert.equal(config.mcpServers.formulon.env.FORMULON_MCP_PROFILE, "win-365-de_DE");

    const again = await runCli(home, ["init"], "1\n0\ny\n");
    assert.equal(again.code, 0, again.stderr);
    assert.match(again.stdout, /\(replace formulon\)/);
    assert.equal((await readJson(CLAUDE_FILE(home))).mcpServers.formulon.env, undefined);
  });
});

test("uninstall removes the formulon entry and its env from the chosen configs", async () => {
  await withHome(async (home) => {
    await writeFile(
      CLAUDE_FILE(home),
      JSON.stringify({ mcpServers: { other: { command: "node" } } }),
    );
    const install = await runCli(home, ["init", "--profile=win-365-ja_JP"], "1,3\ny\n");
    assert.equal(install.code, 0, install.stderr);
    await writeFile(
      CODEX_FILE(home),
      `[keep]\nv = 1\n\n${(await readFile(CODEX_FILE(home), "utf8")).trimEnd()}\n`,
    );

    const result = await runCli(home, ["uninstall"], "1,3\ny\n");
    assert.equal(result.code, 0, result.stderr);
    assert.match(result.stdout, /Removed formulon from ~\/\.claude\.json/);
    assert.match(result.stdout, /Removed formulon from ~\/\.codex\/config\.toml/);
    const config = await readJson(CLAUDE_FILE(home));
    assert.deepEqual(config.mcpServers, { other: { command: "node" } });
    const toml = await readFile(CODEX_FILE(home), "utf8");
    assert.doesNotMatch(toml, /formulon|FORMULON_MCP_PROFILE/);
    assert.match(toml, /\[keep\]\nv = 1\n/);

    // A second run finds nothing to remove.
    const again = await runCli(home, ["uninstall"], "1,3\ny\n");
    assert.equal(again.code, 0, again.stderr);
    assert.match(again.stdout, /No formulon in ~\/\.claude\.json; skipped\./);
  });
});

test("uninstall with the default selection skips files that do not exist", async () => {
  await withHome(async (home) => {
    const install = await runCli(home, ["init", "--profile=win-365-ja_JP"], "1\ny\n");
    assert.equal(install.code, 0, install.stderr);
    const result = await runCli(home, ["uninstall"], "\ny\n");
    assert.equal(result.code, 0, result.stderr);
    assert.match(result.stdout, /Removed formulon from ~\/\.claude\.json/);
    assert.equal(result.stdout.match(/does not exist; skipped\./g)?.length, 3);
    assert.deepEqual((await readJson(CLAUDE_FILE(home))).mcpServers, {});
  });
});

test("uninstall declined or truncated changes nothing", async () => {
  await withHome(async (home) => {
    await runCli(home, ["init", "--profile=win-365-ja_JP"], "1\ny\n");
    const before = await readFile(CLAUDE_FILE(home), "utf8");

    const declined = await runCli(home, ["uninstall"], "1\nn\n");
    assert.equal(declined.code, 0, declined.stderr);
    assert.match(declined.stdout, /Aborted\./);
    assert.equal(await readFile(CLAUDE_FILE(home), "utf8"), before);

    const truncated = await runCli(home, ["uninstall"], "1\n");
    assert.equal(truncated.code, 1);
    assert.match(truncated.stderr, /Input ended before an answer to: Proceed\? \[Y\/n\]/);
    assert.equal(await readFile(CLAUDE_FILE(home), "utf8"), before);

    const invalid = await runCli(home, ["uninstall"], "7\ny\n");
    assert.equal(invalid.code, 1);
    assert.match(invalid.stderr, /Invalid choice: 7/);
    assert.equal(await readFile(CLAUDE_FILE(home), "utf8"), before);
  });
});

test("help and version do not touch any config", async () => {
  await withHome(async (home) => {
    const help = await runCli(home, ["--help"], "");
    assert.equal(help.code, 0);
    assert.match(help.stdout, /formulon-mcp init \[--profile <id>\]/);
    const version = await runCli(home, ["--version"], "");
    assert.equal(version.code, 0);
    assert.match(version.stdout, /^\d+\.\d+\.\d+\n$/);
    assert.deepEqual(await readdir(home), []);
  });
});
