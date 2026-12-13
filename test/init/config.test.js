import assert from "node:assert/strict";
import { mkdir, mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "vitest";
import { writeJsonConfig } from "../../dist/init/config.js";
import {
  previewRemoveImpact,
  previewWriteImpact,
  removeFromClaudeConfig,
  removeFromCodexConfig,
  writeClaudeConfig,
  writeClaudeDesktopConfig,
  writeCodexConfig,
} from "../../dist/init.js";

const makeTmp = async () => {
  const dir = await mkdtemp(path.join(tmpdir(), "formulon-init-"));
  return {
    dir,
    cleanup: () => rm(dir, { recursive: true, force: true }),
  };
};

test("writeClaudeConfig creates a fresh JSON config with the formulon entry", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, "nested", ".claude.json");
    assert.equal(await previewWriteImpact(file), "(new)");

    await writeClaudeConfig(file);
    const parsed = JSON.parse(await readFile(file, "utf8"));
    assert.deepEqual(parsed.mcpServers.formulon, {
      command: "npx",
      args: ["-y", "@libraz/formulon-mcp"],
    });
  } finally {
    await cleanup();
  }
});

test("writeClaudeConfig preserves existing keys and other MCP servers", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, ".claude.json");
    const initial = {
      somethingElse: { keepMe: true },
      mcpServers: {
        other: { command: "node", args: ["./other.js"] },
      },
    };
    await writeFile(file, JSON.stringify(initial, null, 2));
    assert.equal(await previewWriteImpact(file), "(merge)");

    await writeClaudeConfig(file);
    const parsed = JSON.parse(await readFile(file, "utf8"));
    assert.deepEqual(parsed.somethingElse, { keepMe: true });
    assert.deepEqual(parsed.mcpServers.other, { command: "node", args: ["./other.js"] });
    assert.deepEqual(parsed.mcpServers.formulon, {
      command: "npx",
      args: ["-y", "@libraz/formulon-mcp"],
    });

    assert.equal(await previewWriteImpact(file), "(replace formulon)");
  } finally {
    await cleanup();
  }
});

test("writeCodexConfig appends a TOML block without touching other sections", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, ".codex", "config.toml");

    await writeCodexConfig(file);
    let content = await readFile(file, "utf8");
    assert.match(content, /\[mcp_servers\.formulon\]/);
    assert.match(content, /command = "npx"/);
    assert.match(content, /args = \["-y", "@libraz\/formulon-mcp"\]/);

    const seeded = '[mcp_servers.other]\ncommand = "node"\nargs = ["./other.js"]\n';
    await writeFile(file, seeded);
    assert.equal(await previewWriteImpact(file), "(merge)");
    await writeCodexConfig(file);
    content = await readFile(file, "utf8");
    assert.match(content, /\[mcp_servers\.other\]/);
    assert.match(content, /\[mcp_servers\.formulon\]/);
    assert.equal(await previewWriteImpact(file), "(replace formulon)");

    await writeCodexConfig(file);
    const occurrences = (await readFile(file, "utf8")).match(/\[mcp_servers\.formulon\]/g) ?? [];
    assert.equal(occurrences.length, 1);
  } finally {
    await cleanup();
  }
});

test("removeFromClaudeConfig drops only the formulon entry", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, ".claude.json");
    await writeFile(
      file,
      JSON.stringify({
        mcpServers: {
          other: { command: "node", args: ["./other.js"] },
          formulon: { command: "npx", args: ["-y", "@libraz/formulon-mcp"] },
        },
      }),
    );
    assert.equal(await previewRemoveImpact(file), "(remove formulon)");

    assert.equal(await removeFromClaudeConfig(file), "removed");
    const parsed = JSON.parse(await readFile(file, "utf8"));
    assert.equal(parsed.mcpServers.formulon, undefined);
    assert.deepEqual(parsed.mcpServers.other, { command: "node", args: ["./other.js"] });

    assert.equal(await removeFromClaudeConfig(file), "absent");
    assert.equal(await removeFromClaudeConfig(path.join(dir, "missing.json")), "no-file");
  } finally {
    await cleanup();
  }
});

test("removeFromCodexConfig keeps other TOML sections intact", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, "config.toml");
    await writeFile(
      file,
      [
        "[mcp_servers.other]",
        'command = "node"',
        'args = ["./other.js"]',
        "",
        "[mcp_servers.formulon]",
        'command = "npx"',
        'args = ["-y", "@libraz/formulon-mcp"]',
        "",
        "[other_section]",
        'value = "kept"',
        "",
      ].join("\n"),
    );

    assert.equal(await removeFromCodexConfig(file), "removed");
    const content = await readFile(file, "utf8");
    assert.match(content, /\[mcp_servers\.other\]/);
    assert.match(content, /\[other_section\]/);
    assert.doesNotMatch(content, /\[mcp_servers\.formulon\]/);

    assert.equal(await removeFromCodexConfig(file), "absent");
    assert.equal(await removeFromCodexConfig(path.join(dir, "missing.toml")), "no-file");
  } finally {
    await cleanup();
  }
});

test("removeFromCodexConfig drops sub-tables under the formulon section", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, "config.toml");
    // A hand-added [mcp_servers.formulon.env] must go with its parent: left
    // behind, it is an orphan sub-table of a server that no longer exists.
    await writeFile(
      file,
      [
        "[mcp_servers.other]",
        'command = "node"',
        "",
        "[mcp_servers.formulon]",
        'command = "npx"',
        'args = ["-y", "@libraz/formulon-mcp"]',
        "",
        "[mcp_servers.formulon.env]",
        'FORMULON_MCP_PRETTY = "1"',
        "",
        "[other_section]",
        'value = "kept"',
        "",
      ].join("\n"),
    );
    assert.equal(await previewRemoveImpact(file), "(remove formulon)");

    assert.equal(await removeFromCodexConfig(file), "removed");
    const content = await readFile(file, "utf8");
    assert.doesNotMatch(content, /mcp_servers\.formulon/);
    assert.doesNotMatch(content, /FORMULON_MCP_PRETTY/);
    assert.match(content, /\[mcp_servers\.other\]/);
    assert.match(content, /\[other_section\]/);
  } finally {
    await cleanup();
  }
});

test("config writes leave no temp file behind", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, ".claude.json");
    await writeClaudeConfig(file);
    await removeFromClaudeConfig(file);
    const leftovers = (await readdir(dir)).filter((name) => name.endsWith(".tmp"));
    assert.deepEqual(leftovers, []);
  } finally {
    await cleanup();
  }
});

test("init writes the default Excel profile into each client's env", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const json = path.join(dir, ".claude.json");
    await writeClaudeConfig(json, { profile: "win-365-ja_JP" });
    assert.deepEqual(JSON.parse(await readFile(json, "utf8")).mcpServers.formulon, {
      command: "npx",
      args: ["-y", "@libraz/formulon-mcp"],
      env: { FORMULON_MCP_PROFILE: "win-365-ja_JP" },
    });
    // Re-running without a profile writes the entry without one.
    await writeClaudeConfig(json);
    assert.equal(JSON.parse(await readFile(json, "utf8")).mcpServers.formulon.env, undefined);

    const toml = path.join(dir, "config.toml");
    await writeCodexConfig(toml, { profile: "mac-365-ja_JP" });
    assert.match(
      await readFile(toml, "utf8"),
      /\[mcp_servers\.formulon\]\ncommand = "npx"\nargs = \["-y", "@libraz\/formulon-mcp"\]\nenv = \{ FORMULON_MCP_PROFILE = "mac-365-ja_JP" \}\n$/,
    );
  } finally {
    await cleanup();
  }
});

// ---------------------------------------------------------------------------
// Config writers with a profile
// ---------------------------------------------------------------------------

const PROFILE_OPTIONS = {
  none: undefined,
  winJa: "win-365-ja_JP",
  macDe: "mac-365-de_DE",
  // An empty profile is no profile.
  empty: "",
};

const JSON_WRITERS = {
  claude: writeClaudeConfig,
  desktop: writeClaudeDesktopConfig,
  writeJson: writeJsonConfig,
};

const FORMULON_ARGS = ["-y", "@libraz/formulon-mcp"];

const OTHER_SERVER = { command: "node", args: ["./other.js"], env: { KEEP: "me" } };

/** Existing file contents (as text) and what must survive a rewrite of them. */
const JSON_STARTS = {
  absent: { text: undefined, kept: {} },
  empty: { text: "", kept: {} },
  noServers: {
    text: JSON.stringify({ theme: "dark", history: [1, 2, { nested: true }] }),
    kept: { theme: "dark", history: [1, 2, { nested: true }] },
  },
  otherServers: {
    text: JSON.stringify({ keep: { a: 1 }, mcpServers: { other: OTHER_SERVER } }),
    kept: { keep: { a: 1 }, other: OTHER_SERVER },
  },
  formulonPlain: {
    text: JSON.stringify({
      mcpServers: {
        formulon: { command: "npx", args: FORMULON_ARGS },
        other: OTHER_SERVER,
      },
      top: 1,
    }),
    kept: { other: OTHER_SERVER, top: 1 },
  },
  formulonWithEnv: {
    text: JSON.stringify({
      mcpServers: {
        other: OTHER_SERVER,
        formulon: {
          command: "npx",
          args: FORMULON_ARGS,
          env: { FORMULON_MCP_PROFILE: "mac-365-ja_JP", EXTRA: "x" },
        },
      },
    }),
    kept: { other: OTHER_SERVER },
  },
};

/** Pairwise rows of (writer, profile, existing file); 25 rows covering every value pair. */
const JSON_WRITER_CASES = [
  ["desktop", "none", "empty"],
  ["writeJson", "none", "otherServers"],
  ["claude", "macDe", "otherServers"],
  ["desktop", "winJa", "otherServers"],
  ["desktop", "macDe", "formulonWithEnv"],
  ["claude", "empty", "absent"],
  ["desktop", "empty", "absent"],
  ["writeJson", "winJa", "empty"],
  ["writeJson", "macDe", "formulonPlain"],
  ["claude", "winJa", "formulonWithEnv"],
  ["writeJson", "macDe", "absent"],
  ["desktop", "macDe", "noServers"],
  ["claude", "none", "absent"],
  ["writeJson", "empty", "noServers"],
  ["claude", "winJa", "noServers"],
  ["claude", "empty", "formulonPlain"],
  ["desktop", "none", "formulonPlain"],
  ["writeJson", "none", "noServers"],
  ["desktop", "winJa", "absent"],
  ["desktop", "empty", "otherServers"],
  ["claude", "none", "formulonWithEnv"],
  ["writeJson", "empty", "formulonWithEnv"],
  ["claude", "empty", "empty"],
  ["desktop", "winJa", "formulonPlain"],
  ["writeJson", "macDe", "empty"],
];

for (const [writerKey, profileKey, startKey] of JSON_WRITER_CASES) {
  test(`JSON config writer ${writerKey} with profile ${profileKey} over ${startKey}`, async () => {
    const { dir, cleanup } = await makeTmp();
    try {
      const file = path.join(dir, "nested", "config.json");
      const start = JSON_STARTS[startKey];
      if (start.text !== undefined) {
        await mkdir(path.dirname(file), { recursive: true });
        await writeFile(file, start.text);
      }
      const profile = PROFILE_OPTIONS[profileKey];
      await JSON_WRITERS[writerKey](file, profile === undefined ? undefined : { profile });

      const text = await readFile(file, "utf8");
      assert.ok(text.endsWith("}\n"), "ends with a newline");
      assert.equal(text, `${JSON.stringify(JSON.parse(text), null, 2)}\n`, "two-space JSON");
      const parsed = JSON.parse(text);
      // The entry is replaced as a whole: the launch command plus the profile, nothing older.
      assert.deepEqual(parsed.mcpServers.formulon, {
        command: "npx",
        args: FORMULON_ARGS,
        ...(profile ? { env: { FORMULON_MCP_PROFILE: profile } } : {}),
      });
      // Everything else is exactly as it was.
      const { formulon: _entry, ...otherServers } = parsed.mcpServers;
      const { mcpServers: _servers, ...otherKeys } = parsed;
      const { other, ...keptKeys } = start.kept;
      assert.deepEqual(otherKeys, keptKeys);
      assert.deepEqual(otherServers, other === undefined ? {} : { other });

      // Writing the same options again changes nothing.
      await JSON_WRITERS[writerKey](file, profile === undefined ? undefined : { profile });
      assert.equal(await readFile(file, "utf8"), text);
      assert.deepEqual(
        (await readdir(path.dirname(file))).filter((name) => name.endsWith(".tmp")),
        [],
      );

      // Uninstalling removes the entry with its env and nothing else.
      assert.equal(await removeFromClaudeConfig(file), "removed");
      const after = await readFile(file, "utf8");
      assert.doesNotMatch(after, /FORMULON_MCP_PROFILE/);
      const reparsed = JSON.parse(after);
      assert.equal(reparsed.mcpServers.formulon, undefined);
      assert.deepEqual(reparsed.mcpServers, other === undefined ? {} : { other });
    } finally {
      await cleanup();
    }
  });
}

test("a rewrite with a different profile replaces the old one", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, ".claude.json");
    await writeClaudeConfig(file, { profile: "win-365-ja_JP" });
    await writeClaudeConfig(file, { profile: "mac-365-de_DE" });
    assert.deepEqual(JSON.parse(await readFile(file, "utf8")).mcpServers.formulon.env, {
      FORMULON_MCP_PROFILE: "mac-365-de_DE",
    });
    await writeClaudeConfig(file, {});
    assert.equal(JSON.parse(await readFile(file, "utf8")).mcpServers.formulon.env, undefined);
  } finally {
    await cleanup();
  }
});

test("a JSON config that does not parse is left untouched", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, ".claude.json");
    await writeFile(file, '{ "mcpServers": { broken');
    await assert.rejects(writeClaudeConfig(file, { profile: "win-365-ja_JP" }), /Failed to parse/);
    await assert.rejects(removeFromClaudeConfig(file), /Failed to parse/);
    assert.equal(await readFile(file, "utf8"), '{ "mcpServers": { broken');
    assert.deepEqual(
      (await readdir(dir)).filter((name) => name.endsWith(".tmp")),
      [],
    );
  } finally {
    await cleanup();
  }
});

const CODEX_OTHER = [
  'model = "gpt"',
  "",
  "[mcp_servers.other]",
  'command = "node"',
  'args = ["./other.js"]',
  "",
  "[profiles.fast]",
  'model = "small"',
];

const CODEX_PLAIN = [
  "[mcp_servers.formulon]",
  'command = "npx"',
  'args = ["-y", "@libraz/formulon-mcp"]',
];

/** Existing TOML as `[kept text, formulon text]`, where the formulon part may sit anywhere. */
const TOML_STARTS = {
  absent: { before: undefined, formulon: [], after: [] },
  empty: { before: [], formulon: [], after: [] },
  otherTables: { before: CODEX_OTHER, formulon: [], after: [] },
  formulonPlain: { before: CODEX_OTHER, formulon: CODEX_PLAIN, after: [] },
  formulonInlineEnv: {
    before: CODEX_OTHER,
    formulon: [...CODEX_PLAIN, 'env = { FORMULON_MCP_PROFILE = "mac-365-ja_JP" }'],
    after: [],
  },
  formulonEnvSubtable: {
    before: CODEX_OTHER,
    formulon: [
      ...CODEX_PLAIN,
      "",
      "[mcp_servers.formulon.env]",
      'FORMULON_MCP_PROFILE = "mac-365-ja_JP"',
      'EXTRA = "1"',
    ],
    after: ["", "[other_section]", 'value = "kept"'],
  },
  formulonBetweenOthers: {
    before: ["[first]", 'a = "1"', ""],
    formulon: CODEX_PLAIN,
    after: ["", "[second]", 'b = "2"', "", "[[array_of_tables]]", 'c = "3"'],
  },
  lookalikeTables: {
    before: [
      "[mcp_servers.formulon-extra]",
      'command = "keep-1"',
      "",
      "[mcp_servers.formulon2]",
      'command = "keep-2"',
      "",
      "[mcp_servers.other.formulon]",
      'command = "keep-3"',
      "",
      "[mcp_servers.formulonx.env]",
      'KEEP = "4"',
    ],
    formulon: [],
    after: [],
  },
  crlf: {
    before: CODEX_OTHER,
    formulon: CODEX_PLAIN,
    after: ["", "[tail]", 'x = "1"'],
    eol: "\r\n",
  },
};

/** Pairwise rows of (profile, existing, writes); 36 rows covering every value pair. */
const TOML_WRITER_CASES = [
  ["empty", "otherTables", "profileChange"],
  ["macDe", "crlf", "profileChange"],
  ["winJa", "formulonEnvSubtable", "twice"],
  ["winJa", "crlf", "once"],
  ["macDe", "formulonPlain", "once"],
  ["none", "formulonBetweenOthers", "profileChange"],
  ["empty", "absent", "once"],
  ["winJa", "absent", "profileChange"],
  ["none", "formulonEnvSubtable", "once"],
  ["none", "empty", "twice"],
  ["empty", "lookalikeTables", "once"],
  ["macDe", "formulonBetweenOthers", "once"],
  ["macDe", "absent", "twice"],
  ["none", "lookalikeTables", "profileChange"],
  ["none", "crlf", "twice"],
  ["empty", "empty", "once"],
  ["winJa", "empty", "profileChange"],
  ["macDe", "lookalikeTables", "twice"],
  ["macDe", "empty", "twice"],
  ["empty", "formulonBetweenOthers", "twice"],
  ["macDe", "formulonInlineEnv", "twice"],
  ["winJa", "formulonInlineEnv", "profileChange"],
  ["macDe", "otherTables", "twice"],
  ["winJa", "lookalikeTables", "profileChange"],
  ["winJa", "otherTables", "once"],
  ["none", "absent", "once"],
  ["empty", "crlf", "once"],
  ["empty", "formulonEnvSubtable", "profileChange"],
  ["none", "formulonInlineEnv", "once"],
  ["macDe", "formulonEnvSubtable", "twice"],
  ["empty", "formulonPlain", "twice"],
  ["none", "otherTables", "twice"],
  ["none", "formulonPlain", "profileChange"],
  ["winJa", "formulonBetweenOthers", "profileChange"],
  ["empty", "formulonInlineEnv", "twice"],
  ["winJa", "formulonPlain", "once"],
];

const significantLines = (text) =>
  text
    .split("\n")
    .map((line) => line.trim())
    .filter((line) => line.length > 0);

const formulonBlock = (profile) => [
  "[mcp_servers.formulon]",
  'command = "npx"',
  'args = ["-y", "@libraz/formulon-mcp"]',
  ...(profile ? [`env = { FORMULON_MCP_PROFILE = "${profile}" }`] : []),
];

for (const [profileKey, startKey, writes] of TOML_WRITER_CASES) {
  test(`Codex TOML writer with profile ${profileKey} over ${startKey}, ${writes}`, async () => {
    const { dir, cleanup } = await makeTmp();
    try {
      const file = path.join(dir, ".codex", "config.toml");
      const start = TOML_STARTS[startKey];
      if (start.before !== undefined) {
        await mkdir(path.dirname(file), { recursive: true });
        await writeFile(
          file,
          [...start.before, ...start.formulon, ...start.after].join(start.eol ?? "\n"),
        );
      }
      const kept = [...(start.before ?? []), ...start.after];
      const profile = PROFILE_OPTIONS[profileKey];
      const options = profile === undefined ? undefined : { profile };

      await writeCodexConfig(file, options);
      const first = await readFile(file, "utf8");
      // Exactly one formulon table, last, with the env line inside it and no sub-table.
      const lines = significantLines(first);
      assert.deepEqual(lines.slice(-formulonBlock(profile).length), formulonBlock(profile));
      assert.equal(first.endsWith("\n"), true);
      assert.equal(first.match(/^\[mcp_servers\.formulon\]/gm)?.length, 1);
      assert.doesNotMatch(first, /mcp_servers\.formulon\.env/);
      if (!profile) {
        assert.doesNotMatch(first, /FORMULON_MCP_PROFILE/);
      }
      // Every other table, key and comment is kept in order.
      assert.deepEqual(
        lines.slice(0, -formulonBlock(profile).length),
        significantLines(kept.join("\n")),
      );

      if (writes === "twice") {
        await writeCodexConfig(file, options);
        assert.equal(await readFile(file, "utf8"), first, "a repeated write changes nothing");
      } else if (writes === "profileChange") {
        const changed = profile === "mac-365-de_DE" ? "win-365-ja_JP" : "mac-365-de_DE";
        await writeCodexConfig(file, { profile: changed });
        const second = significantLines(await readFile(file, "utf8"));
        assert.deepEqual(second.slice(-formulonBlock(changed).length), formulonBlock(changed));
        assert.deepEqual(
          second.slice(0, -formulonBlock(changed).length),
          significantLines(kept.join("\n")),
        );
        await writeCodexConfig(file, options);
        assert.equal(
          await readFile(file, "utf8"),
          first,
          "switching back restores the first write",
        );
      }

      assert.equal(await removeFromCodexConfig(file), "removed");
      const removed = await readFile(file, "utf8");
      assert.doesNotMatch(removed, /mcp_servers\.formulon\]/);
      assert.doesNotMatch(removed, /FORMULON_MCP_PROFILE/);
      assert.deepEqual(significantLines(removed), significantLines(kept.join("\n")));
      assert.equal(await removeFromCodexConfig(file), "absent");
      assert.deepEqual(
        (await readdir(path.dirname(file))).filter((name) => name.endsWith(".tmp")),
        [],
      );
    } finally {
      await cleanup();
    }
  });
}

test("a hand-added env sub-table is replaced along with its parent", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, "config.toml");
    await writeFile(
      file,
      [
        "[mcp_servers.formulon]",
        'command = "npx"',
        "",
        "[mcp_servers.formulon.env]",
        'FORMULON_MCP_PROFILE = "mac-365-ja_JP"',
        'OTHER = "x"',
        "",
        "[keep]",
        "v = 1",
        "",
      ].join("\n"),
    );
    await writeCodexConfig(file, { profile: "win-365-de_DE" });
    const content = await readFile(file, "utf8");
    assert.equal(content.match(/FORMULON_MCP_PROFILE/g)?.length, 1);
    assert.doesNotMatch(content, /OTHER/);
    assert.doesNotMatch(content, /mac-365-ja_JP/);
    assert.match(content, /\[keep\]\nv = 1\n/);
    assert.match(content, /env = \{ FORMULON_MCP_PROFILE = "win-365-de_DE" \}\n$/);
  } finally {
    await cleanup();
  }
});

// A header with a trailing comment is a valid TOML table header, so rewriting must
// replace it rather than append a second `[mcp_servers.formulon]` table.
test("replaces a formulon table whose header carries a trailing comment", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, "config.toml");
    await writeFile(
      file,
      ["[mcp_servers.formulon] # added by hand", 'command = "npx"', 'args = ["-y", "x"]', ""].join(
        "\n",
      ),
    );
    await writeCodexConfig(file, { profile: "win-365-ja_JP" });
    const content = await readFile(file, "utf8");
    assert.equal(content.match(/^\[mcp_servers\.formulon\]/gm)?.length ?? 0, 1);
    assert.doesNotMatch(content, /added by hand/);
  } finally {
    await cleanup();
  }
});

// The formulon table ends at the next header of any shape. A commented table or an
// array of tables after it must survive the rewrite and the removal intact.
test("keeps the tables after the formulon table whatever their header shape", async () => {
  const { dir, cleanup } = await makeTmp();
  try {
    const file = path.join(dir, "config.toml");
    const after = [
      "[other] # keep me",
      "key = 1",
      "",
      "[[arr]] # x",
      "v = 2",
      "",
      "  [indented.table]",
      'w = "3"',
    ];
    await writeFile(
      file,
      ["[mcp_servers.formulon]", 'command = "old"', "", ...after, ""].join("\n"),
    );
    await writeCodexConfig(file, { profile: "win-365-ja_JP" });
    let content = await readFile(file, "utf8");
    for (const line of after.filter((line) => line !== "")) {
      assert.equal(content.includes(line), true, line);
    }
    assert.doesNotMatch(content, /command = "old"/);
    assert.equal(content.match(/^\[mcp_servers\.formulon\]/gm)?.length ?? 0, 1);

    assert.equal(await removeFromCodexConfig(file), "removed");
    content = await readFile(file, "utf8");
    for (const line of after.filter((line) => line !== "")) {
      assert.equal(content.includes(line), true, line);
    }
    assert.doesNotMatch(content, /mcp_servers\.formulon/);
  } finally {
    await cleanup();
  }
});
