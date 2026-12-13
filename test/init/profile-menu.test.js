import assert from "node:assert/strict";
import { test } from "vitest";
import {
  assertKnownProfile,
  defaultLocaleKey,
  PROFILE_LOCALES,
  parseProfileChoice,
  parseTargetChoice,
} from "../../dist/init.js";
import { LOCALE_CODES } from "../helpers/locales.js";

test("parseTargetChoice handles empty/explicit/invalid selections", () => {
  assert.deepEqual(parseTargetChoice("", "1,3"), ["claude-user", "codex"]);
  assert.deepEqual(parseTargetChoice("2", "1"), ["claude-project"]);
  assert.deepEqual(parseTargetChoice("4,1,4", "1"), ["claude-desktop", "claude-user"]);
  assert.throws(() => parseTargetChoice("9", "1"), /Invalid choice: 9/);
  assert.throws(() => parseTargetChoice(" , ", "1"), /No targets selected/);
});

test("init rejects a profile the engine does not know", async () => {
  await assertKnownProfile("win-365-ja_JP");
  await assert.rejects(assertKnownProfile("win-365-xx_XX"), /Unknown Excel profile/);
  await assert.rejects(assertKnownProfile("ja_JP"), /Unknown Excel profile/);
});

test("every profile the init menu offers is known to the engine", async () => {
  for (const { code } of PROFILE_LOCALES) {
    for (const host of ["win", "mac"]) {
      await assertKnownProfile(`${host}-365-${code}`);
    }
  }
});

test("maps the locale and host menu answers to a profile id", () => {
  const defaults = { locale: "2", host: "1" };
  assert.equal(parseProfileChoice("", "", defaults), "win-365-ja_JP");
  assert.equal(parseProfileChoice("1", "2", defaults), "mac-365-en_US");
  assert.equal(parseProfileChoice("0", "", defaults), undefined);
  assert.equal(parseProfileChoice("", "", { locale: "0", host: "1" }), undefined);
  assert.throws(() => parseProfileChoice("99", "", defaults), /Invalid choice: 99/);
  assert.throws(() => parseProfileChoice("ja", "", defaults), /Invalid choice: ja/);
  assert.throws(() => parseProfileChoice("2", "3", defaults), /Invalid choice: 3/);
});

test("defaults the locale menu to the system locale", () => {
  assert.equal(defaultLocaleKey("ja-JP"), "2");
  assert.equal(defaultLocaleKey("en-US"), "1");
  // A region the engine has no profile for falls back to the language.
  assert.equal(defaultLocaleKey("de-AT"), "3");
  assert.equal(defaultLocaleKey("ar-SA"), "0");
});

// ---------------------------------------------------------------------------
// Profile menu answers
// ---------------------------------------------------------------------------

test("the locale menu lists every supported locale in order", () => {
  assert.deepEqual(
    PROFILE_LOCALES.map((locale) => locale.code),
    LOCALE_CODES,
  );
});

test("maps every locale key and host key to its profile id", () => {
  const hosts = { 1: "win", 2: "mac" };
  for (const [index, code] of LOCALE_CODES.entries()) {
    for (const [hostKey, host] of Object.entries(hosts)) {
      const expected = `${host}-365-${code}`;
      const defaults = { locale: "0", host: "1" };
      assert.equal(parseProfileChoice(String(index + 1), hostKey, defaults), expected);
      // Surrounding whitespace is ignored on both answers.
      assert.equal(parseProfileChoice(` ${index + 1}\t`, ` ${hostKey} `, defaults), expected);
      // Blank answers take the defaults.
      assert.equal(
        parseProfileChoice("", "", { locale: String(index + 1), host: hostKey }),
        expected,
      );
      assert.equal(
        parseProfileChoice(String(index + 1), "", { ...defaults, host: hostKey }),
        expected,
      );
      assert.equal(
        parseProfileChoice("", hostKey, { ...defaults, locale: String(index + 1) }),
        expected,
      );
    }
  }
});

const PROFILE_ANSWERS = {
  localeRaw: {
    blank: "",
    ws: " \t",
    3: "3",
    padded3: " 3 ",
    0: "0",
    15: "15",
    "-1": "-1",
    "1.0": "1.0",
    ja: "ja",
    "01": "01",
  },
  hostRaw: { blank: "", 1: "1", padded2: " 2 ", 3: "3", x: "x" },
};

/**
 * Pairwise rows of (locale answer, host answer, default locale, default host);
 * 50 rows covering every value pair.
 */
const PROFILE_CHOICE_CASES = [
  ["0", "1", "99", "2"],
  ["ws", "x", "0", "1"],
  ["15", "1", "0", "2"],
  ["0", "padded2", "2", "1"],
  ["-1", "3", "2", "2"],
  ["padded3", "padded2", "0", "2"],
  ["1.0", "blank", "99", "1"],
  ["blank", "padded2", "99", "1"],
  ["15", "3", "99", "1"],
  ["ja", "x", "99", "1"],
  ["1.0", "x", "2", "2"],
  ["ws", "blank", "2", "2"],
  ["ja", "padded2", "0", "2"],
  ["blank", "blank", "0", "2"],
  ["01", "1", "2", "1"],
  ["-1", "1", "99", "1"],
  ["3", "padded2", "2", "2"],
  ["padded3", "blank", "99", "1"],
  ["3", "3", "0", "1"],
  ["-1", "padded2", "0", "1"],
  ["blank", "3", "2", "2"],
  ["0", "3", "0", "2"],
  ["padded3", "1", "2", "2"],
  ["ws", "padded2", "99", "1"],
  ["1.0", "padded2", "0", "1"],
  ["01", "x", "0", "2"],
  ["01", "3", "99", "1"],
  ["ja", "1", "2", "2"],
  ["3", "x", "99", "2"],
  ["1.0", "1", "2", "2"],
  ["-1", "blank", "0", "2"],
  ["padded3", "3", "2", "2"],
  ["padded3", "x", "99", "1"],
  ["3", "blank", "99", "2"],
  ["ja", "3", "0", "1"],
  ["1.0", "3", "99", "1"],
  ["3", "1", "2", "2"],
  ["15", "padded2", "0", "1"],
  ["ja", "blank", "0", "2"],
  ["0", "x", "99", "1"],
  ["ws", "3", "2", "1"],
  ["blank", "1", "0", "2"],
  ["-1", "x", "0", "1"],
  ["01", "padded2", "2", "1"],
  ["15", "x", "2", "1"],
  ["blank", "x", "0", "1"],
  ["15", "blank", "99", "2"],
  ["ws", "1", "0", "2"],
  ["0", "blank", "99", "1"],
  ["01", "blank", "99", "2"],
];

/** The documented rules, written out without the implementation's helpers. */
function expectedProfileChoice(localeRaw, hostRaw, defaults) {
  const localeKey = localeRaw.trim() || defaults.locale;
  if (localeKey === "0") {
    return { profile: undefined };
  }
  const number = /^[0-9]+$/.test(localeKey) ? Number(localeKey) : 0;
  if (number < 1 || number > LOCALE_CODES.length) {
    return { error: `Invalid choice: ${localeKey}` };
  }
  const hostKey = hostRaw.trim() || defaults.host;
  if (hostKey !== "1" && hostKey !== "2") {
    return { error: `Invalid choice: ${hostKey}` };
  }
  return { profile: `${hostKey === "1" ? "win" : "mac"}-365-${LOCALE_CODES[number - 1]}` };
}

for (const [localeKey, hostKey, defaultLocale, defaultHost] of PROFILE_CHOICE_CASES) {
  test(`parses the profile answers: locale ${localeKey}, host ${hostKey}, defaults ${defaultLocale}/${defaultHost}`, () => {
    const localeRaw = PROFILE_ANSWERS.localeRaw[localeKey];
    const hostRaw = PROFILE_ANSWERS.hostRaw[hostKey];
    const defaults = { locale: defaultLocale, host: defaultHost };
    const expected = expectedProfileChoice(localeRaw, hostRaw, defaults);
    if (expected.error) {
      assert.throws(
        () => parseProfileChoice(localeRaw, hostRaw, defaults),
        new RegExp(`^Error: ${expected.error.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}$`),
      );
    } else {
      assert.equal(parseProfileChoice(localeRaw, hostRaw, defaults), expected.profile);
    }
  });
}

test("the engine-default locale ignores the host answer, even an invalid one", () => {
  for (const host of ["", "1", "2", "3", "mac", "99"]) {
    assert.equal(parseProfileChoice("0", host, { locale: "2", host: "1" }), undefined);
    assert.equal(parseProfileChoice(" 0 ", host, { locale: "2", host: "9" }), undefined);
  }
});

test("rejects locale answers that are not a whole menu number", () => {
  const defaults = { locale: "2", host: "1" };
  for (const answer of ["15", "-1", "1.0", "ja", "+3", "0x3", "1e0", "00", "3,4", "٣"]) {
    assert.throws(
      () => parseProfileChoice(answer, "1", defaults),
      new RegExp(`^Error: Invalid choice: ${answer.replace(/[.+*?^${}()|[\]\\]/g, "\\$&")}$`),
      answer,
    );
  }
  // Leading zeros are still a number.
  assert.equal(parseProfileChoice("01", "1", defaults), "win-365-en_US");
  assert.equal(parseProfileChoice("014", "2", defaults), "mac-365-th_TH");
  for (const host of ["0", "3", "01", "win", "x", "1.0"]) {
    assert.throws(
      () => parseProfileChoice("2", host, defaults),
      new RegExp(`^Error: Invalid choice: ${host.replace(".", "\\.")}$`),
      host,
    );
  }
});

test("an invalid default is reported when the answer is blank", () => {
  assert.throws(
    () => parseProfileChoice("", "1", { locale: "99", host: "1" }),
    /Invalid choice: 99/,
  );
  assert.throws(() => parseProfileChoice("2", "", { locale: "2", host: "9" }), /Invalid choice: 9/);
});

test("accepts every menu locale on both hosts as a known profile", async () => {
  for (const code of LOCALE_CODES) {
    for (const host of ["win", "mac"]) {
      await assertKnownProfile(`${host}-365-${code}`);
    }
  }
  for (const bad of [
    "",
    "ja_JP",
    "win-365-ja-JP",
    "win-365-xx_XX",
    "win-364-ja_JP",
    "linux-365-ja_JP",
    "WIN-365-ja_JP",
    " win-365-ja_JP",
  ]) {
    await assert.rejects(assertKnownProfile(bad), /Unknown Excel profile/, JSON.stringify(bad));
  }
});

const SYSTEM_LOCALES = [
  ["ja-JP", "2"],
  ["ja_JP", "2"],
  ["ja", "2"],
  ["en-US", "1"],
  ["en-GB", "1"],
  ["en", "1"],
  ["de-DE", "3"],
  ["de-AT", "3"],
  ["de-CH", "3"],
  ["fr-FR", "4"],
  ["fr-CA", "4"],
  ["es-ES", "5"],
  ["es-AR", "5"],
  ["es-419", "5"],
  ["es-MX", "6"],
  ["pt-BR", "7"],
  ["pt-PT", "7"],
  ["it-IT", "8"],
  ["it-CH", "8"],
  ["nl-NL", "9"],
  ["nl-BE", "9"],
  ["ru-RU", "10"],
  ["ru-UA", "10"],
  ["zh-CN", "11"],
  ["zh-TW", "12"],
  // Without a region match the script decides: Hong Kong and Macau write Traditional.
  ["zh-HK", "12"],
  ["zh-MO", "12"],
  ["zh-SG", "11"],
  ["zh-Hant", "12"],
  ["zh-Hant-TW", "12"],
  ["zh-Hans", "11"],
  ["zh", "11"],
  ["ko-KR", "13"],
  ["ko", "13"],
  ["th-TH", "14"],
  ["th", "14"],
  // POSIX spellings, as LANG carries them, match like their BCP 47 forms.
  ["ja_JP.UTF-8", "2"],
  ["de_DE.UTF-8@euro", "3"],
  ["zh_HK", "12"],
  // Unicode extensions do not change the match.
  ["en-US-u-ca-gregory", "1"],
  ["ja-JP-u-ca-japanese", "2"],
  // No profile for these: the engine default is offered.
  ["ar-SA", "0"],
  ["hi-IN", "0"],
  ["sv-SE", "0"],
  ["C", "0"],
  ["POSIX", "0"],
  ["und", "0"],
  ["", "0"],
  ["x", "0"],
];

test("picks the menu default from a BCP 47 system locale", () => {
  for (const [tag, key] of SYSTEM_LOCALES) {
    assert.equal(defaultLocaleKey(tag), key, JSON.stringify(tag));
  }
  // Every menu locale is its own default, spelled with either separator.
  for (const [index, code] of LOCALE_CODES.entries()) {
    assert.equal(defaultLocaleKey(code), String(index + 1));
    assert.equal(defaultLocaleKey(code.replace("_", "-")), String(index + 1));
  }
});
