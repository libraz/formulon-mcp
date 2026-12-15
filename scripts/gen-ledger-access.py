#!/usr/bin/env python3
"""Write src/session/ledger-access.ts from the Formulon name ledger.

The ledger (`tools/api/names.yaml` in the formulon repository) names every
binding operation `<noun>.<verb>` with its JavaScript spelling. This script
records whether the ledger's verb only reads (`get`, `list`, `evaluate`, `has`,
a handle accessor, ...) or may change the workbook, both per JavaScript method
name and per handle method (`PivotCache.refresh`), whose name the formulon
repository's API conventions derive from the entry's `handle:`. A name spelled
with conflicting verbs is recorded as a write, so a session is never left
wrongly clean.

Only names the installed `@libraz/formulon` declaration file declares as a
method are written: a bare name on any exported interface, `Class.method` on
that class or one it extends. The ledger also names raw binding methods the
declaration file does not export, and those never reach formulon_workbook_call.
The declaration file is read with the server's own parser from `dist/`, so the
project is built first. Run it with the ledger of the formulon tag the
dependency pins.

Usage: yarn run build && python3 scripts/gen-ledger-access.py <path to formulon>/tools/api/names.yaml
(needs PyYAML).
"""

from __future__ import annotations

import json
import re
import subprocess
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "src" / "session" / "ledger-access.ts"

# Lists each exported interface of the installed declaration file with its bases and method names.
DECLARED_METHODS = """
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, resolve } from "node:path";
import { parseExportedDeclarations, parseInterface } from "./dist/workbook-api-parser.js";
const require = createRequire(resolve("package.json"));
const pkgPath = require.resolve("@libraz/formulon/package.json");
const pkg = JSON.parse(readFileSync(pkgPath, "utf8"));
const source = readFileSync(resolve(dirname(pkgPath), pkg.types), "utf8");
const declarations = parseExportedDeclarations(source);
const out = {};
for (const [name, declaration] of declarations) {
  const parsed = declaration.kind === "interface" && parseInterface(source, name, declarations);
  if (parsed) out[name] = { extends: parsed.extends, methods: [...parsed.methods.keys()] };
}
process.stdout.write(JSON.stringify(out));
"""

# Verbs that only read. A verb outside this set (set, add, recalc, convert, apply, ...) is a write.
READ_PREFIXES = (
    "get",
    "list",
    "evaluate",
    "resolve",
    "format",
    "parse",
    "find",
    "validate",
    "is",
    "has",
    "compare",
    "localize",
    "canonicalize",
    "iter",
    "disposed",
)
# Verbs that hand out a handle or a namespace object without changing anything.
ACCESSOR_VERBS = {
    "sheet",
    "sheet_table",
    "table",
    "pivot",
    "pivot_cache",
    "drawing",
    "picture",
    "chart",
    "chartsheet_chart",
    "shape",
    "slicer",
    "ooxml",
    "sheet_iterator",
    "raw_sheet_count",
    "sheet_kind",
}


def access_of(key: str, js_name: str | None) -> str:
    verb = key.rsplit(".", 1)[-1]
    if verb in ACCESSOR_VERBS:
        return "read"
    # A `binding.*` key is named freely (`pivot_get_properties`), so its JavaScript name's verb decides.
    if key.startswith("binding.") and js_name:
        verb = re.sub(r"(?<!^)(?=[A-Z])", "_", js_name).lower()
    return "read" if verb.startswith(READ_PREFIXES) else "write"


def quote(name: str) -> str:
    return f'"{name}"' if "." in name else name


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print(__doc__.strip().splitlines()[-2], file=sys.stderr)
        return 2
    ledger_path = Path(argv[1]).resolve()
    sys.path.insert(0, str(ledger_path.parents[1] / "dev"))
    from binding_drift.api_conventions import handle_classes, handle_name

    ledger = yaml.safe_load(ledger_path.read_text(encoding="utf-8"))
    entries = ledger["entries"]
    collections = ledger.get("collections", {})
    access: dict[str, str] = {}

    def record(name: str, kind: str) -> None:
        access[name] = "write" if access.get(name, kind) != kind else kind

    for key, entry in entries.items():
        if not isinstance(entry, dict) or entry.get("kind") not in ("op", "list"):
            continue
        name = entry.get("js")
        method = handle_name(entry, "js", collections)
        kind = access_of(key, method or name)
        drop = entry.get("drop")
        # `drop.js` names a retired spelling; the entry's own `js` is gone only when it is that one.
        if name and not (isinstance(drop, dict) and drop.get("js") == name):
            record(name, kind)
        # A handle method outlives its raw binding, whose name it is derived from even when dropped.
        if method:
            for cls in handle_classes(entry):
                record(f"{cls}.{method}", kind)

    interfaces = json.loads(
        subprocess.run(
            ["node", "--input-type=module", "-e", DECLARED_METHODS],
            cwd=ROOT,
            check=True,
            capture_output=True,
            text=True,
        ).stdout
    )

    def declares(cls: str, method: str) -> bool:
        seen: set[str] = set()
        queue = [cls]
        while queue:
            current = queue.pop(0)
            if current in seen or current not in interfaces:
                continue
            seen.add(current)
            if method in interfaces[current]["methods"]:
                return True
            queue.extend(interfaces[current]["extends"])
        return False

    declared = {m for members in interfaces.values() for m in members["methods"]}
    access = {
        name: value
        for name, value in access.items()
        if (declares(*name.split(".", 1)) if "." in name else name in declared)
    }
    lines = [
        "// Generated by scripts/gen-ledger-access.py from the Formulon name ledger; do not edit.",
        "",
        "/** Whether each JavaScript method the ledger names (bare, or `Class.method` on a handle) only reads or may change the workbook. */",
        'export const LEDGER_ACCESS: Readonly<Record<string, "read" | "write">> = {',
    ]
    lines += [f'  {quote(name)}: "{access[name]}",' for name in sorted(access)]
    lines += ["};", ""]
    OUT.write_text("\n".join(lines), encoding="utf-8")
    print(f"wrote {OUT.relative_to(OUT.parents[2])}: {len(access)} methods")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
