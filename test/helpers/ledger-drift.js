import { readFileSync } from "node:fs";
import { getWorkbookApiCatalog, MODULE_KIND } from "../../dist/workbook-api.js";
import { parseExportedDeclarations, parseInterface } from "../../dist/workbook-api-parser.js";

export const REGEN_COMMAND =
  "yarn run build && python3 scripts/gen-ledger-access.py <formulon checkout at the pinned tag>/tools/api/names.yaml";

/**
 * Compares a method access table with the installed engine declaration file that
 * formulon_workbook_call reads: `unrecorded` lists catalog methods the table does not classify,
 * `stale` lists table names the declaration file does not declare as a method.
 */
export function ledgerDrift(table) {
  const catalog = getWorkbookApiCatalog();
  const source = readFileSync(catalog.typesPath, "utf8");
  const declarations = parseExportedDeclarations(source);
  const interfaces = new Map();
  for (const [name, declaration] of declarations) {
    const parsed = declaration.kind === "interface" && parseInterface(source, name, declarations);
    if (parsed) {
      interfaces.set(name, parsed);
    }
  }
  const lineage = (name) => {
    const found = [];
    const queue = [name];
    while (queue.length > 0) {
      const current = queue.shift();
      if (!found.includes(current) && interfaces.has(current)) {
        found.push(current);
        queue.push(...interfaces.get(current).extends);
      }
    }
    return found;
  };
  const callable = catalog.methods.filter((method) => method.target.kind !== MODULE_KIND);
  const unrecorded = callable
    .filter(
      (method) =>
        table[method.name] === undefined &&
        !lineage(method.target.kind).some((kind) => table[`${kind}.${method.name}`]),
    )
    .map((method) => `${method.target.kind}.${method.name}`);
  const declared = new Set(
    [...interfaces.values()].flatMap((parsed) => [...parsed.methods.keys()]),
  );
  const stale = Object.keys(table).filter((name) => {
    const dot = name.indexOf(".");
    if (dot < 0) {
      return !declared.has(name);
    }
    const method = name.slice(dot + 1);
    return !lineage(name.slice(0, dot)).some((kind) => interfaces.get(kind).methods.has(method));
  });
  return { covered: callable.length, unrecorded, stale };
}
