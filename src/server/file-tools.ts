import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { calculateLoaded, calculateOnce } from "../calculation.js";
import {
  applyMutation,
  type CellMutation,
  createOrLoadWorkbook,
  type ProfileId,
  saveWorkbook,
  type Workbook,
  workbookSummary,
} from "../formulon.js";
import { fail, fullSchema, LOADED_RECALC, ok, profileSchema } from "./shared.js";

const concreteMutationSchema = z.discriminatedUnion("type", [
  z.object({
    type: z.literal("number"),
    sheet: z.number().int().nonnegative(),
    row: z.number().int().nonnegative(),
    col: z.number().int().nonnegative(),
    value: z.number(),
  }),
  z.object({
    type: z.literal("bool"),
    sheet: z.number().int().nonnegative(),
    row: z.number().int().nonnegative(),
    col: z.number().int().nonnegative(),
    value: z.boolean(),
  }),
  z.object({
    type: z.literal("text"),
    sheet: z.number().int().nonnegative(),
    row: z.number().int().nonnegative(),
    col: z.number().int().nonnegative(),
    value: z.string(),
  }),
  z.object({
    type: z.literal("blank"),
    sheet: z.number().int().nonnegative(),
    row: z.number().int().nonnegative(),
    col: z.number().int().nonnegative(),
  }),
  z.object({
    type: z.literal("formula"),
    sheet: z.number().int().nonnegative(),
    row: z.number().int().nonnegative(),
    col: z.number().int().nonnegative(),
    formula: z.string(),
  }),
]);

export function registerFileTools(server: McpServer): void {
  server.registerTool(
    "formulon_inspect_workbook",
    {
      title: "Inspect workbook path",
      description:
        "Load an xlsx or xlsb workbook path and return a one-shot summary. `circularReferences` lists every cell (Sheet!A1) of an unresolved circular reference, read from the file without a recalc; it is empty while iterative calculation is on.",
      inputSchema: {
        path: z.string().describe("Path to an .xlsx or .xlsb workbook."),
        recalc: z
          .boolean()
          .default(false)
          .describe(
            `${LOADED_RECALC} False reads the values the file cached, as Excel shows them when it opens the file in Manual calculation.`,
          ),
        full: fullSchema,
        includeCells: z.boolean().default(false),
        maxCellsPerSheet: z.number().int().nonnegative().max(10_000).default(200),
        profile: profileSchema
          .optional()
          .describe(
            "Excel profile a recalc evaluates with; defaults to FORMULON_MCP_PROFILE, else win-365-en_US.",
          ),
      },
    },
    async ({ path, recalc, full, includeCells, maxCellsPerSheet, profile }) => {
      let workbook: Workbook | undefined;
      try {
        workbook = await createOrLoadWorkbook(path, profile as ProfileId | undefined, {
          cachedValues: !(recalc || full),
        });
        calculateLoaded(workbook, { recalc, full });
        return ok(workbookSummary(workbook, includeCells, maxCellsPerSheet));
      } catch (error) {
        return fail(error);
      } finally {
        workbook?.dispose();
      }
    },
  );

  server.registerTool(
    "formulon_update_workbook",
    {
      title: "One-shot workbook update",
      description:
        "Create or load a workbook, apply zero-based cell mutations as one calculation, and save as .xlsx or .xlsb. A loaded file keeps the cached results of formulas the mutations do not affect unless `full` is set. Inspect returned losses; use XLSX to preserve authored tables, pivots, print settings, and comments.",
      inputSchema: {
        inputPath: z.string().optional(),
        outputPath: z.string(),
        recalc: z
          .boolean()
          .default(true)
          .describe(
            "Calculate what the mutations leave pending; only a workbook in Manual calculation needs it, as automatic calculation is always current.",
          ),
        full: fullSchema,
        mutations: z.array(concreteMutationSchema).min(1).max(10_000),
        profile: profileSchema
          .optional()
          .describe(
            "Excel profile the workbook evaluates with; a new workbook is also created as Excel creates it in that locale. Defaults to FORMULON_MCP_PROFILE, else win-365-en_US.",
          ),
      },
    },
    async ({ inputPath, outputPath, recalc, full, mutations, profile }) => {
      let workbook: Workbook | undefined;
      try {
        const target = await createOrLoadWorkbook(inputPath, profile as ProfileId | undefined);
        workbook = target;
        calculateOnce(target, recalc && !full, () => {
          for (const mutation of mutations) {
            applyMutation(target, mutation as CellMutation);
          }
        });
        if (full) {
          target.recalcFull();
        }
        const saved = await saveWorkbook(workbook, outputPath);
        return ok({
          outputPath,
          bytes: saved.bytes,
          format: saved.format,
          losses: saved.losses,
          summary: workbookSummary(workbook, false, 0),
        });
      } catch (error) {
        return fail(error);
      } finally {
        workbook?.dispose();
      }
    },
  );
}
