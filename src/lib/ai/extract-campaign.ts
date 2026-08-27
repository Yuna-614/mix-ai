import { generateObject } from "ai";
import type { ParsedWorkbook } from "../excel/parse";
import { heuristicExtractCampaign } from "./heuristic-extract";
import { resolveModel } from "./provider";
import { CampaignExtractionSchema, type CampaignExtraction } from "./schema";

export interface ExtractionResult {
  extraction: CampaignExtraction;
  method: "ai" | "heuristic";
  modelId?: string;
  /** Set when AI extraction was attempted but failed and we fell back. */
  aiError?: string;
}

const SYSTEM_PROMPT = `You analyze uploaded advertising Structure/Mix Excel files for a performance
marketing team. Extract brand and campaign facts strictly from what is present in the
provided sheet content and file name - never invent numbers, dates, or names that don't
appear in the text. If a field cannot be determined from the content, return null (or an
empty array for list fields) rather than guessing. Media channel names should be copied
as they appear in the sheet (e.g. "Naver SA", "Meta", "GFA"), not normalized to a fixed
vocabulary - this file may reference channels never seen before.`;

/**
 * Extracts brand/campaign info from a parsed workbook. Uses the configured
 * AI model (see lib/ai/provider.ts) when available; otherwise falls back to
 * filename/keyword heuristics so upload+parsing works without any API key.
 */
export async function extractCampaignInfo(
  workbook: ParsedWorkbook
): Promise<ExtractionResult> {
  const resolved = resolveModel();

  if (!resolved) {
    return {
      extraction: heuristicExtractCampaign(workbook),
      method: "heuristic",
    };
  }

  try {
    const { object } = await generateObject({
      model: resolved.model,
      schema: CampaignExtractionSchema,
      system: SYSTEM_PROMPT,
      prompt: [
        `File name: ${workbook.fileName}`,
        `Sheets: ${workbook.sheetNames.join(", ")}`,
        "",
        "Sheet content (may be truncated):",
        workbook.flattenedText,
      ].join("\n"),
    });

    return {
      extraction: object,
      method: "ai",
      modelId: `${resolved.provider}:${resolved.modelId}`,
    };
  } catch (error) {
    // AI extraction is best-effort - never block the upload flow on it.
    return {
      extraction: heuristicExtractCampaign(workbook),
      method: "heuristic",
      aiError: error instanceof Error ? error.message : String(error),
    };
  }
}
