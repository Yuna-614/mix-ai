import { anthropic } from "@ai-sdk/anthropic";
import { openai } from "@ai-sdk/openai";
import type { LanguageModel } from "ai";

export type ResolvedModel = {
  provider: "anthropic" | "openai";
  modelId: string;
  model: LanguageModel;
};

/**
 * Resolves which AI model to use from environment variables only - never
 * hardcoded to one vendor. Format: AI_MODEL="<provider>:<model-id>", e.g.
 * "anthropic:claude-sonnet-5" or "openai:gpt-4o-mini".
 *
 * If AI_MODEL is unset, falls back to whichever API key is present
 * (Claude preferred, per project default). Returns null when no API key is
 * configured at all - callers must fall back to non-AI heuristics in that
 * case rather than throwing.
 */
export function resolveModel(): ResolvedModel | null {
  const raw = process.env.AI_MODEL?.trim();
  const hasAnthropic = Boolean(process.env.ANTHROPIC_API_KEY);
  const hasOpenAI = Boolean(process.env.OPENAI_API_KEY);

  let provider: "anthropic" | "openai" | undefined;
  let modelId: string | undefined;

  if (raw) {
    const [prefix, ...rest] = raw.split(":");
    if ((prefix === "anthropic" || prefix === "openai") && rest.length > 0) {
      provider = prefix;
      modelId = rest.join(":");
    } else {
      // AI_MODEL set without a recognized "provider:" prefix - treat the
      // whole value as a model id for whichever key is available.
      modelId = raw;
      provider = hasAnthropic ? "anthropic" : hasOpenAI ? "openai" : undefined;
    }
  } else if (hasAnthropic) {
    provider = "anthropic";
    modelId = "claude-sonnet-5";
  } else if (hasOpenAI) {
    provider = "openai";
    modelId = "gpt-4o-mini";
  }

  if (!provider || !modelId) return null;
  if (provider === "anthropic" && !hasAnthropic) return null;
  if (provider === "openai" && !hasOpenAI) return null;

  const model = provider === "anthropic" ? anthropic(modelId) : openai(modelId);
  return { provider, modelId, model };
}

export function isAiConfigured(): boolean {
  return resolveModel() !== null;
}
