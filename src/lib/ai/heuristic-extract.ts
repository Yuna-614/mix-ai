import type { ParsedWorkbook } from "../excel/parse";
import { emptyCampaignExtraction, type CampaignExtraction } from "./schema";

const KNOWN_CHANNELS = [
  "Naver SA",
  "Naver GFA",
  "Naver Search",
  "Naver DA",
  "Google Search",
  "Google PMax",
  "Google Display",
  "Google Ads",
  "Google",
  "Meta",
  "Facebook",
  "Instagram",
  "TikTok",
  "Criteo",
  "DV360",
  "YouTube",
  "Kakao",
  "GFA",
  "DA",
  "PPC",
  "SA",
];

const MONTHS = [
  "January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December",
];

const CURRENCY_HINTS: Record<string, string> = {
  "$": "USD",
  "₩": "KRW",
  "€": "EUR",
  "£": "GBP",
  "₫": "VND",
  "¥": "JPY",
};

/**
 * Best-effort, non-AI extraction from a filename + parsed sheet text. Used
 * when no AI_MODEL/API key is configured, so upload+parsing stays usable
 * without credentials. Deliberately conservative: prefers null over a wrong
 * guess for fields it can't infer reliably (budget, objective, target).
 */
export function heuristicExtractCampaign(
  workbook: ParsedWorkbook
): CampaignExtraction {
  const result = emptyCampaignExtraction();
  const text = workbook.flattenedText;
  const baseName = workbook.fileName.replace(/\.[^.]+$/, "");

  // --- Period: month name + optional year. Filenames use "_"/"-" as
  // separators, which \b treats as word characters, so split into tokens
  // first rather than relying on regex word boundaries. ---
  const nameTokens = baseName.split(/[_\-\s]+/).filter(Boolean);
  const monthIndex = nameTokens.findIndex((t) => MONTHS.some((m) => m.toLowerCase() === t.toLowerCase()));
  if (monthIndex !== -1) {
    const month = MONTHS.find((m) => m.toLowerCase() === nameTokens[monthIndex].toLowerCase());
    const year = /^\d{4}$/.test(nameTokens[monthIndex + 1] ?? "") ? nameTokens[monthIndex + 1] : undefined;
    result.campaignPeriod = year ? `${month} ${year}` : month ?? null;
  } else {
    const monthPattern = new RegExp(`\\b(${MONTHS.join("|")})\\b(\\s+\\d{4})?`, "i");
    const periodSource = monthPattern.exec(text);
    if (periodSource) result.campaignPeriod = periodSource[0].trim();
  }

  // --- Brand name: filename tokens, minus month/type/year noise ---
  const noiseWords = new Set(
    [...MONTHS, "Structure", "Mix", "Media", "Plan", "Final", "Draft", "v1", "v2"].map((w) =>
      w.toLowerCase()
    )
  );
  const tokens = nameTokens
    .filter((t) => !/^\d{4}$/.test(t))
    .filter((t) => !noiseWords.has(t.toLowerCase()));
  if (tokens.length > 0) {
    result.brandName = tokens.join(" ");
  }

  // --- Channels: scan flattened text for known channel names. Longer names
  // first, and drop any shorter match that's just a substring of one already
  // found (e.g. don't report "SA" separately when "Naver SA" matched). ---
  const foundChannels: string[] = [];
  for (const channel of [...KNOWN_CHANNELS].sort((a, b) => b.length - a.length)) {
    const re = new RegExp(`\\b${channel.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\b`, "i");
    if (!re.test(text)) continue;
    const alreadyCovered = foundChannels.some((existing) =>
      existing.toLowerCase().includes(channel.toLowerCase())
    );
    if (!alreadyCovered) foundChannels.push(channel);
  }
  result.mediaChannels = foundChannels;

  // --- Currency: first recognizable symbol/code in the text ---
  for (const [symbol, code] of Object.entries(CURRENCY_HINTS)) {
    if (text.includes(symbol)) {
      result.currency = code;
      break;
    }
  }
  if (!result.currency) {
    const codeMatch = /\b(USD|KRW|VND|EUR|GBP|JPY)\b/.exec(text);
    if (codeMatch) result.currency = codeMatch[1];
  }

  // --- Landing pages: any URL-looking token ---
  const urlMatches = text.match(/https?:\/\/[^\s|]+/g);
  if (urlMatches) {
    result.landingPages = Array.from(new Set(urlMatches)).slice(0, 20);
  }

  result.campaignStructureSummary = `Detected ${workbook.sheets.length} sheet(s): ${workbook.sheetNames.join(", ")}. Heuristic extraction only (no AI model configured) - review all fields before use.`;
  result.notes =
    "This extraction was produced by filename/keyword heuristics because no AI_MODEL/API key is configured. Set ANTHROPIC_API_KEY or OPENAI_API_KEY for AI-based extraction.";

  return result;
}
