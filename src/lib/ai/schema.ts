import { z } from "zod";

/**
 * Structured fields AI (or the heuristic fallback) extracts from an uploaded
 * Structure/Mix file. Mirrors the field list in the project spec section 2-1.
 * Every field is optional/nullable - source files are inconsistent, and the
 * UI must be able to show "not detected" rather than a guessed value.
 */
export const CampaignExtractionSchema = z.object({
  brandName: z.string().nullable().describe("Brand or advertiser name, e.g. 'Marriott Phu Quoc'"),
  product: z.string().nullable().describe("Product or service being advertised"),
  industry: z.string().nullable().describe("Industry/vertical, e.g. 'Hotel', 'E-commerce'"),
  market: z.string().nullable().describe("Country or market, e.g. 'Vietnam'"),
  targetAudience: z.string().nullable(),
  campaignObjective: z.string().nullable().describe("e.g. 'Booking', 'Awareness', 'Lead gen'"),
  budget: z.number().nullable().describe("Total budget as a plain number, no currency symbol"),
  currency: z.string().nullable().describe("ISO-ish currency code or symbol, e.g. 'USD', 'KRW'"),
  campaignPeriod: z.string().nullable().describe("Human-readable period, e.g. 'August 2026'"),
  mediaChannels: z.array(z.string()).describe("Media channels found in the file, e.g. ['Naver SA','Meta']"),
  campaignStructureSummary: z
    .string()
    .nullable()
    .describe("1-3 sentence summary of the campaign/ad-group structure found"),
  keywords: z.array(z.string()).describe("Notable keywords found, if any"),
  landingPages: z.array(z.string()).describe("Landing page URLs found, if any"),
  promotion: z.string().nullable().describe("Any promotion/seasonal offer mentioned"),
  creativeRequirements: z.string().nullable(),
  notes: z.string().nullable().describe("Anything else relevant that doesn't fit above fields"),
});

export type CampaignExtraction = z.infer<typeof CampaignExtractionSchema>;

export function emptyCampaignExtraction(): CampaignExtraction {
  return {
    brandName: null,
    product: null,
    industry: null,
    market: null,
    targetAudience: null,
    campaignObjective: null,
    budget: null,
    currency: null,
    campaignPeriod: null,
    mediaChannels: [],
    campaignStructureSummary: null,
    keywords: [],
    landingPages: [],
    promotion: null,
    creativeRequirements: null,
    notes: null,
  };
}
