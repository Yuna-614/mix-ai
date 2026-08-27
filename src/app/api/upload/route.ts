import { randomUUID } from "crypto";
import { NextResponse } from "next/server";
import { extractCampaignInfo } from "@/lib/ai/extract-campaign";
import { parseExcelBuffer } from "@/lib/excel/parse";
import { createSupabaseServerClient } from "@/lib/supabase/server";

export const runtime = "nodejs";

const MAX_FILE_BYTES = 25 * 1024 * 1024; // 25MB
const ALLOWED_EXTENSIONS = [".xlsx", ".xlsm"];

function guessDocumentType(fileName: string): "mix" | "structure" | "unknown" {
  const lower = fileName.toLowerCase();
  if (lower.includes("mix")) return "mix";
  if (lower.includes("structure")) return "structure";
  return "unknown";
}

export async function POST(request: Request) {
  let formData: FormData;
  try {
    formData = await request.formData();
  } catch {
    return NextResponse.json({ error: "Expected multipart/form-data body" }, { status: 400 });
  }

  const file = formData.get("file");
  if (!(file instanceof File)) {
    return NextResponse.json({ error: "Missing 'file' field" }, { status: 400 });
  }

  const lowerName = file.name.toLowerCase();
  if (!ALLOWED_EXTENSIONS.some((ext) => lowerName.endsWith(ext))) {
    return NextResponse.json(
      { error: `Unsupported file type. Allowed: ${ALLOWED_EXTENSIONS.join(", ")}` },
      { status: 400 }
    );
  }

  if (file.size > MAX_FILE_BYTES) {
    return NextResponse.json(
      { error: `File too large. Max ${MAX_FILE_BYTES / (1024 * 1024)}MB` },
      { status: 400 }
    );
  }

  const buffer = Buffer.from(await file.arrayBuffer());

  let parsed;
  try {
    parsed = await parseExcelBuffer(buffer, file.name);
  } catch (error) {
    return NextResponse.json(
      { error: `Failed to parse Excel file: ${error instanceof Error ? error.message : String(error)}` },
      { status: 422 }
    );
  }

  const { extraction, method, modelId, aiError } = await extractCampaignInfo(parsed);

  let supabase;
  try {
    supabase = createSupabaseServerClient();
  } catch (error) {
    return NextResponse.json(
      { error: error instanceof Error ? error.message : "Supabase is not configured" },
      { status: 500 }
    );
  }

  const documentId = randomUUID();
  const storagePath = `${documentId}/${file.name}`;

  const { error: uploadError } = await supabase.storage
    .from("documents")
    .upload(storagePath, buffer, {
      contentType: file.type || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      upsert: false,
    });

  if (uploadError) {
    return NextResponse.json(
      { error: `Storage upload failed: ${uploadError.message}` },
      { status: 500 }
    );
  }

  const { data: document, error: documentError } = await supabase
    .from("documents")
    .insert({
      id: documentId,
      file_name: file.name,
      file_type: lowerName.endsWith(".xlsm") ? "xlsm" : "xlsx",
      storage_path: storagePath,
      document_type: guessDocumentType(file.name),
      brand_name: extraction.brandName,
      campaign_name: extraction.product,
      period: extraction.campaignPeriod,
      source: "upload",
      extracted_text: parsed.flattenedText,
      metadata: {
        sheetNames: parsed.sheetNames,
        sheets: parsed.sheets.map((s) => ({
          name: s.name,
          rowCount: s.rowCount,
          columnCount: s.columnCount,
          truncated: s.truncated,
        })),
        extraction: { method, modelId, aiError },
      },
    })
    .select()
    .single();

  if (documentError) {
    return NextResponse.json(
      { error: `Failed to save document record: ${documentError.message}` },
      { status: 500 }
    );
  }

  const { data: campaignContext, error: contextError } = await supabase
    .from("campaign_context")
    .insert({
      document_id: documentId,
      brand_name: extraction.brandName,
      product: extraction.product,
      industry: extraction.industry,
      market: extraction.market,
      target_audience: extraction.targetAudience,
      objective: extraction.campaignObjective,
      budget: extraction.budget,
      currency: extraction.currency,
      channels: extraction.mediaChannels,
      structure_summary: { summary: extraction.campaignStructureSummary },
      keywords: extraction.keywords,
      landing_pages: extraction.landingPages,
      promotion: extraction.promotion,
      creative_requirements: extraction.creativeRequirements,
      raw: extraction,
    })
    .select()
    .single();

  if (contextError) {
    return NextResponse.json(
      { error: `Failed to save campaign context: ${contextError.message}` },
      { status: 500 }
    );
  }

  return NextResponse.json({
    document,
    campaignContext,
    extraction,
    extractionMethod: method,
    aiError,
    sheets: parsed.sheets.map((s) => ({
      name: s.name,
      rowCount: s.rowCount,
      columnCount: s.columnCount,
      truncated: s.truncated,
    })),
  });
}
