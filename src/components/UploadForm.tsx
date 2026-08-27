"use client";

import { useMemo, useRef, useState } from "react";
import type { CampaignExtraction } from "@/lib/ai/schema";

interface UploadResponse {
  document: { id: string; file_name: string };
  extraction: CampaignExtraction;
  extractionMethod: "ai" | "heuristic";
  aiError?: string;
  sheets: { name: string; rowCount: number; columnCount: number; truncated: boolean }[];
  error?: string;
}

function nextMonthLabel(): string {
  const d = new Date();
  d.setMonth(d.getMonth() + 1);
  return d.toLocaleString("en-US", { month: "long", year: "numeric" });
}

function DetectedField({ label, value }: { label: string; value: string | number | null | undefined }) {
  return (
    <div className="flex justify-between gap-4 py-1.5 border-b border-black/5 dark:border-white/10 text-sm">
      <span className="text-black/50 dark:text-white/50">{label}</span>
      <span className="font-medium text-right">
        {value === null || value === undefined || value === "" ? (
          <span className="text-black/30 dark:text-white/30">Not detected</span>
        ) : (
          String(value)
        )}
      </span>
    </div>
  );
}

export function UploadForm() {
  const inputRef = useRef<HTMLInputElement>(null);
  const [fileName, setFileName] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [result, setResult] = useState<UploadResponse | null>(null);
  const targetPeriod = useMemo(() => nextMonthLabel(), []);

  async function handleFile(file: File) {
    setLoading(true);
    setError(null);
    setResult(null);
    setFileName(file.name);

    try {
      const body = new FormData();
      body.set("file", file);
      const res = await fetch("/api/upload", { method: "POST", body });
      const data: UploadResponse = await res.json();
      if (!res.ok) {
        setError(data.error ?? `Upload failed (${res.status})`);
        return;
      }
      setResult(data);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Upload failed");
    } finally {
      setLoading(false);
    }
  }

  const channels = result?.extraction.mediaChannels ?? [];

  return (
    <div className="w-full max-w-xl flex flex-col gap-6">
      <div>
        <button
          type="button"
          onClick={() => inputRef.current?.click()}
          disabled={loading}
          className="w-full rounded-lg border-2 border-dashed border-black/15 dark:border-white/15 px-6 py-10 text-center hover:border-black/30 dark:hover:border-white/30 transition-colors disabled:opacity-50"
        >
          <p className="font-medium">Upload previous Structure / Mix</p>
          <p className="text-sm text-black/50 dark:text-white/50 mt-1">.xlsx or .xlsm</p>
        </button>
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xlsm"
          className="hidden"
          onChange={(e) => {
            const file = e.target.files?.[0];
            if (file) void handleFile(file);
          }}
        />
      </div>

      {fileName && (
        <p className="text-sm">
          <span className="text-black/50 dark:text-white/50">Uploaded file: </span>
          <span className="font-medium">{fileName}</span>
        </p>
      )}

      {loading && <p className="text-sm text-black/50 dark:text-white/50">Analyzing file…</p>}

      {error && (
        <p className="text-sm rounded-md bg-red-500/10 text-red-600 dark:text-red-400 px-3 py-2">
          {error}
        </p>
      )}

      {result && (
        <div className="flex flex-col gap-4">
          <div>
            <h2 className="text-sm font-semibold mb-2">Detected</h2>
            <div className="rounded-lg border border-black/10 dark:border-white/10 px-4">
              <DetectedField label="Brand" value={result.extraction.brandName} />
              <DetectedField label="Product / Service" value={result.extraction.product} />
              <DetectedField label="Industry" value={result.extraction.industry} />
              <DetectedField label="Market" value={result.extraction.market} />
              <DetectedField label="Objective" value={result.extraction.campaignObjective} />
              <DetectedField
                label="Budget"
                value={
                  result.extraction.budget !== null
                    ? `${result.extraction.budget} ${result.extraction.currency ?? ""}`.trim()
                    : null
                }
              />
              <DetectedField label="Previous Period" value={result.extraction.campaignPeriod} />
              <DetectedField
                label="Media Channels"
                value={channels.length > 0 ? channels.join(", ") : null}
              />
            </div>
            <p className="text-xs text-black/40 dark:text-white/40 mt-2">
              Extracted via {result.extractionMethod === "ai" ? "AI model" : "filename/keyword heuristics (no AI_MODEL configured)"}
              {result.aiError ? ` — AI extraction failed, fell back to heuristics: ${result.aiError}` : ""}
              . Review before use.
            </p>
          </div>

          <div>
            <h2 className="text-sm font-semibold mb-2">Sheets</h2>
            <ul className="text-sm text-black/60 dark:text-white/60 space-y-1">
              {result.sheets.map((s) => (
                <li key={s.name}>
                  {s.name} — {s.rowCount} rows × {s.columnCount} cols
                  {s.truncated ? " (truncated for preview)" : ""}
                </li>
              ))}
            </ul>
          </div>

          <div>
            <h2 className="text-sm font-semibold mb-2">Target Period</h2>
            <input
              type="text"
              defaultValue={targetPeriod}
              className="w-full rounded-md border border-black/15 dark:border-white/15 bg-transparent px-3 py-2 text-sm"
            />
          </div>

          <button
            type="button"
            disabled
            title="Mix generation lands in a later phase"
            className="w-full rounded-md bg-black/10 dark:bg-white/10 text-black/40 dark:text-white/40 px-4 py-2 text-sm font-medium cursor-not-allowed"
          >
            Generate Mix (coming soon)
          </button>
        </div>
      )}
    </div>
  );
}
