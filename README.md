# Performance MIX AI

AI agent that automates monthly Media Mix / Structure planning for a performance
marketing team. Upload last month's Structure or Mix Excel file and the app
detects brand/campaign info from the file itself — there is no brand registry
to maintain up front.

**Status: Phase 1** — project scaffold, DB schema, Excel upload/parsing, and
brand/campaign auto-extraction. Mix generation, Excel template output,
Gmail/Slack integration, and human approval flow are later phases (see
`docs` in the original spec / project history).

## Stack

- Next.js (App Router) + TypeScript + Tailwind
- Supabase (Postgres + pgvector + Storage)
- Vercel AI SDK, provider-agnostic via env vars (`AI_MODEL`, `ANTHROPIC_API_KEY`, `OPENAI_API_KEY`)
- `exceljs` for reading/writing Excel while preserving formatting

## Setup

1. **Install dependencies**

   ```bash
   pnpm install
   ```

2. **Create a Supabase project** (if you haven't) and copy `.env.example` to `.env.local`:

   ```bash
   cp .env.example .env.local
   ```

   Fill in `NEXT_PUBLIC_SUPABASE_URL`, `NEXT_PUBLIC_SUPABASE_ANON_KEY`, and
   `SUPABASE_SERVICE_ROLE_KEY` from Project Settings → API. The service role
   key is server-only — it's read by `src/lib/supabase/server.ts` and must
   never be exposed to the browser or committed.

3. **Apply the DB schema.** The Supabase CLI isn't required — the simplest
   path is to open the Supabase Dashboard → SQL Editor and run the contents
   of `supabase/migrations/0001_init.sql`. It also creates the
   `documents` / `templates` / `generated` storage buckets (private, accessed
   only via the server using the service role key).

   If you do use the Supabase CLI locally: `supabase link` then
   `supabase db push`.

4. **AI model (optional for Phase 1).** Set `ANTHROPIC_API_KEY` and/or
   `OPENAI_API_KEY`. Without either, brand/campaign extraction falls back to
   filename + keyword heuristics so upload/parsing still works — useful for
   local development without credentials. `AI_MODEL` (e.g.
   `anthropic:claude-sonnet-5`) picks the provider/model explicitly;
   otherwise Anthropic is preferred when its key is present.

5. **Run the dev server**

   ```bash
   pnpm dev
   ```

   Open [http://localhost:3000](http://localhost:3000), upload a `.xlsx`
   Structure/Mix file, and review the detected fields.

## Project structure

```
src/
  app/
    page.tsx              Upload UI (Phase 1 entry point)
    api/upload/route.ts    Upload → parse → extract → persist
  components/
    UploadForm.tsx          Client-side upload + detected-fields display
  lib/
    supabase/
      client.ts             Browser client (anon key)
      server.ts              Server-only client (service role key)
    excel/
      parse.ts               Excel → structured sheets + flattened text
    ai/
      provider.ts             Resolves model from env vars
      schema.ts                 Zod schema for extracted campaign fields
      extract-campaign.ts        AI extraction (generateObject)
      heuristic-extract.ts        No-API-key fallback extraction
supabase/
  migrations/0001_init.sql    Full schema: documents, document_chunks,
                                campaign_context, historical_mix,
                                historical_structure, media_knowledge,
                                performance_data, templates,
                                generated_outputs, decisions
```

## Design notes

- **No brand registry.** `brand_name` is a free-text column populated by AI
  extraction, not a foreign key into a curated brand list. Any new brand's
  file can be uploaded without prior setup.
- **RLS is enabled on every table** but has no policies yet — all reads/writes
  currently go through server-side code using the service role key (which
  bypasses RLS). Add explicit policies before any browser-authenticated user
  talks to Supabase directly.
- **AI extraction never blocks the upload flow.** If no API key is
  configured, or the AI call fails, extraction falls back to heuristics and
  the failure reason is surfaced in the API response / UI rather than
  erroring out.

## Learn more (Next.js)

- [Next.js Documentation](https://nextjs.org/docs)
- [Vercel deployment docs](https://nextjs.org/docs/app/building-your-application/deploying)
