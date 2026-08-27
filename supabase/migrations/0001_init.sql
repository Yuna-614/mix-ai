-- Performance MIX AI - initial schema
-- Document/Campaign/Knowledge-centric design (NOT brand-registry-centric).
-- Brands are never pre-registered; they are extracted by AI from uploaded files
-- and simply appear as free-text values on documents / campaign_context rows.

create extension if not exists vector;
create extension if not exists pgcrypto;

-- ---------------------------------------------------------------------------
-- documents: every uploaded file (Excel/CSV/PDF/etc), original + extracted text
-- ---------------------------------------------------------------------------
create table if not exists documents (
  id uuid primary key default gen_random_uuid(),
  file_name text not null,
  file_type text not null, -- e.g. 'xlsx', 'csv', 'pdf'
  storage_path text not null, -- path within the Supabase Storage bucket
  document_type text not null default 'unknown'
    check (document_type in ('mix', 'structure', 'performance', 'template', 'other', 'unknown')),
  -- Free text, AI-extracted. Never a foreign key to a brand registry.
  brand_name text,
  campaign_name text,
  period text, -- e.g. "2026-08"; kept as free text since source formats vary
  source text not null default 'upload'
    check (source in ('upload', 'gmail', 'slack', 'generated')),
  extracted_text text, -- flattened text used for embedding/search
  metadata jsonb not null default '{}'::jsonb, -- sheet names, row/col counts, etc.
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists idx_documents_brand_name on documents (brand_name);
create index if not exists idx_documents_document_type on documents (document_type);
create index if not exists idx_documents_created_at on documents (created_at desc);

-- ---------------------------------------------------------------------------
-- document_chunks: chunked + embedded text for RAG semantic search
-- ---------------------------------------------------------------------------
create table if not exists document_chunks (
  id uuid primary key default gen_random_uuid(),
  document_id uuid not null references documents (id) on delete cascade,
  chunk_index int not null,
  content text not null,
  embedding vector(1536),
  metadata jsonb not null default '{}'::jsonb,
  created_at timestamptz not null default now(),
  unique (document_id, chunk_index)
);

create index if not exists idx_document_chunks_document_id on document_chunks (document_id);
create index if not exists idx_document_chunks_embedding on document_chunks
  using hnsw (embedding vector_cosine_ops);

-- ---------------------------------------------------------------------------
-- campaign_context: structured facts extracted from a document (brand/product/
-- industry/market/target/objective/budget/channels/etc). This is the row AI
-- actually reasons over, not the raw document.
-- ---------------------------------------------------------------------------
create table if not exists campaign_context (
  id uuid primary key default gen_random_uuid(),
  document_id uuid references documents (id) on delete set null,
  brand_name text,
  product text,
  industry text,
  market text,
  target_audience text,
  objective text,
  budget numeric,
  currency text,
  period_start date,
  period_end date,
  channels jsonb not null default '[]'::jsonb, -- list of media channel names
  structure_summary jsonb not null default '{}'::jsonb,
  keywords text[] not null default '{}',
  landing_pages text[] not null default '{}',
  promotion text,
  creative_requirements text,
  raw jsonb not null default '{}'::jsonb, -- full AI extraction payload, schema-flexible
  embedding vector(1536),
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists idx_campaign_context_brand_name on campaign_context (brand_name);
create index if not exists idx_campaign_context_industry on campaign_context (industry);
create index if not exists idx_campaign_context_market on campaign_context (market);
create index if not exists idx_campaign_context_document_id on campaign_context (document_id);
create index if not exists idx_campaign_context_embedding on campaign_context
  using hnsw (embedding vector_cosine_ops);

-- ---------------------------------------------------------------------------
-- historical_mix: past (and AI-generated) media mix budget allocations
-- ---------------------------------------------------------------------------
create table if not exists historical_mix (
  id uuid primary key default gen_random_uuid(),
  campaign_context_id uuid references campaign_context (id) on delete set null,
  source_document_id uuid references documents (id) on delete set null,
  brand_name text,
  period text,
  total_budget numeric,
  currency text,
  channels jsonb not null default '[]'::jsonb, -- [{channel, budget, percentage, reason}]
  approved boolean not null default false,
  created_at timestamptz not null default now()
);

create index if not exists idx_historical_mix_brand_name on historical_mix (brand_name);
create index if not exists idx_historical_mix_campaign_context_id on historical_mix (campaign_context_id);

-- ---------------------------------------------------------------------------
-- historical_structure: past (and AI-generated) campaign/ad-group/keyword structures
-- ---------------------------------------------------------------------------
create table if not exists historical_structure (
  id uuid primary key default gen_random_uuid(),
  campaign_context_id uuid references campaign_context (id) on delete set null,
  source_document_id uuid references documents (id) on delete set null,
  brand_name text,
  period text,
  structure jsonb not null default '{}'::jsonb, -- campaigns/ad groups/keywords/match types/LPs/creatives
  created_at timestamptz not null default now()
);

create index if not exists idx_historical_structure_brand_name on historical_structure (brand_name);
create index if not exists idx_historical_structure_campaign_context_id on historical_structure (campaign_context_id);

-- ---------------------------------------------------------------------------
-- media_knowledge: general media-channel knowledge base (not brand-specific)
-- ---------------------------------------------------------------------------
create table if not exists media_knowledge (
  id uuid primary key default gen_random_uuid(),
  channel_name text not null, -- e.g. 'Naver SA', 'Meta', 'Google PMax'
  category text, -- e.g. 'search', 'social', 'display', 'video'
  attributes jsonb not null default '{}'::jsonb, -- search_intent, strengths, limitations, suitable_objectives, ...
  content text, -- flattened text for embedding
  embedding vector(1536),
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists idx_media_knowledge_channel_name on media_knowledge (channel_name);
create index if not exists idx_media_knowledge_embedding on media_knowledge
  using hnsw (embedding vector_cosine_ops);

-- ---------------------------------------------------------------------------
-- performance_data: past campaign performance metrics, per channel/period
-- ---------------------------------------------------------------------------
create table if not exists performance_data (
  id uuid primary key default gen_random_uuid(),
  campaign_context_id uuid references campaign_context (id) on delete set null,
  source_document_id uuid references documents (id) on delete set null,
  brand_name text,
  period text,
  channel text,
  metrics jsonb not null default '{}'::jsonb, -- impressions, clicks, cost, conversions, ...
  created_at timestamptz not null default now()
);

create index if not exists idx_performance_data_brand_name on performance_data (brand_name);
create index if not exists idx_performance_data_campaign_context_id on performance_data (campaign_context_id);

-- ---------------------------------------------------------------------------
-- templates: Excel templates that generated_outputs are cloned from
-- ---------------------------------------------------------------------------
create table if not exists templates (
  id uuid primary key default gen_random_uuid(),
  name text not null,
  description text,
  template_type text not null default 'mix' check (template_type in ('mix', 'structure')),
  storage_path text not null,
  scope jsonb not null default '{}'::jsonb, -- optional {brand_name, industry, market} scoping hints
  metadata jsonb not null default '{}'::jsonb,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

-- ---------------------------------------------------------------------------
-- generated_outputs: AI-recommended Mix/Structure/Excel results, plus the
-- human-approved final version. AI output and human-edited output are always
-- kept distinct (never overwritten in place).
-- ---------------------------------------------------------------------------
create table if not exists generated_outputs (
  id uuid primary key default gen_random_uuid(),
  campaign_context_id uuid references campaign_context (id) on delete set null,
  template_id uuid references templates (id) on delete set null,
  brand_name text,
  period text,
  output_type text not null check (output_type in ('mix', 'structure', 'excel')),
  status text not null default 'draft' check (status in ('draft', 'pending_review', 'approved', 'rejected')),
  ai_recommendation jsonb not null default '{}'::jsonb,
  human_edited jsonb,
  reasoning jsonb not null default '{}'::jsonb, -- historical references / recommendation reasons
  validation_result jsonb not null default '{}'::jsonb,
  storage_path text, -- generated Excel file, once created
  approved_by text,
  approved_at timestamptz,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create index if not exists idx_generated_outputs_brand_name on generated_outputs (brand_name);
create index if not exists idx_generated_outputs_status on generated_outputs (status);
create index if not exists idx_generated_outputs_campaign_context_id on generated_outputs (campaign_context_id);

-- ---------------------------------------------------------------------------
-- decisions: field-level diff between AI recommendation and human edit, with
-- the human's stated reason. This is the feedback loop future AI runs read.
-- ---------------------------------------------------------------------------
create table if not exists decisions (
  id uuid primary key default gen_random_uuid(),
  generated_output_id uuid not null references generated_outputs (id) on delete cascade,
  field_path text not null, -- e.g. 'channels[2].budget'
  ai_value jsonb,
  human_value jsonb,
  reason text,
  created_at timestamptz not null default now()
);

create index if not exists idx_decisions_generated_output_id on decisions (generated_output_id);

-- ---------------------------------------------------------------------------
-- updated_at trigger helper
-- ---------------------------------------------------------------------------
create or replace function set_updated_at()
returns trigger as $$
begin
  new.updated_at = now();
  return new;
end;
$$ language plpgsql;

do $$
declare
  t text;
begin
  for t in select unnest(array[
    'documents', 'campaign_context', 'media_knowledge', 'templates', 'generated_outputs'
  ])
  loop
    execute format(
      'drop trigger if exists trg_set_updated_at on %I; ' ||
      'create trigger trg_set_updated_at before update on %I ' ||
      'for each row execute function set_updated_at();',
      t, t
    );
  end loop;
end $$;

-- ---------------------------------------------------------------------------
-- Storage buckets. Files are kept private; access goes through the server
-- (service role) only, never directly from the browser.
-- ---------------------------------------------------------------------------
insert into storage.buckets (id, name, public)
values
  ('documents', 'documents', false),
  ('templates', 'templates', false),
  ('generated', 'generated', false)
on conflict (id) do nothing;

-- ---------------------------------------------------------------------------
-- RLS: enabled on every table. No anon/authenticated policies yet because
-- there is no end-user auth in Phase 1 - all reads/writes go through
-- server-side code using the service role key, which bypasses RLS by design.
-- Before exposing any of this to a browser-authenticated user, add explicit
-- policies here (see project principle: "Supabase RLS를 실제 서비스 전환 전에 적용").
-- ---------------------------------------------------------------------------
alter table documents enable row level security;
alter table document_chunks enable row level security;
alter table campaign_context enable row level security;
alter table historical_mix enable row level security;
alter table historical_structure enable row level security;
alter table media_knowledge enable row level security;
alter table performance_data enable row level security;
alter table templates enable row level security;
alter table generated_outputs enable row level security;
alter table decisions enable row level security;
