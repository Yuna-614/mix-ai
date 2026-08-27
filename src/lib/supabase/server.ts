import "server-only";

import { createClient } from "@supabase/supabase-js";
import { getSupabaseServiceRoleKey, getSupabaseUrl } from "./env";

/**
 * Server-only Supabase client using the service role key. Bypasses RLS, so it
 * must never be imported into a client component or exposed to the browser.
 * All document/campaign/DB writes go through this client via API routes or
 * server actions - the browser never talks to Supabase directly.
 */
export function createSupabaseServerClient() {
  return createClient(getSupabaseUrl(), getSupabaseServiceRoleKey(), {
    auth: {
      persistSession: false,
      autoRefreshToken: false,
    },
  });
}
