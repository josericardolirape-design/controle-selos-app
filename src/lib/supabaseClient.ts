import { createClient, type SupabaseClient } from "@supabase/supabase-js";

function sanitizeSupabaseUrl(raw: string): string {
  let cleaned = raw.trim();
  if (/^https:\/\/(www\.)?google\.com\/url\b/i.test(cleaned)) {
    try {
      const target = new URL(cleaned).searchParams.get("q") || new URL(cleaned).searchParams.get("url");
      if (target) {
        cleaned = target.trim();
      }
    } catch {
      // keep raw if URL parsing fails
    }
  }
  return cleaned.replace(/\/rest\/v1\/?$/i, "").replace(/\/+$/, "");
}

const rawSupabaseUrl = (import.meta.env.VITE_SUPABASE_URL as string | undefined) || "";
const supabaseUrl = sanitizeSupabaseUrl(rawSupabaseUrl);
const supabaseAnonKey =
  (import.meta.env.VITE_SUPABASE_ANON_KEY as string | undefined)?.trim() || "";

export function isSupabaseConfigured(): boolean {
  return Boolean(
    supabaseUrl &&
      supabaseAnonKey &&
      /^https:\/\/.+/.test(supabaseUrl) &&
      supabaseAnonKey.length > 20,
  );
}

let cachedClient: SupabaseClient | null = null;

export function getSupabaseClient(): SupabaseClient | null {
  if (!isSupabaseConfigured()) return null;
  if (!cachedClient) {
    cachedClient = createClient(supabaseUrl, supabaseAnonKey, {
      auth: {
        persistSession: true,
        autoRefreshToken: true,
        detectSessionInUrl: true,
        storageKey: "checklist_obras_supabase_auth",
      },
    });
  }
  return cachedClient;
}
