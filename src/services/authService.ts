import type { Session } from "@supabase/supabase-js";
import { db, getMetaValue, setMetaValue } from "../db/dexieDb";
import { getSupabaseClient } from "../lib/supabaseClient";
import type { UserProfile, UserRole } from "../types/checklist";

const AUTH_PROFILE_META_KEY = "auth_profile_cache_v1";

function fallbackProfileFromSession(session: Session): UserProfile {
  const user = session.user;
  const metaName =
    (typeof user.user_metadata?.nome === "string" && user.user_metadata.nome) ||
    (typeof user.user_metadata?.full_name === "string" && user.user_metadata.full_name) ||
    (user.email ? user.email.split("@")[0] : "Operador");
  // Nunca promove com base em user_metadata gravável pelo cliente; o papel real vem exclusivamente de public.perfis_usuarios.
  return {
    id: user.id,
    email: user.email || "",
    nome: metaName,
    role: "operador" as UserRole,
    ativo: true,
  };
}

export async function getCachedProfile(): Promise<UserProfile | null> {
  return getMetaValue<UserProfile>(db, AUTH_PROFILE_META_KEY);
}

export async function saveCachedProfile(profile: UserProfile | null): Promise<void> {
  await setMetaValue(db, AUTH_PROFILE_META_KEY, profile);
}

export async function fetchAndCacheProfile(session: Session): Promise<UserProfile> {
  const client = getSupabaseClient();
  const cached = await getCachedProfile();
  const baseFallback =
    cached && cached.id === session.user.id
      ? cached
      : fallbackProfileFromSession(session);

  if (!client || (typeof navigator !== "undefined" && !navigator.onLine)) {
    return baseFallback;
  }

  try {
    const { data, error } = await client
      .from("perfis_usuarios")
      .select("id, email, nome, role, ativo")
      .eq("id", session.user.id)
      .maybeSingle();

    if (error || !data) {
      await saveCachedProfile(baseFallback);
      return baseFallback;
    }

    const profile: UserProfile = {
      id: String(data.id),
      email: String(data.email || session.user.email || ""),
      nome: String(data.nome || baseFallback.nome),
      role: data.role === "administrador" ? "administrador" : "operador",
      ativo: Boolean(data.ativo ?? true),
    };
    await saveCachedProfile(profile);
    return profile;
  } catch {
    return baseFallback;
  }
}

export async function restorePersistedAuth(): Promise<{
  session: Session | null;
  profile: UserProfile | null;
}> {
  const client = getSupabaseClient();
  if (!client) {
    return { session: null, profile: null };
  }

  const { data } = await client.auth.getSession();
  if (!data.session) {
    return { session: null, profile: null };
  }

  const profile = await fetchAndCacheProfile(data.session);
  return { session: data.session, profile };
}

function translateAuthError(message: string | undefined, fallback: string): string {
  const msg = (message || "").trim();
  const lower = msg.toLowerCase();
  if (!lower) return fallback;
  if (lower.includes("invalid login credentials")) {
    return "E-mail ou senha inválidos.";
  }
  if (lower.includes("email not confirmed")) {
    return "E-mail ainda não confirmado. Confira sua caixa de entrada ou desative 'Confirm email' em Authentication > Providers > Email no Supabase.";
  }
  if (lower.includes("email rate limit exceeded") || lower.includes("rate limit")) {
    return "Limite de envio de e-mails do Supabase atingido. Aguarde alguns minutos ou desative 'Confirm email' em Authentication > Providers > Email no Supabase.";
  }
  if (lower.includes("user already registered")) {
    return "Este e-mail já tem conta cadastrada. Acesse pela aba Entrar.";
  }
  if (lower.includes("invalid format") || lower.includes("invalid email")) {
    return "E-mail inválido. Confira se digitou corretamente (ex.: .com sem letras extras).";
  }
  return msg;
}

export async function signInWithEmailPassword(
  email: string,
  password: string,
): Promise<{ session: Session; profile: UserProfile }> {
  const client = getSupabaseClient();
  if (!client) {
    throw new Error("Supabase ainda não configurado nas variáveis de ambiente.");
  }
  const { data, error } = await client.auth.signInWithPassword({
    email: email.trim(),
    password,
  });
  if (error || !data.session) {
    throw new Error(translateAuthError(error?.message, "Não foi possível entrar."));
  }
  const profile = await fetchAndCacheProfile(data.session);
  if (!profile.ativo) {
    await client.auth.signOut();
    throw new Error("Este usuário está desativado. Procure um administrador.");
  }
  return { session: data.session, profile };
}

export async function signUpWithEmailPassword(params: {
  email: string;
  password: string;
  nome: string;
}): Promise<{ session: Session | null; profile: UserProfile | null; needsConfirmation: boolean }> {
  const client = getSupabaseClient();
  if (!client) {
    throw new Error("Supabase ainda não configurado nas variáveis de ambiente.");
  }
  const { data, error } = await client.auth.signUp({
    email: params.email.trim(),
    password: params.password,
    options: {
      data: {
        nome: params.nome.trim(),
      },
    },
  });
  if (error) {
    throw new Error(translateAuthError(error.message, "Não foi possível criar a conta."));
  }
  if (!data.session) {
    return { session: null, profile: null, needsConfirmation: true };
  }
  const profile = await fetchAndCacheProfile(data.session);
  return { session: data.session, profile, needsConfirmation: false };
}

export async function signOutUser(): Promise<void> {
  const client = getSupabaseClient();
  if (client) {
    try {
      await client.auth.signOut({ scope: "local" });
    } catch {
      // ignore network failure on local signOut
    }
  }
  await saveCachedProfile(null);
}
