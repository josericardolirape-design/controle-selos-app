import { useCallback, useEffect, useState } from "react";
import type { SupabaseClient } from "@supabase/supabase-js";
import { parseMoneyValue } from "../services/checklistClient";

export const DEFAULT_SELO_TETO_ORCAMENTO = 16200;
export const BUDGET_CEILING_CONFIG_KEY = "teto_orcamento_selo";
export const BUDGET_CEILING_STORAGE_KEY = "checklist_obras_teto_orcamento_selo";
export const BUDGET_CEILING_EVENT = "checklist-obras:teto-changed";

function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

export function parseBudgetCeilingValue(raw: unknown): number | null {
  if (typeof raw === "number") {
    if (!Number.isFinite(raw) || raw <= 0) return null;
    return round2(raw);
  }
  const text = String(raw ?? "").trim();
  if (!text) return null;
  const parsed = parseMoneyValue(text);
  if (parsed !== null && Number.isFinite(parsed) && parsed > 0) {
    return round2(parsed);
  }
  const normalized = Number(text.replace(/[^\d.,-]/g, "").replace(",", "."));
  if (Number.isFinite(normalized) && normalized > 0) {
    return round2(normalized);
  }
  return null;
}

export function getUniversalBudgetCeiling(): number {
  try {
    if (typeof localStorage === "undefined") return DEFAULT_SELO_TETO_ORCAMENTO;
    const raw = localStorage.getItem(BUDGET_CEILING_STORAGE_KEY);
    if (!raw) return DEFAULT_SELO_TETO_ORCAMENTO;
    return parseBudgetCeilingValue(raw) ?? DEFAULT_SELO_TETO_ORCAMENTO;
  } catch {
    return DEFAULT_SELO_TETO_ORCAMENTO;
  }
}

export function setUniversalBudgetCeiling(value: number): number {
  const next = parseBudgetCeilingValue(value) ?? DEFAULT_SELO_TETO_ORCAMENTO;
  try {
    if (typeof localStorage !== "undefined") {
      localStorage.setItem(BUDGET_CEILING_STORAGE_KEY, String(next));
    }
  } catch {
    // ignora restrição de armazenamento
  }
  try {
    if (typeof window !== "undefined") {
      window.dispatchEvent(
        new CustomEvent<number>(BUDGET_CEILING_EVENT, { detail: next }),
      );
    }
  } catch {
    // ignora em ambiente sem DOM
  }
  return next;
}

export function useUniversalBudgetCeiling(): [number, (next: number) => number] {
  const [ceiling, setCeiling] = useState<number>(() => getUniversalBudgetCeiling());

  useEffect(() => {
    if (typeof window === "undefined") return;

    const handleCustom = (ev: Event) => {
      const detail = (ev as CustomEvent<number>).detail;
      const parsed = parseBudgetCeilingValue(detail);
      if (parsed !== null) {
        setCeiling(parsed);
      } else {
        setCeiling(getUniversalBudgetCeiling());
      }
    };

    const handleStorage = (ev: StorageEvent) => {
      if (ev.key === BUDGET_CEILING_STORAGE_KEY) {
        setCeiling(getUniversalBudgetCeiling());
      }
    };

    window.addEventListener(BUDGET_CEILING_EVENT, handleCustom);
    window.addEventListener("storage", handleStorage);
    return () => {
      window.removeEventListener(BUDGET_CEILING_EVENT, handleCustom);
      window.removeEventListener("storage", handleStorage);
    };
  }, []);

  const updateCeiling = useCallback((next: number) => {
    const saved = setUniversalBudgetCeiling(next);
    setCeiling(saved);
    return saved;
  }, []);

  return [ceiling, updateCeiling];
}

export async function saveSharedBudgetCeilingToSupabase(
  client: SupabaseClient | null,
  value: number,
): Promise<{ ok: boolean; reason?: "offline" | "error" }> {
  if (!client) return { ok: false, reason: "offline" };
  const parsed = parseBudgetCeilingValue(value);
  if (parsed === null) return { ok: false, reason: "error" };
  try {
    const { error } = await client.from("configuracoes_app").upsert(
      {
        key: BUDGET_CEILING_CONFIG_KEY,
        value: String(parsed),
      },
      { onConflict: "key" },
    );
    if (error) return { ok: false, reason: "error" };
    return { ok: true };
  } catch {
    return { ok: false, reason: "error" };
  }
}
