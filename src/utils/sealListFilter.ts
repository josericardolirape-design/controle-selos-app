import type { SeloItem } from "../types/checklist";
import { normalizeArea, normalizeSeal, normalizeText, todayIsoDate } from "../services/checklistClient";

export type FinalizedPeriodFilter = "60d" | "todos";
export type FinalizedSortOrder = "fim-desc" | "fim-asc" | "alfabetica";

export function subtractDaysIso(baseIso: string, days: number): string {
  const clean = String(baseIso || "").trim().slice(0, 10);
  const m = clean.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const baseDate = m
    ? new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])))
    : new Date();
  const safeDays = Number.isFinite(days) ? Math.max(0, Math.round(days)) : 60;
  baseDate.setUTCDate(baseDate.getUTCDate() - safeDays);
  const y = baseDate.getUTCFullYear();
  const mo = String(baseDate.getUTCMonth() + 1).padStart(2, "0");
  const d = String(baseDate.getUTCDate()).padStart(2, "0");
  return `${y}-${mo}-${d}`;
}

export function getSeloFinalizadoReferenceDate(
  selo: Pick<SeloItem, "data_fim" | "data_inicio">,
): string {
  const fim = String(selo.data_fim || "").trim().slice(0, 10);
  if (/^\d{4}-\d{2}-\d{2}$/.test(fim)) return fim;
  const ini = String(selo.data_inicio || "").trim().slice(0, 10);
  if (/^\d{4}-\d{2}-\d{2}$/.test(ini)) return ini;
  return "";
}

export function computeDurationDays(
  inicio?: string | null,
  fim?: string | null,
): number | null {
  const sIni = String(inicio || "").trim().slice(0, 10);
  const sFim = String(fim || "").trim().slice(0, 10);
  const m1 = sIni.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const m2 = sFim.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m1 || !m2) return null;
  const d1 = Date.UTC(Number(m1[1]), Number(m1[2]) - 1, Number(m1[3]));
  const d2 = Date.UTC(Number(m2[1]), Number(m2[2]) - 1, Number(m2[3]));
  const diff = Math.round((d2 - d1) / 86400000);
  return diff >= 0 ? diff : null;
}

export interface FilterFinalizedSelosResult {
  cutoffIso: string;
  totalInPoligonal: number;
  matchingAllCount: number;
  withinWindowCount: number;
  olderMatchedCount: number;
  items: SeloItem[];
}

export function filterAndSortFinalizedSelos(params: {
  selos: SeloItem[];
  localizacao: string;
  poligonal: string;
  seloFilter?: string;
  period: FinalizedPeriodFilter;
  sort: FinalizedSortOrder;
  referenceDateIso?: string;
  daysWindow?: number;
}): FilterFinalizedSelosResult {
  const areaKey = normalizeArea(params.localizacao);
  const polyKey = normalizeText(params.poligonal);
  const sealQuery = normalizeSeal(params.seloFilter || "");
  const refIso = (params.referenceDateIso || todayIsoDate()).slice(0, 10);
  const daysWindow = params.daysWindow ?? 60;
  const cutoffIso = subtractDaysIso(refIso, daysWindow);

  if (!areaKey || !polyKey) {
    return {
      cutoffIso,
      totalInPoligonal: 0,
      matchingAllCount: 0,
      withinWindowCount: 0,
      olderMatchedCount: 0,
      items: [],
    };
  }

  let totalInPoligonal = 0;
  let withinWindowInPoligonal = 0;
  const allMatched: SeloItem[] = [];
  const windowMatched: SeloItem[] = [];

  for (const s of params.selos) {
    if (s.status !== "finalizado") continue;
    if (normalizeArea(s.localizacao) !== areaKey) continue;
    if (normalizeText(s.poligonal) !== polyKey) continue;

    totalInPoligonal += 1;
    const refDate = getSeloFinalizadoReferenceDate(s);
    const isWithinWindow = Boolean(refDate && refDate >= cutoffIso);
    if (isWithinWindow) withinWindowInPoligonal += 1;

    if (sealQuery && !normalizeSeal(s.numero_selo).includes(sealQuery)) {
      continue;
    }

    allMatched.push(s);
    if (isWithinWindow) {
      windowMatched.push(s);
    }
  }

  const targetList = params.period === "60d" ? windowMatched : allMatched;
  const sorted = [...targetList].sort((a, b) => {
    const byNumber = a.numero_selo.localeCompare(b.numero_selo, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
    if (params.sort === "alfabetica") return byNumber;

    const refA = getSeloFinalizadoReferenceDate(a);
    const refB = getSeloFinalizadoReferenceDate(b);
    const byDate =
      params.sort === "fim-desc" ? refB.localeCompare(refA) : refA.localeCompare(refB);
    return byDate || byNumber;
  });

  return {
    cutoffIso,
    totalInPoligonal,
    matchingAllCount: allMatched.length,
    withinWindowCount: withinWindowInPoligonal,
    olderMatchedCount: Math.max(0, allMatched.length - windowMatched.length),
    items: sorted,
  };
}
