import { normalizeArea, normalizeSeal, normalizeText } from "../services/checklistClient";
import type { SeloItem } from "../types/checklist";
import { extractPolyCore } from "./acompanhamentoSelosBatch";
import type { SeloOrcamentoAuditado } from "./executiveAnalytics";

export type ChecklistOwnerRecord = {
  id: string;
  selo_id?: string | null;
  localizacao: string;
  poligonal: string;
  numero_selo: string;
  proprietario: string;
};

type ChecklistSealMatch = Pick<SeloItem, "id" | "localizacao" | "poligonal" | "numero_selo">;

export type ChecklistBudgetAudit = Pick<
  SeloOrcamentoAuditado,
  "isAcima" | "valorFinalTotal" | "teto" | "excedente" | "percentualTeto"
>;

export interface ChecklistBudgetLookup {
  exact: Map<string, ChecklistBudgetAudit>;
  byLocAndSeal: Map<string, ChecklistBudgetAudit[]>;
}

function mergeBudgetAudit(
  current: ChecklistBudgetAudit | undefined,
  incoming: ChecklistBudgetAudit,
): ChecklistBudgetAudit {
  if (!current) return incoming;
  const valorFinalTotal = Math.round((current.valorFinalTotal + incoming.valorFinalTotal) * 100) / 100;
  const teto = incoming.teto || current.teto;
  const excedente = Math.round((valorFinalTotal - teto) * 100) / 100;
  return {
    isAcima: valorFinalTotal > teto,
    valorFinalTotal,
    teto,
    excedente,
    percentualTeto: teto > 0 ? Math.round((valorFinalTotal / teto) * 1000) / 10 : 0,
  };
}

export function buildChecklistBudgetLookup(
  audits: SeloOrcamentoAuditado[],
): ChecklistBudgetLookup {
  const exact = new Map<string, ChecklistBudgetAudit>();
  const byLocAndSealAgg = new Map<string, ChecklistBudgetAudit>();

  for (const item of audits) {
    const locKey = normalizeArea(item.localizacao);
    const polyCore = extractPolyCore(item.poligonal) || normalizeText(item.poligonal);
    const sealKey = normalizeSeal(item.numeroSelo);
    if (!locKey || !sealKey) continue;

    const audit: ChecklistBudgetAudit = {
      isAcima: item.isAcima,
      valorFinalTotal: item.valorFinalTotal,
      teto: item.teto,
      excedente: item.excedente,
      percentualTeto: item.percentualTeto,
    };

    const exactKey = `${locKey}::${polyCore}::${sealKey}`;
    exact.set(exactKey, mergeBudgetAudit(exact.get(exactKey), audit));

    const locSealKey = `${locKey}::${sealKey}`;
    byLocAndSealAgg.set(locSealKey, mergeBudgetAudit(byLocAndSealAgg.get(locSealKey), audit));
  }

  const byLocAndSeal = new Map<string, ChecklistBudgetAudit[]>();
  for (const [key, value] of byLocAndSealAgg.entries()) {
    byLocAndSeal.set(key, [value]);
  }

  return { exact, byLocAndSeal };
}

export function formatChecklistLot(value?: string | null): string {
  const clean = String(value || "").trim();
  if (!clean) return "";

  const match = clean.match(
    /^(?:lote\s*)?(?:n(?:º|°|\.)?\s*)?0*(\d+)(?:\s*([a-z]))?(?:\s*[-–—/].*)?$/i,
  );
  return match ? `Lote ${Number(match[1])}${(match[2] || "").toUpperCase()}` : clean;
}

export function formatChecklistPoligonal(value?: string | null): string {
  const clean = String(value || "").trim();
  if (!clean) return "";

  const match = clean.match(/^(?:pol(?:igonal)?\.?\s*)?0*(\d+)(?:\s*([a-z]))?$/i);
  if (match) {
    return `Pol ${Number(match[1])}${(match[2] || "").toUpperCase()}`;
  }
  const prefixed = clean.match(/^pol(?:igonal)?\.?\s+(.+)$/i);
  if (prefixed?.[1]) {
    return `Pol ${prefixed[1].trim()}`;
  }
  return clean;
}

export function buildChecklistOwnerNamesBySealId(
  seals: ChecklistSealMatch[],
  owners: ChecklistOwnerRecord[],
): Map<string, string[]> {
  const sealIds = new Set(seals.map((seal) => seal.id));
  const sealIdsByMatchKey = new Map<string, string[]>();

  for (const seal of seals) {
    const locationKey = normalizeArea(seal.localizacao);
    const polygonKey = normalizeText(seal.poligonal);
    const sealKey = normalizeSeal(seal.numero_selo);
    if (!locationKey || !polygonKey || !sealKey) continue;
    const key = `${locationKey}::${polygonKey}::${sealKey}`;
    const ids = sealIdsByMatchKey.get(key) || [];
    ids.push(seal.id);
    sealIdsByMatchKey.set(key, ids);
  }

  const namesBySealId = new Map<string, string[]>();
  const nameKeysBySealId = new Map<string, Set<string>>();

  for (const owner of owners) {
    const name = owner.proprietario.replace(/\s+/g, " ").trim();
    const nameKey = normalizeText(name);
    if (!name || !nameKey) continue;

    let matchedSealIds: string[] = [];
    if (owner.selo_id) {
      matchedSealIds = sealIds.has(owner.selo_id) ? [owner.selo_id] : [];
    } else {
      const locationKey = normalizeArea(owner.localizacao);
      const polygonKey = normalizeText(owner.poligonal);
      const sealKey = normalizeSeal(owner.numero_selo);
      if (!locationKey || !polygonKey || !sealKey) continue;
      const key = `${locationKey}::${polygonKey}::${sealKey}`;
      const matchingIds = sealIdsByMatchKey.get(key) || [];
      if (matchingIds.length === 1) matchedSealIds = matchingIds;
    }

    for (const sealId of matchedSealIds) {
      const nameKeys = nameKeysBySealId.get(sealId) || new Set<string>();
      if (nameKeys.has(nameKey)) continue;
      nameKeys.add(nameKey);
      nameKeysBySealId.set(sealId, nameKeys);
      const names = namesBySealId.get(sealId) || [];
      names.push(name);
      namesBySealId.set(sealId, names);
    }
  }

  return namesBySealId;
}
