import { normalizeArea, normalizeSeal } from "../services/checklistClient";
import type { AreaItem, SeloItem } from "../types/checklist";

export interface GlobalSealMatch {
  selo: SeloItem;
  construtora: string;
  matchScore: number;
}

export function searchGlobalSelos(params: {
  query: string;
  selos: SeloItem[];
  areas: AreaItem[];
  limit?: number;
}): GlobalSealMatch[] {
  const sealQ = normalizeSeal(params.query);
  if (!sealQ) return [];

  const construtoraByArea = new Map<string, string>();
  for (const area of params.areas) {
    const key = normalizeArea(area.nome);
    if (key) {
      construtoraByArea.set(key, area.construtora || "Sem construtora");
    }
  }

  const matches: GlobalSealMatch[] = [];
  for (const selo of params.selos) {
    if (selo.deleted_at) continue;
    const normalizedNum = normalizeSeal(selo.numero_selo);
    if (!normalizedNum) continue;

    let matchScore = 99;
    if (normalizedNum === sealQ) matchScore = 0;
    else if (normalizedNum.startsWith(sealQ)) matchScore = 1;
    else if (normalizedNum.includes(sealQ)) matchScore = 2;

    if (matchScore === 99) continue;

    const areaKey = normalizeArea(selo.localizacao);
    const construtora = construtoraByArea.get(areaKey) || "Sem construtora";
    matches.push({ selo, construtora, matchScore });
  }

  matches.sort((a, b) => {
    if (a.matchScore !== b.matchScore) return a.matchScore - b.matchScore;

    // Prioriza selos em andamento antes dos finalizados
    const aOpen = a.selo.status === "em_andamento" ? 0 : 1;
    const bOpen = b.selo.status === "em_andamento" ? 0 : 1;
    if (aOpen !== bOpen) return aOpen - bOpen;

    const byNum = a.selo.numero_selo.localeCompare(b.selo.numero_selo, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
    if (byNum !== 0) return byNum;

    const byLoc = a.selo.localizacao.localeCompare(b.selo.localizacao, "pt-BR", {
      sensitivity: "base",
    });
    if (byLoc !== 0) return byLoc;

    return a.selo.poligonal.localeCompare(b.selo.poligonal, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
  });

  return matches.slice(0, params.limit ?? 20);
}
