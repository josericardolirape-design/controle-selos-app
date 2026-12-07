import { normalizeArea, normalizeSeal, normalizeText } from "../services/checklistClient";
import type { ServicoSeloItem } from "../types/checklist";

export interface ServicoSeloReportGroup {
  key: string;
  localizacao: string;
  poligonal: string;
  numeroSelo: string;
  proprietario: string;
  totalAdicao: number;
  totalSupressao: number;
  itens: ServicoSeloItem[];
}

export function groupServicosComAlteracao(items: ServicoSeloItem[]): ServicoSeloReportGroup[] {
  const map = new Map<string, ServicoSeloReportGroup>();

  for (const item of items) {
    const loc = String(item.localizacaoTratada || item.colunaG || "").trim() || "Sem localização";
    const poly = String(item.poligonalTratada || "").trim() || "-";
    const selo =
      String(item.seloConcatenado || `${item.colunaI || ""}${item.colunaJ || ""}`).trim() ||
      "Sem selo";
    const prop = String(item.proprietario || "").trim();

    const key = `${normalizeArea(loc)}::${normalizeText(poly)}::${normalizeSeal(selo)}`;
    let group = map.get(key);
    if (!group) {
      group = {
        key,
        localizacao: loc,
        poligonal: poly,
        numeroSelo: selo,
        proprietario: prop,
        totalAdicao: 0,
        totalSupressao: 0,
        itens: [],
      };
      map.set(key, group);
    }

    if (!group.proprietario && prop) {
      group.proprietario = prop;
    }

    group.totalAdicao = Math.round((group.totalAdicao + Number(item.adicao ?? 0)) * 100) / 100;
    group.totalSupressao =
      Math.round((group.totalSupressao + Number(item.supressao ?? 0)) * 100) / 100;
    group.itens.push(item);
  }

  return Array.from(map.values()).sort((a, b) => {
    const locCmp = a.localizacao.localeCompare(b.localizacao, "pt-BR", { sensitivity: "base" });
    if (locCmp !== 0) return locCmp;
    const polyCmp = a.poligonal.localeCompare(b.poligonal, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
    if (polyCmp !== 0) return polyCmp;
    return a.numeroSelo.localeCompare(b.numeroSelo, "pt-BR", {
      numeric: true,
      sensitivity: "base",
    });
  });
}
