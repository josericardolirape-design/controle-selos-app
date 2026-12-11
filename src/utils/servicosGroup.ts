import { normalizeArea, normalizeSeal, normalizeText, parseMoneyValue } from "../services/checklistClient";
import type { ServicoSeloItem } from "../types/checklist";
import { parseFlexibleExcelNumber } from "./excelServicosBatch";

export function getItemValorFinal(item: ServicoSeloItem): number | null {
  if (typeof item.valorFinal === "number" && Number.isFinite(item.valorFinal)) {
    return Math.round(item.valorFinal * 100) / 100;
  }
  return parseMoneyValue(item.colW?.valor ?? item.colW?.valorFormatado);
}

export function hasColWData(item: ServicoSeloItem): boolean {
  if (getItemValorFinal(item) !== null) return true;
  const raw = String(item.colW?.valorFormatado || "").trim();
  return Boolean(raw && raw !== "—" && raw !== "-");
}

function isColQQuantityLayout(item: ServicoSeloItem): {
  qIsQuantity: boolean;
  pVal: number | null;
  qVal: number | null;
} {
  const pTitle = String(item.colP?.titulo || "").toLowerCase();
  const qTitle = String(item.colQ?.titulo || "").toLowerCase();
  const qLooksLikeQty = qTitle.includes("quant") || qTitle.includes("qtd");
  const pLooksLikeUnit = pTitle.includes("unid");
  const pVal = pLooksLikeUnit
    ? null
    : (parseFlexibleExcelNumber(item.colP?.valor ?? item.colP?.valorFormatado) ??
      parseMoneyValue(item.colP?.valor ?? item.colP?.valorFormatado));
  const qVal = qLooksLikeQty
    ? (parseFlexibleExcelNumber(item.colQ?.valor ?? item.colQ?.valorFormatado) ??
      parseMoneyValue(item.colQ?.valor ?? item.colQ?.valorFormatado))
    : parseMoneyValue(item.colQ?.valor ?? item.colQ?.valorFormatado);
  const qIsQuantity =
    (pLooksLikeUnit && qLooksLikeQty) ||
    (pVal === null &&
      qVal !== null &&
      (qLooksLikeQty || (!qTitle.includes("total") && !qTitle.includes("valor"))));
  return { qIsQuantity, pVal, qVal };
}

export function getItemQtdPrevista(item: ServicoSeloItem): number {
  const { qIsQuantity, pVal, qVal } = isColQQuantityLayout(item);
  if (qIsQuantity) {
    return qVal ?? 0;
  }
  return pVal ?? 0;
}

export function deriveUnitPriceFromRow(row: ServicoSeloItem): number | null {
  const { qIsQuantity, pVal, qVal } = isColQQuantityLayout(row);
  if (!qIsQuantity && pVal !== null && pVal > 0 && qVal !== null && qVal > 0) {
    return Math.round((qVal / pVal) * 100) / 100;
  }
  const baseQty = qIsQuantity ? (qVal ?? 0) : (pVal ?? 0);
  const vf = getItemValorFinal(row);
  if (vf !== null && vf > 0) {
    const netQty = baseQty + Number(row.adicao ?? 0) - Number(row.supressao ?? 0);
    if (netQty > 0) {
      return Math.round((vf / netQty) * 100) / 100;
    }
  }
  return null;
}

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
