import { normalizeArea, normalizeSeal, normalizeText, parseMoneyValue } from "../services/checklistClient";
import type { AreaItem, SeloItem, ServicoSeloItem } from "../types/checklist";
import { resolveAreaByLocationName } from "./areaResolution";
import { extractPolyCore } from "./acompanhamentoSelosBatch";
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

export function isColQQuantityLayout(item: ServicoSeloItem): {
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
  // 0. Prioridade máxima: preço unitário gravado diretamente da planilha Excel deste próprio selo/titular
  if (
    typeof row.precoUnitario === "number" &&
    Number.isFinite(row.precoUnitario) &&
    row.precoUnitario > 0
  ) {
    return Math.round(row.precoUnitario * 10000) / 10000;
  }
  const { qIsQuantity, pVal, qVal } = isColQQuantityLayout(row);
  if (!qIsQuantity && pVal !== null && pVal > 0 && qVal !== null && qVal > 0) {
    return Math.round((qVal / pVal) * 10000) / 10000;
  }
  const baseQty = qIsQuantity ? (qVal ?? 0) : (pVal ?? 0);
  const vf = getItemValorFinal(row);
  if (vf !== null && vf > 0) {
    const netQty = baseQty + Number(row.adicao ?? 0) - Number(row.supressao ?? 0);
    if (netQty > 0) {
      return Math.round((vf / netQty) * 10000) / 10000;
    }
  }
  return null;
}

export interface CanonicalSealLookupIndex {
  areas: AreaItem[];
  areaByKey: Map<string, AreaItem>;
  areaById: Map<string, AreaItem>;
  seloById: Map<string, SeloItem>;
  seloByCompositeKey: Map<string, SeloItem>;
  seloByLocAndSeal: Map<string, SeloItem[]>;
  seloBySealOnly: Map<string, SeloItem[]>;
  selosRef: SeloItem[];
}

export function createCanonicalSealLookupIndex(
  areas: AreaItem[] = [],
  selosReferencia: SeloItem[] = [],
): CanonicalSealLookupIndex {
  const areaByKey = new Map<string, AreaItem>();
  const areaById = new Map<string, AreaItem>();
  for (const a of areas) {
    areaByKey.set(normalizeArea(a.nome), a);
    if (a.id) areaById.set(a.id, a);
  }

  const selosRef = selosReferencia.filter((s) => !s.deleted_at);
  const seloById = new Map<string, SeloItem>();
  const seloByCompositeKey = new Map<string, SeloItem>();
  const seloByLocAndSeal = new Map<string, SeloItem[]>();
  const seloBySealOnly = new Map<string, SeloItem[]>();

  for (const s of selosRef) {
    if (s.id) seloById.set(s.id, s);
    const resolvedArea =
      (s.area_id ? areaById.get(s.area_id) : undefined) ||
      resolveAreaByLocationName(s.localizacao, areas, areaByKey);
    const polyCore = extractPolyCore(s.poligonal) || normalizeText(s.poligonal);
    const sealKey = normalizeSeal(s.numero_selo);
    if (!sealKey) continue;

    const locKeys = Array.from(
      new Set(
        [normalizeArea(s.localizacao), resolvedArea ? normalizeArea(resolvedArea.nome) : ""].filter(
          Boolean,
        ),
      ),
    );
    for (const locKey of locKeys) {
      const compKey = `${locKey}::${polyCore}::${sealKey}`;
      if (!seloByCompositeKey.has(compKey)) {
        seloByCompositeKey.set(compKey, s);
      }
      const lsKey = `${locKey}::${sealKey}`;
      const list = seloByLocAndSeal.get(lsKey) || [];
      if (!list.includes(s)) list.push(s);
      seloByLocAndSeal.set(lsKey, list);
    }

    const sList = seloBySealOnly.get(sealKey) || [];
    sList.push(s);
    seloBySealOnly.set(sealKey, sList);
  }

  return {
    areas,
    areaByKey,
    areaById,
    seloById,
    seloByCompositeKey,
    seloByLocAndSeal,
    seloBySealOnly,
    selosRef,
  };
}

export function resolveCanonicalServicoSeal(
  row: ServicoSeloItem,
  index: CanonicalSealLookupIndex,
): {
  key: string;
  numeroSelo: string;
  localizacao: string;
  poligonal: string;
  construtora: string;
  matchedSelo: SeloItem | null;
  matchedArea: AreaItem | undefined;
} {
  let locRaw = String(row.localizacaoTratada || "").trim();
  let polyRaw = String(row.poligonalTratada || "").trim();

  if (!locRaw && row.colunaG) {
    const colG = String(row.colunaG).trim();
    const directColGArea = resolveAreaByLocationName(colG, index.areas, index.areaByKey);
    const parts = colG
      .replace(/[\u2012\u2013\u2014\u2015\u2212]/g, "-")
      .split(/\s*-\s*/)
      .map((p) => p.trim())
      .filter(Boolean);
    if (parts.length > 1) {
      if (!polyRaw) polyRaw = parts[0];
      locRaw = directColGArea?.nome || parts[parts.length - 1] || colG;
    } else {
      locRaw = directColGArea?.nome || colG;
    }
  }

  if ((!locRaw || !polyRaw) && row.chaveConcatenada && row.chaveConcatenada.includes("|")) {
    const parts = row.chaveConcatenada.split("|").map((p) => p.trim());
    if (!locRaw) {
      const matchedPart = parts.find(
        (p) => p && resolveAreaByLocationName(p, index.areas, index.areaByKey),
      );
      locRaw = matchedPart || parts[0] || "";
      if (!polyRaw && parts[0] && matchedPart && matchedPart !== parts[0]) {
        polyRaw = parts[0];
      }
    }
    if (!polyRaw && parts[1]) {
      polyRaw = resolveAreaByLocationName(parts[1], index.areas, index.areaByKey)
        ? parts[0] || ""
        : parts[1];
    }
  }

  const numSeloRaw = String(
    row.seloConcatenado || `${row.colunaI || ""}${row.colunaJ || ""}`,
  ).trim();
  const sealKey = normalizeSeal(numSeloRaw);
  const preArea = locRaw
    ? resolveAreaByLocationName(locRaw, index.areas, index.areaByKey)
    : undefined;
  const preLocKey = normalizeArea(preArea?.nome || locRaw);
  const rawLocKey = normalizeArea(locRaw);
  const polyCore = extractPolyCore(polyRaw) || normalizeText(polyRaw);

  let matchedSelo: SeloItem | null =
    (row.selo_id ? index.seloById.get(row.selo_id) : null) || row.seloAbaSelos || null;

  if (!matchedSelo && sealKey) {
    const candidateLocKeys = Array.from(new Set([preLocKey, rawLocKey].filter(Boolean)));
    for (const lk of candidateLocKeys) {
      if (polyCore) {
        matchedSelo = index.seloByCompositeKey.get(`${lk}::${polyCore}::${sealKey}`) || null;
        if (matchedSelo) break;
      }
      const candidates = index.seloByLocAndSeal.get(`${lk}::${sealKey}`) || [];
      if (candidates.length === 1) {
        matchedSelo = candidates[0];
        break;
      }
      if (candidates.length > 1 && polyCore) {
        const polyMatch = candidates.find(
          (c) => (extractPolyCore(c.poligonal) || normalizeText(c.poligonal)) === polyCore,
        );
        if (polyMatch) {
          matchedSelo = polyMatch;
          break;
        }
      }
    }
  }

  if (!matchedSelo && !preLocKey && sealKey) {
    const uniqueCandidates = index.seloBySealOnly.get(sealKey) || [];
    if (uniqueCandidates.length === 1) {
      matchedSelo = uniqueCandidates[0];
    }
  }

  const matchedArea =
    (matchedSelo?.area_id ? index.areaById.get(matchedSelo.area_id) : undefined) ||
    preArea ||
    (matchedSelo?.localizacao
      ? resolveAreaByLocationName(matchedSelo.localizacao, index.areas, index.areaByKey)
      : undefined);

  const canonicalLoc =
    matchedArea?.nome || matchedSelo?.localizacao || locRaw || "Sem localização";
  const canonicalPoly = matchedSelo?.poligonal || polyRaw || "-";
  const canonicalPolySource = matchedSelo?.poligonal || polyRaw || "";
  const canonicalPolyCore =
    extractPolyCore(canonicalPolySource) || normalizeText(canonicalPolySource);
  const canonicalSeal = matchedSelo?.numero_selo || numSeloRaw || "Sem selo";
  const canonicalSealKey = normalizeSeal(canonicalSeal);
  const key = `${normalizeArea(canonicalLoc)}::${canonicalPolyCore}::${canonicalSealKey}`;

  return {
    key,
    numeroSelo: canonicalSeal,
    localizacao: canonicalLoc,
    poligonal: canonicalPoly,
    construtora: matchedArea?.construtora || "Sem construtora",
    matchedSelo,
    matchedArea,
  };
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

export function groupServicosComAlteracao(
  items: ServicoSeloItem[],
  options?: {
    areas?: AreaItem[];
    selosReferencia?: SeloItem[];
  },
): ServicoSeloReportGroup[] {
  const index = createCanonicalSealLookupIndex(options?.areas, options?.selosReferencia);
  const map = new Map<string, ServicoSeloReportGroup>();

  for (const item of items) {
    const resolved = resolveCanonicalServicoSeal(item, index);
    const prop = String(item.proprietario || "").trim();

    let group = map.get(resolved.key);
    if (!group) {
      group = {
        key: resolved.key,
        localizacao: resolved.localizacao,
        poligonal: resolved.poligonal,
        numeroSelo: resolved.numeroSelo,
        proprietario: prop,
        totalAdicao: 0,
        totalSupressao: 0,
        itens: [],
      };
      map.set(resolved.key, group);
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
